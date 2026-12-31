package engine

import (
	"sort"
	"strings"
)

// Columns kept. A formula in every row that looks through a whole column
// (=MATCH(A2,$A$2:$A$20000,0), =COUNTIF(A:A,A2)) reads as many cells as there are
// rows, for each of them. So once a column was gone through a few times its values
// are kept side by side, and what is looked for in it has an index (index.go).
//
// What is kept never differs from what a plain reading gives:
//
//   - An engine reads one version of a workbook, whose cells do not change, and
//     works each formula out once. Forget, which makes a result unknown, drops
//     what was kept of it, and Reset drops everything.
//   - A cell that is being worked out, or stands in a circle, is not kept: the
//     columns end before it, and the formula reads the plain way.
//   - A reader that may stop before the end (SUM at an error, SUMIFS where a
//     condition fails) gets a column only where no formula has to be worked out
//     for that: it might be one the plain way never comes to.
//
// Engine.Plain switches all of it off, for the tests that hold one to the other.

// column is a run of a column's cells, from row r1 on. The values are shared by all
// who read them and never written to; more rows are added at the end.
type column struct {
	r1 int
	v  []Value
	// ranked are runs of it that hold numbers alone, from the lowest up (see counted).
	ranked map[blockKey][]float64
	odd    []int32 // of v, those whose value is unknown
	finder
}

func (k *column) r2() int { return k.r1 + len(k.v) - 1 }

type columnKey struct {
	sheet string // as key has it
	col   int
}

// blockKey is an area of a sheet, as key has the sheet's name.
type blockKey struct {
	sheet string
	Area
}

const (
	keptFrom = 32      // rows: a shorter run is read plainly
	keptMost = 1 << 22 // values kept at once, 56 bytes each
	worth    = 4       // how often a column is gone through before it is kept
)

// kept is what an engine keeps of its columns.
type kept struct {
	columns map[columnKey]*column
	blocks  map[blockKey]*Arr
	spent   map[columnKey]int // cells read plainly, of columns not kept
	values  int               // in columns and blocks
	calls   map[string]Value  // see calls.go
	scans   map[blockKey]*scan
	sorted  map[string]*sortedNumbers
	totals  map[string]*total // see totals.go
	areas   map[blockKey]bool // that calls, scans, sorted and totals stand on
	extents map[string]extentOf
	fits    map[fitKey]fitted // see trend.go
	// made are parts of formulas that are the same in every row (see constant), asked those
	// met once, and madeOf the columns of the first by where their values are.
	made     map[string]Value
	madeOf   map[*Value]*column
	madeSize int
	asked    map[string]bool
}

type extentOf struct {
	rows, cols int
	ok         bool
}

// forget drops what stands on a cell.
func (k *kept) forget(at cellKey) {
	if c := k.columns[columnKey{at.sheet, at.col}]; c != nil && at.row >= c.r1 && at.row <= c.r2() {
		k.values -= len(c.v)
		delete(k.columns, columnKey{at.sheet, at.col})
	}
	in := func(b blockKey) bool {
		return b.sheet == at.sheet && b.R1 <= at.row && at.row <= b.R2 && b.C1 <= at.col && at.col <= b.C2
	}
	for b, a := range k.blocks {
		if in(b) {
			k.values -= len(a.V)
			delete(k.blocks, b)
		}
	}
	k.fits = nil
	for b := range k.areas {
		if in(b) {
			k.made, k.madeOf, k.madeSize = nil, nil, 0
			k.calls, k.scans, k.sorted, k.totals, k.areas = nil, nil, nil, nil, nil
			break
		}
	}
}

// standsOn notes the areas that something kept stands on.
func (k *kept) standsOn(b blockKey) {
	if k.areas == nil {
		k.areas = map[blockKey]bool{}
	}
	if !k.areas[b] {
		if len(k.areas) >= 1<<12 {
			// Ranges that grow or move, one for each formula: what stood on the
			// ones before is not asked again but by chance.
			k.calls, k.scans, k.sorted, k.totals = nil, nil, nil, nil
			k.made, k.madeOf, k.madeSize = nil, nil, 0
			k.areas = map[blockKey]bool{}
		}
		k.areas[b] = true
	}
}

// lower is a sheet's name as keys have it.
func (e *Engine) lower(sheet string) string {
	if sheet != e.lowerOf {
		e.lowerOf, e.lowered = sheet, strings.ToLower(sheet)
	}
	return e.lowered
}

// column gives rows r1 to r2 of a column that is kept, or worth keeping by now; nil
// where the formula is to read it cell by cell. ahead: the reader goes through all of
// it, whatever it finds.
func (e *Engine) column(sheet string, col, r1, r2 int, ahead bool) *column {
	if e.Plain || r2-r1+1 < keptFrom || isExternal(sheet) {
		return nil
	}
	k := columnKey{e.lower(sheet), col}
	c := e.kept.columns[k]
	if c != nil && r1 >= c.r1 && r2 <= c.r2() {
		return c
	}
	if c == nil {
		if e.kept.spent == nil {
			e.kept.spent = map[columnKey]int{}
		}
		was := e.kept.spent[k]
		if e.kept.spent[k] += r2 - r1 + 1; was < worth*(r2-r1+1) && was < 1<<17 {
			return nil
		}
	}
	// What there is of it is added to. One that starts higher up is a new column.
	from, first := r1, r1
	if c != nil && r1 >= c.r1 && r1 <= c.r2()+1 {
		from, first = c.r2()+1, c.r1
	} else if c != nil && r1 < c.r1 && r2 >= c.r1-1 {
		r2 = max(r2, c.r2())
	}
	was := c
	more := make([]Value, 0, r2-from+1)
	for r := from; r <= r2; r++ {
		if was != nil && r >= was.r1 && r <= was.r2() {
			more = append(more, was.v[r-was.r1])
			continue
		}
		if !ahead && len(e.busy) > 0 && !e.settled(k, sheet, r) {
			return nil
		}
		e.tick(1)
		v := e.cellValue(sheet, r, col)
		if v.Kind == Error && v.Str == ErrCycle {
			return nil
		}
		more = append(more, v)
	}
	// Working them out may have kept the column, or more of it.
	c = e.kept.columns[k]
	if c == nil || c.r1 != first || c.r2() < from-1 {
		if from != first {
			return nil
		}
		if c != nil {
			e.kept.values -= len(c.v)
		}
		if e.kept.values+len(more) > keptMost {
			e.kept.drop()
		}
		c = &column{r1: first}
		if e.kept.columns == nil {
			e.kept.columns = map[columnKey]*column{}
		}
		e.kept.columns[k] = c
	}
	if have := c.r2() + 1 - from; have < len(more) {
		more = more[have:]
		for i, v := range more {
			if unknownValue(v) {
				c.odd = append(c.odd, int32(len(c.v)+i))
			}
		}
		c.v = append(c.v, more...)
		e.kept.values += len(more)
	}
	return c
}

// drop lets go of the values, and starts again.
func (k *kept) drop() { k.columns, k.blocks, k.spent, k.values = nil, nil, nil, 0 }

// settled tells whether reading a cell works nothing out.
func (e *Engine) settled(k columnKey, sheet string, row int) bool {
	if _, done := e.memo[cellKey{k.sheet, row, k.col}]; done {
		return true
	}
	if _, text := e.book.Cell(sheet, row, k.col); text != "" {
		return false
	}
	if ab, ok := e.book.(ArrayBook); ok {
		if r, c, _, ok := ab.ArrayAt(sheet, row, k.col); ok {
			_, done := e.memo[cellKey{k.sheet, r, c}]
			return done
		}
	}
	return true
}

// rows are the values of rows r1 to r2, which it has.
func (k *column) rows(r1, r2 int) []Value { return k.v[r1-k.r1 : r2-k.r1+1 : r2-k.r1+1] }

// oddIn is the first row of r1 to r2 whose value is unknown, 0 for none.
func (k *column) oddIn(r1, r2 int) int {
	if len(k.odd) == 0 {
		return 0
	}
	i := sort.Search(len(k.odd), func(i int) bool { return int(k.odd[i])+k.r1 >= r1 })
	if i < len(k.odd) && int(k.odd[i])+k.r1 <= r2 {
		return int(k.odd[i]) + k.r1
	}
	return 0
}

// keptArr is the array of an area that is kept, with what is unknown in it noted as
// reading it cell by cell does; nil where it is to be read so.
func (c *ctx) keptArr(sheet string, a Area) *Arr {
	rows, cols := a.Rows(), a.Cols()
	if c.e.Plain || rows < keptFrom && rows*cols < 256 {
		return nil
	}
	if cols == 1 {
		k := c.e.column(sheet, a.C1, a.R1, a.R2, true)
		if k == nil {
			return nil
		}
		if r := k.oddIn(a.R1, a.R2); r > 0 {
			c.fail(k.v[r-k.r1])
		}
		return &Arr{Rows: rows, Cols: 1, V: k.rows(a.R1, a.R2)}
	}
	b := blockKey{c.e.lower(sheet), a}
	if t := c.e.kept.blocks[b]; t != nil {
		return t
	}
	ks := c.e.columnsOf(sheet, a, true)
	if ks == nil {
		return nil
	}
	out := c.newArr(rows, cols)
	for j, k := range ks {
		for i, v := range k.rows(a.R1, a.R2) {
			out.V[i*cols+j] = v
		}
	}
	c.e.tick(rows * cols / 8)
	if r, col := oddest(ks, a); r > 0 {
		c.fail(out.V[(r-a.R1)*cols+col])
		return out // not kept: who reads it next has to be told too
	}
	if c.e.kept.values+len(out.V) <= keptMost {
		if c.e.kept.blocks == nil {
			c.e.kept.blocks = map[blockKey]*Arr{}
		}
		if len(c.e.kept.blocks) >= 16 {
			for old, t := range c.e.kept.blocks {
				c.e.kept.values -= len(t.V)
				delete(c.e.kept.blocks, old)
			}
		}
		c.e.kept.blocks[b] = out
		c.e.kept.values += len(out.V)
	}
	return out
}

// columnsOf gives all columns of an area, nil where one is not kept.
func (e *Engine) columnsOf(sheet string, a Area, ahead bool) []*column {
	// Do not build (and hold on to) columns that cannot fit together.
	if e.Plain || a.Rows() < keptFrom || a.Cols() > keptMost/a.Rows() {
		return nil
	}
	ks, all := make([]*column, a.Cols()), true
	for j := range ks {
		// Each counts what is spent on it, though one before is not kept yet.
		ks[j] = e.column(sheet, a.C1+j, a.R1, a.R2, ahead)
		all = all && ks[j] != nil
	}
	if !all {
		return nil
	}
	return ks
}

// oddest is the first unknown value of an area, row by row: its row, 0 for none, and
// which of the columns.
func oddest(ks []*column, a Area) (row, col int) {
	for j, k := range ks {
		if r := k.oddIn(a.R1, a.R2); r > 0 && (row == 0 || r < row) {
			row, col = r, j
		}
	}
	return row, col
}

// ---- time ----

// OutOfTime is why a formula has no result that was not worked out before the engine's
// Deadline, or stands on one.
const OutOfTime = "not computed in the time allowed"

type outOfTime struct{}

// tick counts work, in cells read or as much, and sees now and then whether it is to end.
func (e *Engine) tick(n int) {
	if e.work += n; e.work >= e.look {
		e.lookUp()
	}
}

func (e *Engine) lookUp() {
	e.look = e.work + 2048
	if e.Watch != nil && (e.late || e.Watch()) {
		e.late, e.look = true, 0
		panic(outOfTime{})
	}
}

// Work tells how much was done: cells read, and steps as long, whatever the machine.
func (e *Engine) Work() int { return e.work }

// Late tells whether the engine was stopped by its Watch.
func (e *Engine) Late() bool { return e.late }
