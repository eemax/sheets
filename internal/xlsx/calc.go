package xlsx

import (
	"errors"
	"sync"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
)

// calc computes formulas whose results a file does not hold, with the
// sheets calculator (internal/engine) over the workbook as read. As when storing results, an
// answer counts only when the judge says it holds (see judge.go).
type calc struct {
	wb   *grid.Workbook
	once sync.Once

	at map[cellKey]*formulaAt
	j  *judge
}

func (c *calc) Resolve(sheet string, row, col int) (grid.Cell, error) {
	c.once.Do(c.analyse)
	f := c.at[keyOf(sheet, row, col)]
	if f == nil {
		return grid.Cell{}, errUnsupported
	}
	if ok, _ := c.j.holds(f); !ok {
		return grid.Cell{}, errUnsupported
	}
	return c.j.result(f).v, nil
}

// analyse prepares the engine and the judge over the workbook's formulas.
func (c *calc) analyse() {
	c.at = map[cellKey]*formulaAt{}
	pending := map[*formulaAt]bool{}
	var list []*formulaAt
	if c.wb == nil {
		c.wb = &grid.Workbook{}
	}
	for _, s := range c.wb.Sheets {
		s.Each(s.Used(), func(r, col int, cell *grid.Cell) {
			if cell.Formula == "" {
				return
			}
			f := &formulaAt{sheet: s.Name, row: r, col: col, text: cell.Formula, pending: cell.Pending, stored: valueOf(*cell), staleRes: staleOf(*cell), unprefixed: cell.Unprefixed}
			c.at[keyOf(s.Name, r, col)] = f
			list = append(list, f)
			if cell.Pending {
				pending[f] = true
			}
		})
	}
	rs := wbResolver(c.wb)
	for _, f := range list {
		f.calc = rs.calcText(f)
	}
	plan := newPlan(list, rs, pending)
	book := &gridBook{wb: c.wb, text: func(sheet string, row, col int, text string) string {
		if f := c.at[keyOf(sheet, row, col)]; f != nil {
			return calcOf(f)
		}
		if sheet == "" { // a name's
			return rs.calcText(&formulaAt{text: text})
		}
		return text
	}}
	g := newCycleGraph(list, rs.valueReads, book.arraysIn)
	ty := newTyper(c.wb, nil, nil, false, c.at, pending, rs)
	used := func(sheet string) grid.Range {
		if s := c.wb.Sheet(sheet); s != nil {
			return s.Used()
		}
		return grid.Range{R1: 1, C1: 1}
	}
	plan.native = nativeAggregates(used, func(j *judge, sheet string, r, col int) (grid.Cell, bool) {
		if f := c.at[keyOf(sheet, r, col)]; f != nil {
			res := j.result(f)
			return res.v, res.err == nil
		}
		if s := c.wb.Sheet(sheet); s != nil {
			return s.Get(r, col), true
		}
		return grid.Cell{}, true
	})
	plan.keepLinked(list, rs, nil)
	eng := engine.New(book)
	eng.Date1904 = c.wb.Date1904
	c.j = newJudge(eng, g, rs, ty, pending, plan, func(f *formulaAt) (grid.Cell, bool) {
		return f.stored, f.stored.Kind != grid.Empty && !f.pending
	}, time.Now().Add(24*time.Hour))
	// A dynamic array whose result finds no room shows #SPILL!, and what
	// reads it reads that.
	seen := map[*formulaAt]bool{}
	c.j.blocked = func(f *formulaAt) bool {
		if b, ok := seen[f]; ok || !f.pending {
			return b
		}
		seen[f] = false // while it is worked out
		s := c.wb.Sheet(f.sheet)
		if s == nil || c.j.cycle[f] {
			return false
		}
		if _, legacy := legacyArray(s, f.row, f.col); legacy {
			return false
		}
		_, _, fill, ok := book.ArrayAt(f.sheet, f.row, f.col)
		if !ok || fill.R1 != f.row || fill.C1 != f.col {
			return false
		}
		eng.Eval(f.sheet, f.row, f.col, calcOf(f))
		if a, done := eng.ArrayOf(f.sheet, f.row, f.col); done && a.Rows*a.Cols > 1 {
			seen[f], _ = spillBlocked(s, tablesIn(s), grid.Range{R1: f.row, C1: f.col, R2: f.row + a.Rows - 1, C2: f.col + a.Cols - 1}, grid.Range(fill), f.row, f.col)
		}
		return seen[f]
	}
	c.j.dynamic = func(sheet string, row, col int) bool {
		s := c.wb.Sheet(sheet)
		if s == nil {
			return false
		}
		if _, legacy := legacyArray(s, row, col); legacy {
			return false
		}
		_, _, fill, ok := book.ArrayAt(sheet, row, col)
		return ok && fill.R1 == row && fill.C1 == col
	}
	c.j.oneCell = func(sheet string, row, col int) bool {
		s := c.wb.Sheet(sheet)
		if s == nil {
			return false
		}
		rg, ok := legacyArray(s, row, col)
		return ok && rg.Rows()*rg.Cols() == 1
	}
}

// errUnsupported marks formulas the engine cannot compute although Excel
// can (functions it does not have, links to other workbooks).
var errUnsupported = errors.New("not supported by the sheets calculator")
