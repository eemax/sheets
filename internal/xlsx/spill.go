package xlsx

import (
	"cmp"
	"maps"
	"math"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// Dynamic arrays (Excel 365 formulas whose result spills into the cells
// below and to the right) are saved as Excel saves them: the formula's
// range covers its result, and the other cells of that range hold their
// values. So every reader of the file (pandas, LibreOffice, previews) sees
// the whole result, not its first cell alone. A result that would land on
// other cells or on merged ones is #SPILL!, as in Excel, and so is one that
// would land on another array's result: the array whose result stands there
// keeps its cells, and of two laid out together, the one entered first. What
// is written into an array's result stays, and the array gives way: it shows
// #SPILL! alone until that cell is cleared (see yieldSpill).

// maxSpill bounds the results laid out, in cells (300,000 take some 5 seconds
// and 900 MB). A larger one has its range alone, without values: it is unknown,
// and so is what reads a cell there (judge.tooLarge). Excel fills it in on open.
const maxSpill = 300_000

// spillResults lays out the results of the dynamic arrays computed over
// their spill ranges. It reports whether a range or a value changed, so
// that what reads them needs working out again.
func (e *Editor) spillResults(res calcResult) (bool, error) {
	if len(res.arrays) == 0 {
		return false, nil
	}
	wb, err := e.stateNow()
	if err != nil {
		return false, err
	}
	changed := false
	// Those entered this session after the others, as they were entered; the
	// rest in the workbook's order, so the same edit lays them out the same way
	// on every run.
	keys := slices.SortedFunc(maps.Keys(res.arrays), func(a, b cellKey) int {
		return cmp.Or(cmp.Compare(e.entered[a], e.entered[b]), cmp.Compare(e.sheetIndex(res.arrays[a].sheet), e.sheetIndex(res.arrays[b].sheet)), cmp.Compare(a.row, b.row), cmp.Compare(a.col, b.col))
	})
	laid := map[string]*grid.Areas{} // by lower-cased sheet, those laid out in this pass
	for _, k := range keys {
		sp := res.arrays[k]
		a := sp.arr
		if a == nil {
			continue
		}
		large := a.Rows*a.Cols > maxSpill
		sheet, anchor := sp.sheet, [2]int{k.row, k.col}
		s := wb.Sheet(sheet)
		if s == nil {
			continue
		}
		if e.layouts == nil {
			e.layouts = map[string]*layout{}
		}
		lay := e.layouts[sheet]
		if lay == nil {
			lay = &layout{spills: map[[2]int]grid.Range{}}
			e.layouts[sheet] = lay
		}
		if lay.spills == nil {
			lay.spills = map[[2]int]grid.Range{}
		}
		here := grid.Range{R1: k.row, C1: k.col, R2: k.row, C2: k.col}
		old, ok := lay.spills[anchor]
		if !ok {
			old = here
		}
		want := grid.Range{R1: k.row, C1: k.col, R2: k.row + a.Rows - 1, C2: k.col + a.Cols - 1}
		if e.entered[k] != 0 && want.Rows()*want.Cols() > 1 {
			if err := checkPivot(s, nil, want); err != nil {
				return false, err
			}
		}
		blocked, merged := spillBlocked(s, e.tableRanges(sheet), want, old, k.row, k.col)
		// What this pass laid out is not in s yet.
		before := laid[strings.ToLower(sheet)]
		if before == nil {
			before = &grid.Areas{}
			laid[strings.ToLower(sheet)] = before
		}
		if !blocked && before.Meet(want) {
			blocked = true
		}
		if blocked {
			pivotErr := checkPivot(s, nil, want)
			want = here
			res.results[k.sheet][grid.CellName(k.row, k.col)] = grid.Cell{Kind: grid.Error, Text: "#SPILL!"}
			res.dropped[k] = "#SPILL!: the result would cover cells that hold values; clear them"
			if pivotErr != nil {
				res.dropped[k] = "#SPILL!: " + pivotErr.Error()
			} else if merged {
				res.dropped[k] = "#SPILL!: the result would cover merged cells; unmerge them"
			}
		}
		if f := e.resFormulas[k]; f == nil || e.isBlocked(f) != blocked {
			// What reads it gets #SPILL!, or its result, from now on.
			if e.blocked == nil {
				e.blocked = map[cellKey]bool{}
			}
			e.blocked[k] = blocked
			e.edits++
			changed = true
		}
		before.Add(want)
		// Working out the results had excelize write the sheet and let go of it: before
		// a cell is written it is read again, in pieces side by side.
		loaded := false
		load := func() {
			if !loaded {
				loaded = true
				e.ready(sheet)
			}
		}
		// The cells the old result filled and the new one leaves.
		var clearErr error
		s.Each(old, func(r, c int, cell *grid.Cell) {
			if clearErr != nil || r == k.row && c == k.col || want.Contains(r, c) && !large || cell.Formula != "" || cell.IsEmpty() {
				return
			}
			load()
			clearErr = e.f.SetCellDefault(sheet, grid.CellName(r, c), "")
			e.touchSpill(sheet, r, c, *cell, grid.Cell{})
			changed = true
		})
		if clearErr != nil {
			return false, clearErr
		}
		if !blocked && !large {
			for i := 0; i < a.Rows; i++ {
				for j := 0; j < a.Cols; j++ {
					if i == 0 && j == 0 {
						continue
					}
					r, c := k.row+i, k.col+j
					v := spillValue(a.At(i, j))
					now := s.Get(r, c)
					if now.Kind == v.Kind && now.Num == v.Num && now.Text == v.Text && now.Bool == v.Bool && now.Formula == "" {
						continue
					}
					load()
					if err := e.putValue(sheet, r, c, v); err != nil {
						return false, err
					}
					e.grow(sheet, grid.Range{R1: r, C1: c, R2: r, C2: c})
					e.touchSpill(sheet, r, c, now, v)
					changed = true
				}
			}
		}
		if want != old {
			load()
			cell := grid.CellName(k.row, k.col)
			f, err := e.f.GetCellFormula(sheet, cell)
			if err != nil {
				return false, err
			}
			if err := e.f.SetCellFormula(sheet, cell, f, arrayOver(want.String())...); err != nil {
				return false, err
			}
			e.patches.markCell(sheet, cell, true)
			lay.setSpill(anchor, want)
			if large && !blocked {
				e.rereadArea(sheet, want)
			}
			e.edits++
			changed = true
		}
	}
	return changed, nil
}

// rereadArea has the formulas that read a range worked out again, where no cell
// of it changed: a result too large to lay out stands there from now on.
func (e *Editor) rereadArea(sheet string, area grid.Range) {
	rs := e.resolver()
	for _, f := range e.resFormulas {
		refs, ok := rs.ranges(f.sheet, f.row, f.col, formula.DepsOf(calcOf(f)), 0)
		if !ok || slices.ContainsFunc(refs, func(r formula.Ref) bool {
			return strings.EqualFold(cmp.Or(r.Sheet, f.sheet), sheet) && !r.Range.Intersect(area).Empty()
		}) {
			e.mustRecompute(f.sheet, f.row, f.col)
		}
	}
}

// spillBlocked tells whether a dynamic array's result finds no room: the
// sheet ends, a value stands in its way (but what its own result filled
// before, old), an Excel table, or, merged, only merged cells.
func spillBlocked(s *grid.Sheet, tables []grid.Range, want, old grid.Range, row, col int) (blocked, merged bool) {
	if want.R2 > grid.MaxRows || want.C2 > grid.MaxCols {
		return true, false
	}
	if want.Rows()*want.Cols() > 1 && (overlaps(tables, []grid.Range{want}) || checkPivot(s, nil, want) != nil) {
		return true, false // nothing spills in an Excel table
	}
	s.Each(want, func(r, c int, cell *grid.Cell) {
		if r == row && c == col || cell.IsEmpty() || old.Contains(r, c) && cell.Formula == "" {
			return
		}
		blocked = true
	})
	merged = !blocked && want.Rows()*want.Cols() > 1 && overlaps(s.Merges, []grid.Range{want})
	return blocked || merged, merged
}

// tablesIn are the ranges of a sheet's Excel tables.
func tablesIn(s *grid.Sheet) []grid.Range {
	out := make([]grid.Range, len(s.Tables))
	for i, t := range s.Tables {
		out[i] = t.Range
	}
	return out
}

// tableRanges is tablesIn as the tables are now, with the rows and columns
// this session's typing had them take in.
func (e *Editor) tableRanges(sheet string) []grid.Range {
	var out []grid.Range
	for _, t := range e.tablesOn(sheet) {
		out = append(out, t.ref)
	}
	return out
}

// tookSpills has the dynamic arrays whose cells a table of the sheet took in
// worked out again: they have no room there.
func (e *Editor) tookSpills(sheet string) {
	lay := e.layouts[sheet]
	if lay == nil || len(lay.spills) == 0 {
		return
	}
	tables := e.tableRanges(sheet)
	for a, rg := range lay.wideSpills() {
		if overlaps(tables, []grid.Range{rg}) {
			e.mustRecompute(sheet, a[0], a[1])
		}
	}
}

// moveArrays has what is known of the dynamic arrays by where they stand
// follow an edit of rows, columns or sheets.
func (e *Editor) moveArrays(move func(cellKey) (cellKey, bool)) {
	entered, blocked := map[cellKey]int{}, map[cellKey]bool{}
	for k, n := range e.entered {
		if to, ok := move(k); ok {
			entered[to] = n
		}
	}
	for k, b := range e.blocked {
		if to, ok := move(k); ok {
			blocked[to] = b
		}
	}
	e.entered, e.blocked = entered, blocked
}

// isBlocked tells whether a dynamic array shows #SPILL!: as this session laid
// it out, or as the file has it.
func (e *Editor) isBlocked(f *formulaAt) bool {
	if b, known := e.blocked[keyOf(f.sheet, f.row, f.col)]; known {
		return b
	}
	return f.stored.Kind == grid.Error && f.stored.Text == engine.ErrSpill && e.wasDynamic(f.sheet, grid.CellName(f.row, f.col))
}

// cellInWay is a cell written into the result of a dynamic array.
type cellInWay struct {
	sheet  string
	cell   string
	anchor cellKey
	at     string
}

// enteredArray notes a dynamic array entered, for which of two is first.
func (e *Editor) enteredArray(sheet, cell string) {
	if e.entered == nil {
		e.entered = map[cellKey]int{}
	}
	row, col, _ := grid.ParseCell(cell)
	k := keyOf(sheet, row, col)
	e.enteredLast++
	e.entered[k] = e.enteredLast
}

// filledBy is the cell of the dynamic array whose result fills a cell other than its own.
// Emptying such a cell changes nothing in Excel: the result stands there again.
func (e *Editor) filledBy(sheet string, row, col int) (string, bool) {
	lay := e.layouts[sheet]
	if lay == nil {
		return "", false
	}
	for a, rg := range lay.wideSpills() {
		if rg.Contains(row, col) && (a[0] != row || a[1] != col) {
			return grid.CellName(a[0], a[1]), true
		}
	}
	return "", false
}

// yieldSpill makes the dynamic array whose result fills a cell give way to
// what is about to be written there, as Excel does: its other cells are
// emptied, and it is computed again, alone in its cell. What was written then
// blocks it (#SPILL!), unless its result no longer reaches that far.
func (e *Editor) yieldSpill(sheet string, row, col int) error {
	lay := e.layouts[sheet]
	if lay == nil {
		return nil
	}
	for a, rg := range lay.wideSpills() {
		if !rg.Contains(row, col) || a[0] == row && a[1] == col {
			continue
		}
		for r := rg.R1; r <= rg.R2; r++ {
			for c := rg.C1; c <= rg.C2; c++ {
				if r == a[0] && c == a[1] || r == row && c == col {
					continue
				}
				cell := grid.CellName(r, c)
				if f, err := e.f.GetCellFormula(sheet, cell); err != nil || f != "" {
					continue
				}
				// An empty text shows nothing, and is a value in the way all the same.
				v, err := e.f.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true})
				if err != nil {
					return err
				}
				if kind, err := e.f.GetCellType(sheet, cell); err != nil || v == "" && kind == excelize.CellTypeUnset {
					continue
				}
				was := grid.Cell{}
				if s := e.wb.Sheet(sheet); s != nil {
					was = s.Get(r, c)
				}
				if err := e.putValue(sheet, r, c, grid.Cell{}); err != nil {
					return err
				}
				e.touchSpill(sheet, r, c, was, grid.Cell{})
			}
		}
		at := grid.CellName(a[0], a[1])
		f, err := e.f.GetCellFormula(sheet, at)
		if err != nil {
			return err
		}
		if f != "" {
			t := excelize.STCellFormulaTypeArray
			if err := e.f.SetCellFormula(sheet, at, f, excelize.FormulaOpts{Type: &t, Ref: &at}); err != nil {
				return err
			}
		}
		lay.setSpill(a, grid.Range{R1: a[0], C1: a[1], R2: a[0], C2: a[1]})
		e.mustRecompute(sheet, a[0], a[1])
		e.edits++
		e.inWay = append(e.inWay, cellInWay{sheet, grid.CellName(row, col), keyOf(sheet, a[0], a[1]), at})
		return nil // arrays' results do not meet
	}
	return nil
}

// spillAgain has the arrays that show #SPILL! worked out again when the
// session changed a cell they may reach: cleared, or left by another array
// that shrank, it may be what blocked one. It tells whether there were any
// not worked out yet. (Lines and merges: see relines and mergesChanged.)
func (e *Editor) spillAgain() bool {
	found := false
	e.eachBlocked("", func(sheet string, a [2]int) {
		if e.recompute[keyOf(sheet, a[0], a[1])] {
			return
		}
		for k := range e.changed.all() {
			if strings.EqualFold(k.sheet, sheet) && k.row >= a[0] && k.col >= a[1] && (k.row != a[0] || k.col != a[1]) {
				e.mustRecompute(sheet, a[0], a[1])
				found = true
				return
			}
		}
	})
	return found
}

// eachBlocked goes over the dynamic arrays that show #SPILL!, on one sheet or
// on all, where they stand now.
func (e *Editor) eachBlocked(only string, fn func(sheet string, at [2]int)) {
	var now map[cellKey]*formulaAt // costs a pass over the workbook: few files need it
	for sheet, lay := range e.layouts {
		if lay == nil || only != "" && !strings.EqualFold(only, sheet) {
			continue
		}
		for a, rg := range lay.spills {
			if rg.Rows()*rg.Cols() > 1 {
				continue
			}
			if now == nil {
				var err error
				if now, err = e.formulasNow(); err != nil {
					return
				}
			}
			if f := now[keyOf(sheet, a[0], a[1])]; f != nil && e.isBlocked(f) {
				fn(sheet, a)
			}
		}
	}
}

// mergesChanged is called where merges are made or undone, once for all of them
// (it can cost a pass over the workbook): it forgets the merges read, and has
// the arrays rs may block, or no longer block, worked out again. A merge pasted
// or moved needs none: neither is let onto an array's results.
func (e *Editor) mergesChanged(sheet string, rs ...grid.Range) {
	if len(rs) == 0 {
		return
	}
	e.dropMerges()
	mark := func(a [2]int) { e.mustRecompute(sheet, a[0], a[1]) }
	e.eachBlocked(sheet, func(_ string, a [2]int) { mark(a) })
	if lay := e.layouts[sheet]; lay != nil {
		for a, rg := range lay.spills {
			if overlaps([]grid.Range{rg}, rs) {
				mark(a)
			}
		}
	}
}

// inWayWarnings says which cells written stopped an array's result.
func (e *Editor) inWayWarnings(res calcResult) []string {
	var out []string
	for _, w := range e.inWay {
		if v, ok := res.results[w.anchor.sheet][w.at]; ok && v.Kind == grid.Error && v.Text == "#SPILL!" {
			ref := grid.QuoteSheet(w.sheet) + "!"
			out = append(out, ref+w.cell+" is in the way of the dynamic array in "+ref+w.at+", which shows #SPILL! now; clear "+ref+w.cell+" and it spills again")
		}
	}
	e.inWay = nil
	return out
}

// keepSpills adds the values of the spill ranges to the results stored,
// so that saving keeps them in the range of their formula.
func (e *Editor) keepSpills(res calcResult) {
	for k, sp := range res.arrays {
		lay := e.layouts[sp.sheet]
		if lay == nil {
			continue
		}
		rg, ok := lay.spills[[2]int{k.row, k.col}]
		if !ok || sp.arr == nil || sp.arr.Rows*sp.arr.Cols > maxSpill || rg.Rows() != sp.arr.Rows || rg.Cols() != sp.arr.Cols {
			continue
		}
		for i := 0; i < sp.arr.Rows; i++ {
			for j := 0; j < sp.arr.Cols; j++ {
				if i > 0 || j > 0 {
					e.patches.results[k.sheet][grid.CellName(k.row+i, k.col+j)] = spillValue(sp.arr.At(i, j))
				}
			}
		}
	}
}

// spillValue is an element of a result as a cell of its spill range holds
// it: a blank shows as 0, as in Excel.
func spillValue(v engine.Value) grid.Cell {
	if v.Kind == engine.Empty {
		return grid.Cell{Kind: grid.Number}
	}
	return calcToCell(v)
}

// putValue writes a value into a cell, an error value as one.
func (e *Editor) putValue(sheet string, row, col int, v grid.Cell) error {
	cell := grid.CellName(row, col)
	delete(e.patches.errorCells[sheet], cell)
	e.dropMeta(sheet, row, col)
	switch v.Kind {
	case grid.Number:
		return e.setNumber(sheet, cell, v.Num)
	case grid.Text:
		return setText(e.f, sheet, cell, v.Text)
	case grid.Bool:
		return e.f.SetCellBool(sheet, cell, v.Bool)
	case grid.Error:
		if err := e.f.SetCellDefault(sheet, cell, v.Text); err != nil {
			return err
		}
		if e.patches.errorCells[sheet] == nil {
			e.patches.errorCells[sheet] = map[string]bool{}
		}
		e.patches.errorCells[sheet][cell] = true
		return nil
	}
	return e.f.SetCellDefault(sheet, cell, "")
}

// setNumber stores a number, one of many digits with an exponent: excelize
// writes 1E+300 out in full, and Excel calls a file with it damaged.
func (e *Editor) setNumber(sheet, cell string, n float64) error {
	if a := math.Abs(n); a == 0 || a >= 1e-9 && a < 1e21 {
		return e.f.SetCellFloat(sheet, cell, n, -1, 64)
	}
	return e.f.SetCellDefault(sheet, cell, strconv.FormatFloat(n, 'g', -1, 64))
}

// SpillsAt reports whether the result just evaluated covers more than its anchor.
func (e *Editor) SpillsAt(sheet string, row, col int) bool {
	if e.res == nil {
		return false
	}
	a := e.res.arrays[keyOf(sheet, row, col)].arr
	return a != nil && (a.Rows > 1 || a.Cols > 1)
}

func (a *Auto) SpillsAt(sheet string, row, col int) bool {
	return a.e != nil && a.e.SpillsAt(sheet, row, col)
}
