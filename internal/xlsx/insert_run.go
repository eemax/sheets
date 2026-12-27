package xlsx

import (
	"fmt"
	"math/bits"
	"reflect"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// InsertTogether is for a run of whole-line inserts on one sheet, with
// no intermediate results needed (see cli.startInserts). As with other
// shared runs, any error sends the caller back to individual commands.
func InsertTogether(editor interface {
	Workbook() *grid.Workbook
	InsertRows(string, int, int) error
	InsertCols(string, int, int) error
}, ops []LineOp) error {
	first := ops[0]
	sheet, cols := first.Sheet, first.Cols
	together, n := true, 0
	for _, op := range ops {
		together = together && first.At <= op.At && op.At <= first.At+n
		n += op.N
	}
	s := editor.Workbook().Sheet(sheet)
	// The first row under a header may need a notice of its own.
	underHeader := func(at int) bool {
		return !cols && rowKind(s, at-1, grid.MaxCols) == rowText && rowKind(s, at, grid.MaxCols) != rowEmptyKind
	}
	if together {
		if underHeader(first.At) {
			return errUpgrade
		}
		if cols {
			return editor.InsertCols(sheet, first.At, n)
		}
		return editor.InsertRows(sheet, first.At, n)
	}
	e, err := runEditor(editor, sheet)
	if err != nil {
		return err
	}
	m := insertMap{ops: ops, before: boundaries(ops), sheet: sheet, cols: cols}
	// The first boundary and total count are conservative for room.
	if err := roomFor(s, sheet, e.used(sheet), cols, m.before[0], n); err != nil {
		return err
	}
	// A folded group can lose its mark, and a header can give its look
	// to the first row alone. Preserve those intermediate reports.
	if cols && len(s.Outline.Cols)+len(s.Outline.FoldedCols) != 0 ||
		!cols && len(s.Outline.Rows)+len(s.Outline.FoldedRows) != 0 {
		return errUpgrade
	}
	for i, at := range m.before {
		if i > 0 && at == m.before[i-1] {
			continue
		}
		if underHeader(at) {
			return errUpgrade
		}
		if err := e.checkLines(sheet, cols, at, at, true); err != nil {
			return err
		}
		if err := e.cutsArray(sheet, cols, at, at-1); err != nil {
			return err
		}
	}
	// Splicing replays one move at a time. For several boundaries
	// use the whole editor's one pass over the original cells instead.
	if e.thin != nil {
		e.thin.whole("inserting lines at several places together")
		return errUpgrade
	}
	if err := e.relineWith(sheet, cols, true, m, m.rewrite, m.hit, m.move, func() error {
		return e.withoutTables(sheet, func() error { return m.insert(e) })
	}); err != nil {
		return err
	}
	e.shiftExtent(sheet, func(r grid.Range) grid.Range {
		r.R1, r.C1, _ = m.move(r.R1, r.C1)
		r.R2, r.C2, _ = m.move(r.R2, r.C2)
		return r
	})
	for _, op := range ops {
		if err := e.movePanes(sheet, cols, op.At, op.At+op.N-1, true); err != nil {
			return err
		}
		e.recordOp(op)
	}
	// Consecutive blanks take the same original neighbours' looks.
	lay := e.layouts[sheet]
	plain := lay != nil && !lay.styled && len(lay.styledCells())+len(lay.rows) == 0
	for i := 0; i < n; {
		j := i + 1
		for j < n && m.before[j] == m.before[i] {
			j++
		}
		at := m.before[i] + i
		if cols {
			if set, why := e.hasWidth(sheet, at-1); !plain || why != nil || set {
				err = e.lookCols(sheet, at, j-i)
			}
		} else {
			err = e.lookRows(sheet, at-1, at, j-i, 0, 0)
		}
		if err != nil {
			return err
		}
		i = j
	}
	return nil
}

// before holds the original line before which each blank ends up,
// sorted. A line moves once for each boundary at or before it.
type insertMap struct {
	ops    []LineOp
	before []int
	sheet  string
	cols   bool
}

// Commands give their positions *after* the preceding ones. Walk them
// backwards, marking off the final positions of later blanks. The kth
// free position is then where line k ends up. A Fenwick tree counts
// free positions so even a run in reverse order needs no list shifts.
func boundaries(ops []LineOp) []int {
	end, count := 0, 0
	for _, op := range ops {
		end = max(end, op.At-1) + op.N
		count += op.N
	}
	free := make([]int, end+1)
	for i := 1; i <= end; i++ {
		free[i] = i & -i
	}
	out := make([]int, 0, count)
	for i := len(ops) - 1; i >= 0; i-- {
		for range ops[i].N {
			if len(out)&4095 == 0 {
				work.Poll()
			}
			at, k := 0, ops[i].At
			for bit := 1 << (bits.Len(uint(end)) - 1); bit > 0; bit >>= 1 {
				if next := at + bit; next <= end && free[next] < k {
					at, k = next, k-free[next]
				}
			}
			out = append(out, at+1)
			for j := at + 1; j <= end; j += j & -j {
				free[j]--
			}
		}
	}
	slices.Sort(out)
	for i := range out {
		out[i] -= i
	}
	return out
}

func (m insertMap) line(at int) int { return at + sort.SearchInts(m.before, at+1) }

func (m insertMap) move(r, c int) (int, int, bool) {
	if m.cols {
		return r, m.line(c), true
	}
	return m.line(r), c, true
}

func (m insertMap) hit(r grid.Range) bool {
	a, b, end := r.R1, r.R2, grid.MaxRows
	if m.cols {
		a, b, end = r.C1, r.C2, grid.MaxCols
	}
	return m.line(b) > end || m.line(b)-m.line(a) != b-a
}

// As in formula.InsertLines a range can grow to the end, while a cell
// pushed past it is lost. Keep the original spelling of untouched text.
func (m insertMap) rewrite(f, home string) string {
	// Lead skips external references. Use the same handling as a
	// single insertion for names or rules that may contain one.
	if strings.Contains(f, "[") {
		for _, op := range m.ops {
			f = formula.InsertLines(f, home, m.sheet, m.cols, op.At, op.N)
		}
		return f
	}
	changed := false
	out := formula.Lead(f, func(sheet string, a, b formula.Spot) (formula.Spot, formula.Spot, bool) {
		if sheet == "" {
			sheet = home
		}
		if !strings.EqualFold(sheet, m.sheet) {
			return a, b, true
		}
		first, last, end := &a.Row, &b.Row, grid.MaxRows
		if m.cols {
			first, last, end = &a.Col, &b.Col, grid.MaxCols
		}
		changed = changed || *first >= m.before[0] || *last >= m.before[0]
		*first, *last = m.line(*first), min(m.line(*last), end)
		return a, b, *first <= end
	})
	if !changed {
		return f
	}
	return out
}

// No table takes in any of the new lines. A rule does take in the
// blanks immediately after its last cell, up to the next original one.
func (m insertMap) grown(f, home, sheet string) string { return f }

func (m insertMap) into(le lineEdit) lineEdit {
	place := le.place
	le.place = func(r grid.Range) (grid.Range, bool) {
		now, ok := place(r)
		if ok {
			if m.cols {
				now.C2 = min(grid.MaxCols, m.line(r.C2+1)-1)
			} else {
				now.R2 = min(grid.MaxRows, m.line(r.R2+1)-1)
			}
		}
		return now, ok
	}
	return le
}

// Records can have several areas, some of them headers. Apply the
// ordinary test for growth at each step.
func (m insertMap) record(was, _ string) string {
	for _, op := range m.ops {
		in := lineInsert{cols: m.cols, at: op.At, n: op.N}
		was = in.record(was, formula.InsertLines(was, "", m.sheet, m.cols, op.At, op.N))
	}
	return was
}

// As in sheetFile.removeRows, while relines holds the formulas aside,
// let excelize move the other features without visiting every cell on
// every sheet for every insertion. Move the rows themselves once.
func (m insertMap) insert(e *Editor) error {
	kind, ok := worksheetType()
	if !ok {
		return errUpgrade
	}
	var original, rows reflect.Value
	for _, sh := range e.wb.Sheets {
		ws, err := e.worksheet(sh.Name)
		if err != nil || ws.Type() != kind {
			return errUpgrade
		}
		list := e.f.sheetData(ws).FieldByName("Row")
		was := reflect.ValueOf(list.Interface())
		list.SetZero()
		if sh.Name == m.sheet {
			original, rows = was, list
		} else {
			defer list.Set(was)
		}
	}
	for _, op := range m.ops {
		var err error
		if m.cols {
			err = e.f.InsertCols(m.sheet, grid.ColName(op.At), op.N)
		} else {
			err = e.f.InsertRows(m.sheet, op.At, op.N)
		}
		if err != nil {
			return err
		}
	}
	if !original.IsValid() || rows.Len() != 0 {
		return errUpgrade
	}
	length := original.Len()
	if !m.cols {
		length = m.line(length)
	}
	if length > grid.MaxRows {
		return errUpgrade
	}
	out := reflect.MakeSlice(rows.Type(), length, length)
	for i := range original.Len() {
		if i&255 == 0 {
			work.Poll()
		}
		row := original.Index(i)
		if row.FieldByName("R").Int() != int64(i+1) {
			return errUpgrade
		}
		r, _, _ := m.move(i+1, 0)
		out.Index(r - 1).Set(row)
		out.Index(r - 1).FieldByName("R").SetInt(int64(r))
		cells := row.FieldByName("C")
		for j := range cells.Len() {
			ref := cells.Index(j).FieldByName("R")
			was, col, ok := grid.ParseCell(ref.String())
			if !ok || was != i+1 {
				return fmt.Errorf("a cell of sheet %s has no place", grid.QuoteSheet(m.sheet))
			}
			if m.cols {
				col = m.line(col)
				if col > grid.MaxCols {
					return errUpgrade
				}
			}
			ref.SetString(grid.CellName(r, col))
		}
	}
	if m.cols {
		if !wholeRows(out) {
			return errUpgrade
		}
	} else {
		for i, at := range m.before {
			if at <= original.Len() {
				out.Index(at + i - 1).FieldByName("R").SetInt(int64(at + i))
			}
		}
	}
	rows.Set(out)
	return nil
}
