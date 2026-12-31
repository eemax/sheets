package xlsx

import (
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// RowDeletes takes whole rows from one sheet of a freshly opened editor,
// from the bottom up. Until something else reads or edits the workbook they
// need just one pass over the cells and formulas. The individual operations
// still stand in the history, for reports and for leading cells.
type RowDeletes struct {
	sheet  string
	runs   []grid.Run
	wb     *grid.Workbook
	used   grid.Range
	tables []tableNow
	stream *StreamEditor
	full   *Editor
}

// DeletingRows begins a run. Where an edit can need a decision based on
// the workbook as the preceding edit left it, let DeleteRows do it alone.
func DeletingRows(ed interface{ Workbook() *grid.Workbook }, sheet string) *RowDeletes {
	d := &RowDeletes{sheet: sheet}
	switch e := ed.(type) {
	case *Auto:
		d.stream, d.full = e.s, e.e
	case *Editor:
		d.full = e
	default:
		return nil
	}
	d.wb = ed.Workbook()
	sh := d.wb.Sheet(sheet)
	if sh == nil || len(sh.Pivots)+len(sh.Outline.FoldedRows) != 0 {
		return nil
	}
	for _, other := range d.wb.Sheets {
		if len(other.Spills)+len(other.WhatIf) != 0 {
			return nil
		}
		for _, a := range other.Arrays {
			if a.Rows()*a.Cols() > 1 {
				return nil
			}
		}
	}
	if d.stream != nil {
		d.tables = d.stream.tablesNow(sheet)
	} else {
		d.tables = d.full.tablesOn(sheet)
	}
	d.used = sh.Used()
	return d
}

// Spanned proves that a range covers every used column. Deletions alone
// can only narrow the sheet; if in doubt ask the workbook as it now is.
func (d *RowDeletes) Spanned(sheet string, r grid.Range) bool {
	return d != nil && d.sheet == sheet && r.C1 <= d.used.C1 && r.C2 >= d.used.C2
}

// Constant answers the common test before a bottom-up delete. A constant
// above all the removed rows cannot have changed. A formula (even here)
// may read those rows, so let the editor work it out before answering.
func (d *RowDeletes) Constant(sheet string, row, col int) (*grid.Cell, bool) {
	if d == nil || sheet != d.sheet || len(d.runs) == 0 || row >= d.runs[len(d.runs)-1].From {
		return nil, false
	}
	c := d.wb.Sheet(sheet).At(row, col)
	return c, c == nil || c.Formula == "" && !c.Pending
}

// Add returns false to have the caller finish the run and make this
// deletion in the ordinary way. In particular a refusal must be catchable
// at the call that made it, not at the next read.
func (d *RowDeletes) Add(sheet string, from, to int) bool {
	work.Poll()
	if d == nil || sheet != d.sheet || from < 1 || to < from || to > grid.MaxRows || len(d.runs) > 0 && to >= d.runs[len(d.runs)-1].From {
		return false
	}
	sh := d.wb.Sheet(sheet)
	if from <= sh.Filter.R1 && sh.Filter.R1 <= to || from != to && sh.Filtered() && hiddenAmong(d.wb, sheet, from, to) != nil {
		return false
	}
	for _, t := range d.tables {
		if t.keepsRows(from, to) != nil || t.totals > 0 && from <= t.ref.R2 && to >= t.ref.R2 {
			return false
		}
	}
	for i := range d.tables {
		r := &d.tables[i].ref
		if r.R1 > to {
			r.R1 -= to - from + 1
			r.R2 -= to - from + 1
		} else if r.R2 >= from {
			r.R1 = min(r.R1, from)
			r.R2 -= min(r.R2, to) - from + 1
		}
	}
	d.runs = append(d.runs, grid.Run{From: from, To: to})
	return true
}

// Apply makes the pending edits. A single deletion goes the usual way.
func (d *RowDeletes) Apply() error {
	if d == nil || len(d.runs) == 0 {
		return nil
	}
	if len(d.runs) == 1 {
		r := d.runs[0]
		if d.stream != nil {
			return d.stream.DeleteRows(d.sheet, r.From, r.To)
		}
		return d.full.DeleteRows(d.sheet, r.From, r.To)
	}
	rows := grid.Deleted(d.runs)
	change := lineImpact{
		target: d.sheet,
		hit:    func(r grid.Range) bool { return rows.Through(r.R2) != rows.Through(r.R1-1) },
		move:   func(r, c int) (int, int, bool) { row, ok := rows.Now(r); return row, c, ok },
	}
	if d.stream != nil {
		return d.stream.applyLines(change, streamOp{kind: 'd', sheet: d.sheet}, nil, d.runs, rows)
	}
	e := d.full
	if err := e.relines(d.sheet, false, true, nil,
		func(f, home string) string { return formula.DeleteRows(f, home, d.sheet, rows) },
		change.hit, change.move, func() error {
			// The table parts follow the range rewrites, not excelize's
			// adjustment (which would need to see all the cells).
			return e.withoutTables(d.sheet, func() error { return e.f.removeRuns(d.sheet, d.runs, rows, false) })
		}); err != nil {
		return err
	}
	if err := e.moveSplit(d.sheet, false, func(n int) int { return n - rows.Through(n) }); err != nil {
		return err
	}
	e.shiftExtent(d.sheet, func(r grid.Range) grid.Range {
		r.R1, _ = rows.Now(r.R1)
		r.R2 -= rows.Through(r.R2)
		return r
	})
	for _, run := range d.runs {
		e.recordOp(LineOp{Sheet: d.sheet, At: run.From, N: run.From - run.To - 1})
	}
	return nil
}
