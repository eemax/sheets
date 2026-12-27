package cli

import (
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

func (edit batchEdit) insertion(wb *grid.Workbook) xlsx.LineOp {
	cols := edit.insert == "cols insert"
	sheet, at, to, err := lineSpec(wb, edit.target, cols)
	if err != nil || sheet == "" {
		return xlsx.LineOp{}
	}
	n, err := insertCount(sheet, at, to, max(1, edit.count), edit.count != 0, cols)
	if err != nil || n > grid.MaxRows || cols && n > grid.MaxCols {
		return xlsx.LineOp{}
	}
	return xlsx.LineOp{Sheet: sheet, Cols: cols, At: at, N: n}
}

// An insert reports no intermediate value, and tryRun replays separately
// on a warning. Don't skip a calculation that could have a transient
// warning (e.g. INDIRECT pointing at itself). Names themselves move with
// the cells; only a formula reading one needs the intermediate versions.
func followsInserts(text string, named bool) bool {
	if !named && !strings.ContainsAny(text, "(![") {
		return true
	}
	d := formula.DepsOf(text)
	if d.Volatile || d.External || d.Multi || len(d.Names)+len(d.Tables)+len(d.Joins) > 0 {
		return false
	}
	for _, name := range formula.Calls(text) {
		if !engine.Has(name) {
			return false
		}
	}
	return true
}

// Tables grow and fill formulas, filters can hide the new rows, and
// arrays can change what they cover. Don't batch through any of those.
// A merge, table or filter on another sheet, or before all the new lines,
// is not in their way. Charts, names and rules follow through relines.
func insertsTogether(wb *grid.Workbook, op xlsx.LineOp) bool {
	last := func(r grid.Range) int {
		if op.Cols {
			return r.C2
		}
		return r.R2
	}
	for _, s := range wb.Sheets {
		if s.Name == op.Sheet {
			for _, t := range s.Tables {
				if last(t.Range) >= op.At {
					return false
				}
			}
			for _, m := range s.Merges {
				if last(m) >= op.At {
					return false
				}
			}
			if s.FilterInUse() && (s.Filter.Empty() || last(s.Filter) >= op.At) {
				return false
			}
		}
		if len(s.WhatIf) != 0 {
			return false
		}
		for _, a := range s.Arrays {
			// Even an array on another sheet could read this one through
			// another formula. A constant array cannot.
			anchor := s.Get(a.R1, a.C1)
			if s.Name == op.Sheet && (last(a) >= op.At || anchor.Kind == grid.Error && anchor.Text == engine.ErrSpill) {
				return false // an insertion below a blocked spill can free it
			}
			d := formula.DepsOf(anchor.Formula)
			if len(d.Refs) != 0 || d.Position {
				return false
			}
		}
		separate := false
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			if !separate {
				separate = c.Pending || c.Unprefixed || c.Formula != "" && !followsInserts(c.Formula, len(wb.Names) > 0)
			}
		})
		if separate {
			return false
		}
	}
	return true
}

// The first insertion has already run by itself, including any notice
// that the new row took its header's look. Keep each command's checks
// and output, and move the cells once, at the last command.
func (a *app) startInserts(ed book.Editor, steps []step) int {
	wb := ed.Workbook()
	plan := steps[0].edit
	first := plan.insertion(wb)
	if first.N == 0 {
		ed.Close()
		return 1
	}
	end, last := grid.MaxRows, wb.Sheet(first.Sheet).Used().R2
	if first.Cols {
		end, last = grid.MaxCols, wb.Sheet(first.Sheet).Used().C2
	}
	var ops []xlsx.LineOp
	total := 0
	for _, st := range steps {
		if !plan.compatible(st.edit) {
			break
		}
		next := st.edit.insertion(wb)
		if next.Sheet != first.Sheet || max(last, next.At) > end-total-next.N {
			break
		}
		first.At = min(first.At, next.At)
		total += next.N
		ops = append(ops, next)
	}
	if len(ops) < 2 || !insertsTogether(wb, first) {
		ed.Close()
		return max(1, len(ops))
	}
	a.runEd = &editRun{Editor: ed, left: len(ops), inserts: ops}
	return len(ops)
}

func (r *editRun) InsertRows(sheet string, at, n int) error {
	if r.left != 1 {
		return nil
	}
	return xlsx.InsertTogether(r.Editor, r.inserts)
}

func (r *editRun) InsertCols(sheet string, at, n int) error {
	return r.InsertRows(sheet, at, n)
}
