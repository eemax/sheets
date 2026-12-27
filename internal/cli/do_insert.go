package cli

import (
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// All insertions within or at either edge of the blank lines just
// inserted move the same original cells. Move them once, while running
// each command with its own arguments for the checks and the report.
type insertBlock struct {
	sheet string
	at, n int
}

func (edit batchEdit) block(wb *grid.Workbook) insertBlock {
	cols := edit.insert == "cols insert"
	sheet, at, to, err := lineSpec(wb, edit.target, cols)
	if err != nil || sheet == "" {
		return insertBlock{}
	}
	n, err := insertCount(sheet, at, to, max(1, edit.count), edit.count != 0, cols)
	if err != nil || n > grid.MaxRows || cols && n > grid.MaxCols {
		return insertBlock{}
	}
	return insertBlock{sheet, at, n}
}

func (b insertBlock) takes(next insertBlock) bool {
	return b.sheet == next.sheet && b.at <= next.at && next.at <= b.at+b.n && next.n > 0
}

func (b insertBlock) room(wb *grid.Workbook, cols bool) bool {
	used := wb.Sheet(b.sheet).Used()
	if cols {
		return max(used.C2, b.at) <= grid.MaxCols-b.n
	}
	return max(used.R2, b.at) <= grid.MaxRows-b.n
}

// A cell formula follows a single boundary by the sum of the displacements.
// Recalculate at the end: an insert reports no intermediate value, and
// tryRun replays separately on a warning. Don't skip a calculation that
// could have a transient warning (e.g. INDIRECT pointing at itself).
func followsInserts(text string) bool {
	if !strings.ContainsAny(text, "(![") {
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

// The first insertion has already run by itself, including any notice
// that the new row took its header's look.
func (a *app) startInserts(ed book.Editor, prev batchEdit, steps []step) int {
	wb := ed.Workbook()
	plan := steps[0].edit
	block := plan.block(wb)
	if !prev.block(wb).takes(block) {
		ed.Close()
		return 1
	}
	n := 1
	for n < len(steps) && plan.compatible(steps[n].edit) {
		next := steps[n].edit.block(wb)
		if !block.takes(next) {
			break
		}
		block.n += next.n
		n++
	}
	if n < 2 || !block.room(wb, plan.insert == "cols insert") || !plan.independent(wb) {
		ed.Close()
		return n
	}
	a.runEd = &editRun{Editor: ed, left: n, insert: block}
	return n
}

func (r *editRun) InsertRows(sheet string, at, n int) error {
	if r.left != 1 {
		return nil
	}
	return r.Editor.InsertRows(sheet, r.insert.at, r.insert.n)
}

func (r *editRun) InsertCols(sheet string, at, n int) error {
	if r.left != 1 {
		return nil
	}
	return r.Editor.InsertCols(sheet, r.insert.at, r.insert.n)
}
