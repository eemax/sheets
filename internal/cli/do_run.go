package cli

import (
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
)

// A run of independent edits can use one editor. Still run each command:
// it owns the argument checks, diagnostics, and output (including JSON).
// Finish before any command that could read the result of an earlier one.
type editRun struct {
	book.Editor
	left    int
	total   int
	records xlsx.StyleRun
}

func (r *editRun) Close() error { return nil } // the batch closes it
func (r *editRun) Save(dry bool) error {
	if r.left == 1 {
		return r.Editor.Save(dry)
	}
	return nil
}

func (r *editRun) Style(sheet string, at grid.Range, l *book.Look) (book.StyleResult, error) {
	return r.records.Apply(r.Editor, sheet, at, l)
}

func (r *editRun) Validate(sheet string, at grid.Range, rule book.ValidationRule) (string, error) {
	return r.records.Validate(r.Editor, sheet, at, rule)
}

// Inserting consecutive blank lines at a single boundary is one insertion.
// The command still describes each line at the place it was asked for.
func (r *editRun) InsertRows(sheet string, at, n int) error {
	if r.left != r.total {
		return nil
	}
	return r.Editor.InsertRows(sheet, at, r.total*n)
}
func (r *editRun) InsertCols(sheet string, at, n int) error {
	if r.left != r.total {
		return nil
	}
	return r.Editor.InsertCols(sheet, at, r.total*n)
}

func (a *app) lineEditor(file string, create bool) (book.Editor, error) {
	if a.runEd != nil {
		return a.runEd, nil
	}
	return book.Edit(file, create)
}

func runKindOf(st step) string {
	w := st.args
	if len(w) < 3 || st.from != "" || st.input != nil {
		return ""
	}
	for _, arg := range w[1:] {
		if strings.HasPrefix(arg, "-") {
			return ""
		}
	}
	switch w[0] {
	case "rows", "cols":
		if len(w) == 3 && w[1] == "insert" && !strings.ContainsAny(w[2], "[:") {
			return w[0]
		}
	case "style", "note", "set", "link", "validate":
		ref, err := grid.ParseRef(w[1], nil)
		if err != nil || ref.Range == nil || ref.Range.Rows() != 1 || ref.Range.Cols() != 1 {
			return ""
		}
		if w[0] == "validate" {
			return "validate"
		}
		if w[0] == "style" {
			l, err := book.ParseLook(w[2:])
			if err == nil && l.Merge == nil && l.Width == 0 && l.Height == 0 && l.NumFmt == "" {
				return "style"
			}
		} else if len(w) == 3 {
			if w[0] == "note" || w[0] == "link" {
				return w[0]
			}
			if v := input.Parse(w[2], false); v.Formula == "" && (v.Kind == grid.Number || v.Kind == grid.Text || v.Kind == grid.Bool) && v.Fmt == (grid.Format{}) {
				return "set"
			}
		}
	}
	return ""
}

func (a *app) startRun(file string, all []step, first int) int {
	steps := all[first:]
	kind := runKindOf(steps[0])
	if kind == "" {
		return 1
	}
	n := 1
	lines := kind == "rows" || kind == "cols"
	// Only the first row inserted between a header and data can have
	// inherited the wrong look. Let it stand on its own in the report.
	if lines && (first == 0 || runKindOf(all[first-1]) != kind || all[first-1].args[2] != steps[0].args[2]) {
		return 1
	}
	for n < len(steps) && runKindOf(steps[n]) == kind {
		if lines && steps[n].args[2] != steps[0].args[2] {
			break
		}
		n++
	}
	if n < 2 {
		return 1
	}
	ed, err := book.Edit(file, false)
	if err != nil {
		return 1
	}
	wb := ed.Workbook()
	if !independent(wb, kind, steps[:n]) {
		ed.Close()
		return n
	}
	a.runEd = &editRun{Editor: ed, left: n, total: n}
	return n
}

func independent(wb *grid.Workbook, kind string, steps []step) bool {
	if wb == nil || wb.Format != "xlsx" || wb.Late {
		return false
	}
	if kind == "style" {
		// A bare cell name can stand for a whole sheet.
		for _, st := range steps {
			if wb.Sheet(st.args[1]) != nil {
				return false
			}
		}
	}
	if kind == "style" || kind == "note" || kind == "validate" {
		return true
	}
	// Recalculation, formulas that follow each move, and table expansion
	// can make intermediate saves observable.
	if len(wb.Names) > 0 {
		return false
	}
	for _, s := range wb.Sheets {
		if len(s.Tables)+len(s.Merges)+len(s.Charts)+len(s.Arrays)+len(s.WhatIf) > 0 || s.FilterMode {
			return false
		}
		hasFormula := false
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			if c.Formula != "" || c.Pending {
				hasFormula = true
			}
		})
		if hasFormula {
			return false
		}
	}
	if kind == "set" || kind == "link" {
		for _, st := range steps {
			ref, _ := grid.ParseRef(st.args[1], nil)
			if wb.Sheet(st.args[1]) != nil || ref.Sheet != "" && wb.Sheet(ref.Sheet) == nil {
				return false
			}
		}
		return true
	}
	cols := kind == "cols"
	sheet, at, _, err := lineSpec(wb, steps[0].args[2], cols)
	if err != nil {
		return false
	}
	s := wb.Sheet(sheet)
	if s == nil {
		return false
	}
	used := s.Used()
	if cols {
		return max(used.C2, at) <= grid.MaxCols-len(steps)
	}
	return max(used.R2, at) <= grid.MaxRows-len(steps)
}
