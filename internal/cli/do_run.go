package cli

import (
	"bytes"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

// A run of independent edits can use one editor. Still run each command:
// it owns the argument checks, diagnostics, and output (including JSON).
// Finish before any command that could read the result of an earlier one.
type editRun struct {
	book.Editor
	left    int
	total   int
	records xlsx.StyleRun
	warned  int
}

func (r *editRun) Close() error { return nil } // the batch closes it
func (r *editRun) Save(dry bool) error {
	if r.left == 1 {
		return r.Editor.Save(dry)
	}
	return nil
}

// Reports belong to the command that issued them.
func (r *editRun) Warnings() []string {
	all := r.Editor.Warnings()
	newWarnings := all[min(r.warned, len(all)):]
	r.warned = len(all)
	return newWarnings
}

func (r *editRun) Style(sheet string, at grid.Range, l *book.Look) (book.StyleResult, error) {
	return r.records.Apply(r.Editor, sheet, at, l)
}

func (r *editRun) Cond(sheet string, at grid.Range, ws []string) (string, error) {
	return r.records.Cond(r.Editor, sheet, at, ws)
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

// batchEdit describes what the command needs from the previous line. The
// zero value ends a run, so a new command always sees a settled workbook.
type batchEdit struct {
	target string
	values bool // requires a sheet without dependencies
	insert string
	merge  bool
	names  bool
}

func planEdit(cmd *cobra.Command, args []string, data []byte) batchEdit {
	var none batchEdit
	if len(args) < 1 || isWorkbookPath(args[0]) {
		return none
	}
	for _, flag := range []string{"help", "list", "show", "unrecord", "clear", "source", "dry-run"} {
		if cmd.Flags().Changed(flag) {
			return none
		}
	}
	kind := wordsOf(cmd)
	switch kind {
	case "rows insert", "cols insert":
		if len(args) == 1 && cmd.Flags().NFlag() == 0 && !strings.ContainsAny(args[0], "[:") {
			return batchEdit{target: args[0], insert: kind, values: true}
		}
		return none
	case "style", "note", "cond", "validate", "set", "link", "name", "write":
	default:
		return none
	}
	// A bare sheet, a table reference or an open range needs the extent
	// after earlier edits. Bounded ranges can be resolved before them.
	ref, err := grid.ParseRef(args[0], nil)
	if err != nil || ref.Range == nil || ref.Range.OpenDown() || ref.Range.OpenRight() {
		return none
	}
	edit := batchEdit{target: args[0]}
	switch kind {
	case "style":
		look, err := book.ParseLook(args[1:])
		if err != nil {
			return none
		}
		edit.merge = look.Merge != nil
	case "name":
		if cmd.Flags().NFlag() != 0 || len(args) != 2 {
			return none
		}
		edit.names, edit.values = true, true
	case "write":
		// Only inline blocks are known now. A file or an append needs
		// its own read of the data and of what the batch left.
		if len(data) == 0 || len(data) > 65536 || cmd.Flags().Changed("append") || cmd.Flags().Changed("input") || cmd.Flags().Changed("file") {
			return none
		}
		from, _ := cmd.Flags().GetString("from")
		raw, _ := cmd.Flags().GetBool("raw")
		rows, _, err := input.Table(bytes.NewReader(data), from, raw)
		if err != nil {
			return none
		}
		for _, row := range rows {
			for _, v := range row {
				if v.Formula != "" || v.Kept || v.Fmt != (grid.Format{}) {
					return none
				}
			}
		}
		edit.values = true
	case "set":
		if len(args) != 2 {
			return none
		}
		raw, _ := cmd.Flags().GetBool("raw")
		v := input.Parse(args[1], raw)
		if v.Formula != "" || v.Kept || v.Fmt != (grid.Format{}) {
			return none
		}
		edit.values = true
	case "link":
		edit.values = true
	}
	return edit
}

func (a *app) startRun(file string, all []step, first int) int {
	steps := all[first:]
	plan := steps[0].edit
	if plan.target == "" {
		return 1
	}
	// The first insertion can inherit a header's look. Its diagnostic
	// belongs to that line alone.
	if plan.insert != "" && (first == 0 || all[first-1].edit != plan) {
		return 1
	}
	n := 1
	for n < len(steps) {
		next := steps[n].edit
		if next.target == "" || next.names != plan.names || next.insert != plan.insert || plan.insert != "" && next != plan ||
			plan.merge && next.values || plan.values && next.merge {
			break
		}
		plan.values = plan.values || next.values
		plan.merge = plan.merge || next.merge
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
	if wb == nil || wb.Format != "xlsx" || wb.Late {
		ed.Close()
		return n
	}
	if plan.values && !independent(wb) {
		// Only value edits require recalculation. Keep adjacent formatting
		// edits together even on sheets containing formulas.
		if steps[0].edit.values {
			ed.Close()
			i := 1
			for i < n && steps[i].edit.values {
				i++
			}
			return i
		}
		n = 1
		for n < len(steps) && steps[n].edit.target != "" && !steps[n].edit.values {
			n++
		}
	}
	if plan.insert != "" {
		if !room(wb, plan, n) {
			ed.Close()
			return n
		}
	} else {
		for i, st := range steps[:n] {
			ref, _ := grid.ParseRef(st.edit.target, nil)
			if wb.Sheet(st.edit.target) != nil || ref.Sheet != "" && wb.Sheet(ref.Sheet) == nil {
				n = max(1, i)
				break
			}
		}
	}
	if n < 2 {
		ed.Close()
		return 1
	}
	// A value followed by a full-editor operation must start there.
	// An upgrade after typing would render the typed rows on its own.
	if auto, ok := ed.(*xlsx.Auto); ok && plan.insert == "" {
		for _, st := range steps[:n] {
			if st.args[0] != "set" && st.args[0] != "write" {
				if auto.Fully() != nil {
					ed.Close()
					return 1
				}
				break
			}
		}
	}
	a.runEd = &editRun{Editor: ed, left: n, total: n}
	return n
}

func independent(wb *grid.Workbook) bool {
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
	return true
}

func room(wb *grid.Workbook, plan batchEdit, n int) bool {
	cols := plan.insert == "cols insert"
	sheet, at, _, err := lineSpec(wb, plan.target, cols)
	if err != nil {
		return false
	}
	s := wb.Sheet(sheet)
	if s == nil {
		return false
	}
	used := s.Used()
	if cols {
		return max(used.C2, at) <= grid.MaxCols-n
	}
	return max(used.R2, at) <= grid.MaxRows-n
}
