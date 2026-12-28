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
	pending bool // an earlier line needs the last one to save
	inserts []xlsx.LineOp
	records xlsx.StyleRun
	charts  chartRun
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

func (r *editRun) Cond(sheet string, at grid.Range, ws []string) (string, error) {
	return r.records.Cond(r.Editor, sheet, at, ws)
}

func (r *editRun) Validate(sheet string, at grid.Range, rule book.ValidationRule) (string, error) {
	return r.records.Validate(r.Editor, sheet, at, rule)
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
	target     string
	values     bool // can change the results of formulas
	insert     string
	count      int // explicit insert count, zero for the size of the range
	merge      bool
	names      bool
	chart      bool
	sets       []setTarget
	rows, cols int // size of an inline write
	height     bool
	fit        bool
}

type setTarget struct{ target, formula string }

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
	case "chart add":
		return batchEdit{target: args[0], chart: true}
	case "rows insert", "cols insert":
		if len(args) != 1 || strings.Contains(args[0], "[") {
			return none
		}
		edit := batchEdit{target: args[0], insert: kind, values: true}
		if cmd.Flags().NFlag() != 0 {
			if cmd.Flags().NFlag() != 1 || !cmd.Flags().Changed("count") {
				return none
			}
			edit.count, _ = cmd.Flags().GetInt("count")
			if edit.count < 1 {
				return none
			}
		}
		return edit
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
		edit.height = look.Height > 0
		edit.fit = look.Width < 0 || look.Width == 0 && look.NumFmt != ""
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
			edit.cols = max(edit.cols, len(row))
			for _, v := range row {
				if v.Kept || v.Formula != "" {
					return none
				}
			}
		}
		edit.values, edit.rows = true, len(rows)
	case "set":
		if len(args)%2 != 0 {
			return none
		}
		raw, _ := cmd.Flags().GetBool("raw")
		edit.values = true
		for i := 0; i < len(args); i += 2 {
			v := input.Parse(args[i+1], raw)
			if v.IsEmpty() || v.Kept || v.Formula != "" && spills(v.Formula) {
				return none
			}
			edit.sets = append(edit.sets, setTarget{args[i], v.Formula})
		}
	case "link":
		edit.values = true
	}
	return edit
}

func (a *app) startRun(file string, all []step, first int, settled bool) int {
	steps := all[first:]
	plan := steps[0].edit
	if plan.target == "" {
		return 1
	}
	// The first insertion can inherit a header's look. Its diagnostic
	// belongs to that line alone.
	if plan.insert != "" && (first == 0 || !plan.compatible(all[first-1].edit)) {
		return 1
	}
	compatible := func(next batchEdit) bool {
		// Before the first save, share bounded sets only with
		// one another: no fit, style, etc. may need a result yet.
		return plan.compatible(next) && (settled || len(plan.sets) == 0 || len(next.sets) != 0)
	}
	if !compatible(steps[1].edit) {
		return 1
	}
	ed, err := book.Edit(file, false)
	if err != nil {
		return 1
	}
	wb := ed.Workbook()
	if wb == nil || wb.Format != "xlsx" || wb.Late {
		ed.Close()
		return 1
	}
	// Moving rows or changing a name can change references anywhere.
	// Ordinary cell writes have only local structural restrictions.
	if plan.insert != "" {
		return a.startInserts(ed, steps)
	}
	if plan.names && !namesTogether(wb) {
		ed.Close()
		n := 1
		for n < len(steps) && plan.compatible(steps[n].edit) {
			n++
		}
		return n
	}
	n := 0
	var cells runCells
	for _, st := range steps {
		next := st.edit
		if !compatible(next) {
			break
		}
		if !plan.chart && !next.accepts(wb, &cells, n > 0 && plan.values) {
			break
		}
		plan.values = plan.values || next.values
		plan.merge = plan.merge || next.merge
		n++
	}
	if n < 2 {
		ed.Close()
		return max(1, n)
	}
	// A value followed by a full-editor operation must start there.
	// An upgrade after typing would render the typed rows on its own.
	if auto, ok := ed.(*xlsx.Auto); ok {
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
	a.runEd = &editRun{Editor: ed, left: n}
	return n
}

// tryRun holds the output until the editor has calculated the formulas.
// Nothing of the attempt reaches the disk or the change report if we need
// to retry the commands separately.
func (a *app) tryRun(b *xlsx.Batch, file string, steps []step) ([]*lineOutput, error) {
	r := a.runEd
	defer func() { r.Editor.Close(); a.runEd = nil }()
	rewind := b.Checkpoint()
	restyled, filled, went := a.session.restyled, len(a.filled), len(a.session.went)
	took := len(a.session.took)
	lines := make([]*lineOutput, 0, len(steps))
	for i, st := range steps {
		if i > 0 {
			if err := b.Line(st.args, needsRows(st.args)); err != nil {
				return nil, err
			}
		}
		line := a.runStep(file, st)
		if b.NeedsRows() {
			return nil, errNeedsRows
		}
		r.pending = r.pending || !line.cmd.unchanged
		r.left--
		if line.err != nil || len(r.Editor.Warnings()) > 0 {
			rewind()
			a.session.restyled = restyled
			a.filled = a.filled[:filled]
			a.session.went = a.session.went[:went]
			a.session.took = a.session.took[:took]
			return nil, nil
		}
		lines = append(lines, line)
	}
	for _, line := range lines {
		if line.cmd.afterSave != nil {
			if err := line.cmd.afterSave(); err != nil {
				return nil, err
			}
		}
	}
	if r.pending {
		a.track(file, r.Editor)
	}
	return lines, nil
}

func (p batchEdit) compatible(next batchEdit) bool {
	return next.target != "" && next.chart == p.chart && next.names == p.names && next.insert == p.insert &&
		!(p.merge && next.values || p.values && next.merge)
}

type runCells struct {
	xlsx.ReportReads
	typed xlsx.Marks
}

// A later command can share the editor while no one needs to see an
// intermediate calculation. A set with several pairs reports them together.
func (edit batchEdit) accepts(wb *grid.Workbook, cells *runCells, changed bool) bool {
	if len(edit.sets) == 0 {
		return edit.acceptsTarget(wb, cells, changed, setTarget{target: edit.target})
	}
	for _, pair := range edit.sets {
		if !edit.acceptsTarget(wb, cells, changed, pair) {
			return false
		}
	}
	return true
}

func (edit batchEdit) acceptsTarget(wb *grid.Workbook, cells *runCells, changed bool, pair setTarget) bool {
	ref, err := grid.ParseRef(pair.target, func(name string) bool { return wb.Sheet(name) != nil })
	if err != nil || ref.Range == nil || ref.Range.OpenRight() || ref.Range.OpenDown() {
		return false
	}
	sh := wb.Sheet(ref.Sheet)
	if ref.Sheet == "" {
		sh = wb.FirstVisible()
	}
	if sh == nil || edit.height && cells.Pending() {
		return false
	}
	at := *ref.Range
	if !edit.values {
		// Automatic column widths measure the displayed result.
		if edit.fit && changed {
			if at.Rows()*at.Cols() > 65536 || cells.Reaches(sh.Name, at) {
				return false
			}
			formula := false
			sh.Each(at, func(_, _ int, c *grid.Cell) { formula = formula || c.Formula != "" || c.Pending })
			if formula {
				return false
			}
		}
		return true
	}
	// A table can expand and fill formulas below it at a save. Arrays
	// can claim or release cells as results are computed.
	if len(sh.Arrays)+len(sh.WhatIf) > 0 || sh.FilterMode {
		return false
	}
	if edit.rows > 0 {
		at.R2, at.C2 = at.R1+edit.rows-1, at.C1+edit.cols-1
	}
	for _, t := range sh.Tables {
		area := t.Range
		area.R2++
		if !area.Intersect(at).Empty() {
			return false
		}
	}
	limit := 65536
	if pair.formula != "" {
		limit = grid.MaxRows // a filled column, even on the tallest sheet
	}
	if at.Rows()*at.Cols() > limit || cells.Reaches(sh.Name, at) {
		return false
	}
	if edit.rows > 0 || len(edit.sets) > 0 {
		// Typing the same number again into a formatted cell can
		// withdraw an earlier warning about how the number displays.
		key := strings.ToLower(sh.Name)
		if prev := cells.typed.On(key); prev != nil && prev.AnyIn(at) {
			return false
		}
		for row := at.R1; row <= at.R2; row++ {
			for col := at.C1; col <= at.C2; col++ {
				cells.typed.Add(key, sh.Name, row, col)
			}
		}
	}
	if pair.formula != "" {
		earlier := cells.Pending()
		if !cells.Watch(wb, sh.Name, at, pair.formula) && earlier {
			return false
		}
	}
	return true
}

func namesTogether(wb *grid.Workbook) bool {
	// Recalculation, formulas that follow each move, and table expansion
	// can make intermediate saves observable.
	if len(wb.Names) > 0 {
		return false
	}
	for _, s := range wb.Sheets {
		if len(s.Tables)+len(s.Merges)+len(s.Charts)+len(s.Arrays)+len(s.WhatIf) > 0 || s.FilterMode {
			return false
		}
		separate := false
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			separate = separate || c.Pending || c.Unprefixed || c.Formula != ""
		})
		if separate {
			return false
		}
	}
	return true
}
