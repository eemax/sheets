package cli

import (
	"errors"
	"fmt"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

type rangeResult struct {
	File string `json:"file"`
	book.RangeResult
	Warnings []string `json:"warnings,omitempty"`
	DryRun   bool     `json:"dry_run,omitempty"`
}

// An operation known to have done nothing needs no save at all:
// rewriting a file from another producer can itself change its XML,
// and would even calculate volatile formulas.
func (a *app) saveRange(file string, ed book.Editor, empty bool) error {
	if empty {
		a.unchanged = true
		if wb := ed.Workbook(); wb != nil {
			a.wrong(file, wb)
		}
		return nil
	}
	if err := ed.Save(a.dryRun); err != nil {
		return err
	}
	a.track(file, ed)
	return nil
}

// report saves an edit and prints what a range operation did.
func (a *app) report(ed book.Editor, file, done string, res book.RangeResult) error {
	if err := a.saveRange(file, ed, a.unchanged); err != nil {
		return err
	}
	out := rangeResult{File: file, RangeResult: res, Warnings: ed.Warnings(), DryRun: a.dryRun}
	if a.json {
		return a.printJSON(out)
	}
	a.printDryRun()
	a.say(res.Cells == 0, "%s\n", done)
	for _, n := range res.Notes {
		a.printf("note: %s\n", n)
	}
	a.printWarnings(out.Warnings)
	return nil
}

// whole is a range covering a sheet.
var whole = grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols}

func (a *app) clearCmd() *cobra.Command {
	var format, notes, links, all bool
	cmd := &cobra.Command{
		Use:   "clear <file> <target>",
		Short: "Clear cells: contents, or formats, notes and links",
		Long: `Empty cells, as Excel's Clear does. By default the values and formulas go
and formatting stays (the Delete key). --format clears formatting instead
(cell styles, merges, the conditional formats lying within, and recorded
styling over the cells), --notes and --links those, and --all everything.
Data validation stays (sheets validate --clear removes it).

  sheets clear book.xlsx Sales!A2:D100
  sheets clear book.xlsx 'Sales[Notes]'
  sheets clear book.xlsx Sales!F1:H20 --all

` + targetHelp + ` A dynamic array formula is cleared with its result; part of
its result cannot be cleared alone. An Excel table keeps its header row.`,
		Args: cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			ed, sheet, r, err := a.editTarget(args[0], args[1])
			if err != nil {
				return err
			}
			defer ed.Close()
			w := book.ClearWhat{Contents: !format && !notes && !links, Formats: format, Notes: notes, Links: links}
			if all {
				w = book.ClearWhat{Contents: true, Formats: true, Notes: true, Links: true}
			}
			at := whole
			if r != nil {
				at = *r
			}
			res, err := ed.ClearRange(sheet, at, w)
			if err != nil {
				return err
			}
			var what []string
			for _, x := range []struct {
				on   bool
				name string
			}{{w.Contents, "contents"}, {w.Formats, "formats"}, {w.Notes, "notes"}, {w.Links, "links"}} {
				if x.on {
					what = append(what, x.name)
				}
			}
			done := fmt.Sprintf("cleared %s of %s (%s)", strings.Join(what, ", "), res.To, plural(res.Cells, "cell"))
			if res.Cells == 0 {
				// Formats can include merges and rules on empty cells.
				if w.Formats {
					done = fmt.Sprintf("clear %s in %s", strings.Join(what, ", "), res.To)
				} else {
					a.unchanged = true
					done = fmt.Sprintf("nothing to clear in %s (%s)", res.To, strings.Join(what, ", "))
				}
			}
			return a.report(ed, args[0], done, res)
		},
	}
	f := cmd.Flags()
	f.BoolVar(&format, "format", false, "clear formatting, not contents")
	f.BoolVar(&notes, "notes", false, "clear notes")
	f.BoolVar(&links, "links", false, "clear hyperlinks")
	f.BoolVar(&all, "all", false, "clear contents, formatting, notes and links")
	return cmd
}

// destination reads where a copy or move goes: a cell or range, on the
// source's sheet unless it names another.
func destination(ed book.Editor, file, fromSheet string, src grid.Range, ref string) (string, grid.Range, bool, error) {
	wb := ed.Workbook()
	p, err := grid.ParseRef(ref, wb.HasSheet)
	if err != nil {
		return "", grid.Range{}, false, err
	}
	if p.Range == nil {
		return "", grid.Range{}, false, fmt.Errorf("%q: give the cell to go to, like Sheet!B2", ref)
	}
	// Whole rows or columns take whole ones, and at their full size; for a
	// part of them, which of their cells is meant is not said.
	if down, across := p.Range.OpenDown(), p.Range.OpenRight(); down && !src.OpenDown() || across && !src.OpenRight() {
		return "", grid.Range{}, false, fmt.Errorf("%s is whole %s, and %s is not: give the cell to go to (%s), or a range to fill",
			ref, map[bool]string{true: "columns", false: "rows"}[down], src, grid.CellName(p.Range.R1, p.Range.C1))
	}
	sheet := p.Sheet
	if sheet == "" {
		sheet = fromSheet
	}
	name, created, err := writeSheet(ed, file, sheet, p.Range)
	return name, *p.Range, created, err
}

// Only a values paste can replace a formula by its result here.
func copiedInPlace(res book.RangeResult, values bool) bool {
	return !values && res.From != "" && res.From == res.To
}

func (a *app) copyCmd() *cobra.Command {
	var values, format, borders, look, rules bool
	cmd := &cobra.Command{
		Use:   "copy <file> <from> <to>",
		Short: "Copy cells, as Excel's copy and paste",
		Long: `Copy values, formulas (relative references shift), formats, merges,
notes, links and rules. Across files use sheet copy --from or query --with.
--values pastes results and supplies missing number formats. --format includes
conditional formats and validation. --look omits rules and keeps the
target's number format. --rules adds rules but keeps existing validation.

For a live transpose, use sheets set book.xlsx F1 '=TRANSPOSE(A1:D4)'.

  sheets copy book.xlsx Sales!A1:D9 Summary!A1
  sheets copy book.xlsx Sales!E2 Sales!E3:E50     # fill a formula down
  sheets copy book.xlsx Model!B2:B20 Model!H2 --values

<to> is the top-left cell, or a range the copy fills evenly (as Excel
tiles a paste); without a sheet it is on <from>'s sheet.
` + newSheetHelp + "\n" + strings.Replace(targetHelp, "The target is", "<from> is", 1),
		Args: cobra.ExactArgs(3),
		RunE: func(cmd *cobra.Command, args []string) error {
			if err := oneOf(cmd, "values", "format", "borders", "look"); err != nil {
				return err
			}
			if err := oneOf(cmd, "values", "format", "rules"); err != nil {
				return err
			}
			ed, from, src, err := a.editTarget(args[0], args[1])
			if err != nil {
				return err
			}
			defer ed.Close()
			r := whole
			if src != nil {
				r = *src
			}
			to, at, created, err := destination(ed, args[0], from, r, args[2])
			if err != nil {
				return err
			}
			res, err := ed.CopyRange(from, r, to, at, book.CopyOptions{Values: values, Formats: format, Borders: borders, Look: look, Rules: rules})
			if err != nil {
				return err
			}
			a.unchanged = !created && copiedInPlace(res, values)
			what := ""
			switch {
			case values:
				what = " (values)"
			case format:
				what = " (formats)"
			case look && rules:
				what = " (look and rules)"
			case borders && rules:
				what = " (borders and rules)"
			case borders:
				what = " (borders)"
			case look:
				what = " (look)"
			case rules:
				what = " (rules)"
			}
			done := fmt.Sprintf("copied %s to %s%s", res.From, res.To, what)
			if created {
				done += " (new sheet)"
			}
			return a.report(ed, args[0], done, res)
		},
	}
	cmd.SetFlagErrorFunc(func(_ *cobra.Command, err error) error {
		if err.Error() == "unknown flag: --transpose" {
			return fmt.Errorf("%w. For a live transpose, use sheets set book.xlsx F1 '=TRANSPOSE(A1:D4)'", err)
		}
		return err
	})
	cmd.Flags().BoolVar(&values, "values", false, "paste values only: formulas give their results")
	cmd.Flags().BoolVar(&format, "format", false, "paste formats only")
	cmd.Flags().BoolVar(&borders, "borders", false, "paste borders only")
	cmd.Flags().BoolVar(&look, "look", false, "paste the look only, no rules")
	cmd.Flags().BoolVar(&rules, "rules", false, "add the conditional formats and validation only")
	return cmd
}

func (a *app) moveCmd() *cobra.Command {
	cmd := &cobra.Command{
		Use:   "move <file> <from> <to>",
		Short: "Move cells, as Excel's cut and paste; references follow",
		Long: `Move cells, as Excel's cut and paste. Everything goes with them: values,
formulas (which keep reading the cells they read), formats, merged cells,
notes, links, data validation, recorded styling, and conditional formats
lying within them. Formulas, names and charts anywhere that refer to the
moved cells follow them; references to the cells pasted over become
#REF!, as in Excel, and sheets lists them.

  sheets move book.xlsx Sales!H1:J20 Sales!A30
  sheets move book.xlsx Sales!A1:D9 Archive!A1

<to> is the top-left cell; without a sheet it is on <from>'s sheet.
` + newSheetHelp + `
To move whole rows or columns between others, use sheets rows/cols insert
and delete; to reorder rows, sheets sort.`,
		Args: cobra.ExactArgs(3),
		RunE: func(cmd *cobra.Command, args []string) error {
			ed, from, src, err := a.editTarget(args[0], args[1])
			if err != nil {
				return err
			}
			defer ed.Close()
			r := whole
			if src != nil {
				r = *src
			}
			to, at, created, err := destination(ed, args[0], from, r, args[2])
			if err != nil {
				return err
			}
			if down, across := at.OpenDown(), at.OpenRight(); down || across {
				if down && at.Cols() != r.Cols() || across && at.Rows() != r.Rows() {
					return fmt.Errorf("%s is not as many %s as %s: give the first cell to move to (%s)", args[2], map[bool]string{true: "columns", false: "rows"}[down], args[1], grid.CellName(at.R1, at.C1))
				}
				at.R2, at.C2 = at.R1, at.C1
			}
			res, err := ed.MoveRange(from, r, to, at)
			if err != nil {
				return err
			}
			a.movedCells(args[0], from, r, to, at.R1-r.R1, at.C1-r.C1)
			done := fmt.Sprintf("moved %s to %s", res.From, res.To)
			if created {
				done += " (new sheet)"
			}
			return a.report(ed, args[0], done, res)
		},
	}
	return cmd
}

type sortResult struct {
	File string   `json:"file"`
	By   []string `json:"by"`
	book.SortResult
	Header   string   `json:"header,omitempty"`
	Language string   `json:"language,omitempty"`
	Warnings []string `json:"warnings,omitempty"`
	DryRun   bool     `json:"dry_run,omitempty"`
}

func (a *app) sortCmd() *cobra.Command {
	var language string
	cmd := &cobra.Command{
		Use:   "sort <file> <target> <column>[:desc]...",
		Short: "Sort the rows of a table or range by columns",
		Long: `Sort rows, as Excel does: by each column in turn, ascending unless :desc
follows its name. Numbers and dates come first, then text (ignoring case),
then FALSE and TRUE, then errors; blank cells always go last. Rows that
tie keep their order.

  sheets sort book.xlsx Sales Revenue:desc
  sheets sort book.xlsx Sales Region Revenue:desc
  sheets sort book.xlsx Sales!A5:F40 C
  sheets sort book.xlsx Kunder Namn --language sv

The target is a sheet holding one table or an Excel table (its data rows
are sorted; the header and total rows stay), or a range: its first row
stays when it is a table's header row. Columns are header names or
letters.

--language has text go by an alphabet: in sv (Swedish) Å, Ä, Ö come after Z,
in da and nb (Danish, Norwegian) Æ, Ø, Å, with aa as Å. In all three W
follows V, Ü goes with Y and É with E. That is macOS's order; Excel's own
was not compared (on Windows it may mix W with V in Swedish, and keep aa an
A in Norwegian). en is the order
without it, where accents don't count but to break a tie.

Whole rows of the target move, with their formats, notes and links.
Formulas move as in Excel, their relative references shifting with the
row; a sort that would change what a formula means (it reads another
row by position, or a column outside the target in its row) is refused
with the reason. Formulas elsewhere reading single cells of the sorted
rows are listed, since they now read whatever row is there.`,
		Args: func(cmd *cobra.Command, args []string) error {
			if len(args) < 3 {
				return errors.New("expected <file> <target> <column>..., like: sheets sort book.xlsx Sales Revenue:desc")
			}
			return nil
		},
		RunE: func(cmd *cobra.Command, args []string) error {
			ed, err := book.Edit(args[0], false)
			if err != nil {
				return err
			}
			defer ed.Close()
			wb := ed.Workbook()
			sheet, r, header, err := sortTarget(wb, args[1])
			if err != nil {
				return err
			}
			a.leftOut(wb, sheet, args[1], &r)

			s := wb.Sheet(sheet)
			keys, err := sortKeys(wb, s, r, header, language, args[2:])
			if err != nil {
				return err
			}
			var by []string
			for _, k := range keys {
				a.tookColumn(sheet, r.R1, k.Col, k.word, k.word[k.name:], k.byName)
				by = append(by, k.label+map[bool]string{true: " descending", false: ""}[k.Desc])
			}
			res, err := ed.SortRange(sheet, r, plainKeys(keys))
			if err != nil {
				return err
			}
			if err := a.saveRange(args[0], ed, res.Moved == 0); err != nil {
				return err
			}
			if res.Moved > 0 && a.session != nil && !a.session.sorted {
				a.session.sorted = holdsFormula(ed.Workbook(), res.Range)
			}

			out := sortResult{File: args[0], By: by, Language: keys[0].Language, SortResult: res, Warnings: ed.Warnings(), DryRun: a.dryRun}
			if header > 0 {
				out.Header = fmt.Sprint(header)
			}
			if a.json {
				return a.printJSON(out)
			}
			a.printDryRun()
			moved := "already in order"
			if res.Moved > 0 {
				moved = plural(res.Moved, "row") + " moved"
			}
			a.say(res.Moved == 0, "sorted %s by %s (%s; %s)\n", res.Range, strings.Join(by, ", "), plural(res.Rows, "row"), moved)
			for _, n := range res.Notes {
				a.printf("note: %s\n", n)
			}
			a.printWarnings(out.Warnings)
			return nil
		},
	}
	cmd.Flags().StringVar(&language, "language", "", "sort text by the alphabet of sv, da, nb or en")
	return cmd
}

// sortKey is a key as a word gave it: Price:desc.
type sortKey struct {
	book.SortKey
	word, label string
	name        int  // how much of the word is the column's name
	byName      bool // by its header, not by its letter
}

func plainKeys(keys []sortKey) []book.SortKey {
	out := make([]book.SortKey, len(keys))
	for i, k := range keys {
		out[i] = k.SortKey
	}
	return out
}

// sortKeys reads the columns to sort the rows of r by, header being their header row,
// and lang the language their texts go by.
func sortKeys(wb *grid.Workbook, s *grid.Sheet, r grid.Range, header int, lang string, words []string) ([]sortKey, error) {
	lang, err := xlsx.SortLanguage(lang)
	if err != nil {
		return nil, err
	}
	var keys []sortKey
	for _, k := range words {
		// The direction follows the last colon; a header may hold
		// colons of its own (Ratio: A/B).
		name, desc := k, false
		if i := strings.LastIndex(k, ":"); i >= 0 {
			switch strings.ToLower(k[i+1:]) {
			case "asc", "ascending":
				name = k[:i]
			case "desc", "descending":
				name, desc = k[:i], true
			}
		}
		col, label, byName, err := sortColumn(wb, s, r, header, name)
		if err != nil && name != k {
			// A header such as "x:desc" itself.
			if c, l, is, err2 := sortColumn(wb, s, r, header, k); err2 == nil {
				col, label, byName, err, desc, name = c, l, is, nil, false, k
			}
		}
		if err != nil && name == k && strings.Contains(k, ":") {
			return nil, fmt.Errorf("%v; a direction goes after a colon: asc or desc", err)
		}
		if err != nil {
			return nil, err
		}
		if slices.ContainsFunc(keys, func(k sortKey) bool { return k.Col == col && k.Desc != desc }) {
			return nil, fmt.Errorf("%q: column %s is given already, the other way round, and would sort by that alone; give each column once", k, grid.ColName(col))
		}
		keys = append(keys, sortKey{book.SortKey{Col: col, Desc: desc, Language: lang}, k, label, len(name), byName})
	}
	return keys, nil
}

// sortTarget resolves what to sort: the data rows of a table (header and
// total rows stay), or a range, less its first row when that is a table's
// header row and its last when that is the total row. header is the
// header row, 0 when there is none.
func sortTarget(wb *grid.Workbook, ref string) (sheet string, r grid.Range, header int, err error) {
	name, rg, err := analyze.Resolve(wb, ref)
	if err != nil || rg == nil {
		// A sheet or an Excel table named alone: its data rows.
		n2, r2, err2 := analyze.Resolve(wb, ref+"[#Data]")
		if err2 != nil {
			if err != nil {
				return "", grid.Range{}, 0, err
			}
			return "", grid.Range{}, 0, err2
		}
		name, rg = n2, r2
		h, _ := headerAbove(wb, name, *rg)
		return name, *rg, h, nil
	}
	r = *rg
	s := wb.Sheet(name)
	if r.OpenDown() || r.OpenRight() {
		used := s.Used()
		if r.OpenDown() {
			r.R1, r.R2 = max(r.R1, used.R1), used.R2
		}
		if r.OpenRight() {
			r.C1, r.C2 = max(r.C1, used.C1), used.C2
		}
	}
	for _, t := range s.Tables {
		if t.Range.R1 == r.R1 && t.Range.C1 <= r.C1 && r.C2 <= t.Range.C2 {
			header = r.R1
			r.R1++
		}
		if t.Totals > 0 && r.R2 == t.Range.R2 && t.Range.C1 <= r.C1 && r.C2 <= t.Range.C2 {
			r.R2--
		}
	}
	if header == 0 {
		for _, reg := range analyze.Regions(wb, s) {
			if !reg.IsTable() || reg.Range.Intersect(r).Empty() {
				continue
			}
			if reg.HeaderRow == r.R1 {
				header = r.R1
				r.R1++
			}
			if reg.TotalRow > 0 && reg.TotalRow == r.R2 {
				r.R2--
			}
		}
	}
	if header == 0 {
		// Data rows given without their header: name columns by it.
		if h, ok := headerAbove(wb, name, r); ok {
			header = h
		}
	}
	if r.Empty() {
		return "", grid.Range{}, 0, fmt.Errorf("%q holds no rows to sort", ref)
	}
	return name, r, header, nil
}

// headerAbove finds the header row of the table whose data rows are r.
func headerAbove(wb *grid.Workbook, sheet string, r grid.Range) (int, bool) {
	s := wb.Sheet(sheet)
	for _, t := range s.Tables {
		if t.Range.R1+1 == r.R1 && t.Range.C1 <= r.C1 && r.C2 <= t.Range.C2 {
			return t.Range.R1, true
		}
	}
	for _, reg := range analyze.Regions(wb, s) {
		if reg.IsTable() && reg.Body.R1 == r.R1 && !reg.Range.Intersect(r).Empty() {
			return reg.HeaderRow, true
		}
	}
	return 0, false
}

// sortColumn finds a column to sort by: a header name, or a letter.
func sortColumn(wb *grid.Workbook, s *grid.Sheet, r grid.Range, header int, name string) (col int, label string, byName bool, err error) {
	var labels []string
	if header > 0 {
		for c := r.C1; c <= r.C2; c++ {
			l := analyze.Label(wb, s, header, c)
			labels = append(labels, l)
			if strings.EqualFold(strings.TrimSpace(l), strings.TrimSpace(name)) {
				return c, l, true, nil
			}
		}
	}
	if c, ok := grid.ColIndex(strings.ToUpper(strings.TrimSpace(name))); ok {
		if c < r.C1 || c > r.C2 {
			return 0, "", false, fmt.Errorf("column %s is outside %s", strings.ToUpper(name), r)
		}
		label = grid.ColName(c)
		if header > 0 {
			if l := analyze.Label(wb, s, header, c); l != "" {
				label = l
			}
		}
		return c, label, false, nil
	}
	if len(labels) > 0 {
		return 0, "", false, fmt.Errorf("no column %q; the columns are %s (or give letters %s to %s)", name, strings.Join(labels, ", "), grid.ColName(r.C1), grid.ColName(r.C2))
	}
	return 0, "", false, fmt.Errorf("no column %q: %s has no header row, so give letters %s to %s", name, r, grid.ColName(r.C1), grid.ColName(r.C2))
}

type replaceResult struct {
	Unknown  int                `json:"unknown,omitempty"`
	Skipped  []string           `json:"skipped,omitempty"`
	File     string             `json:"file"`
	Changed  []book.Replacement `json:"changed"`
	Total    int                `json:"total"`
	Warnings []string           `json:"warnings,omitempty"`
	DryRun   bool               `json:"dry_run,omitempty"`
}

func (a *app) replaceCmd() *cobra.Command {
	var useRegex, exact, caseSens, fx bool
	var limit int
	cmd := &cobra.Command{
		Use:   "replace <file> <find> <with> [target]",
		Short: "Find and replace text in cell values (or formulas)",
		Long: `Replace across sheets (skips pivots) or in one target. Match displayed values
(ISO dates, 12%) ignoring case unless --case. Use --exact for whole values
or --regex for Go patterns with $1, $2 in the replacement.

Changes are read as typed input. "1,200" becomes a number, empty clears
the cell. Formula results are skipped and unknowns reported. --formulas
also replaces in formula text (=SUM(B2:B9)).

  sheets replace book.xlsx 'N/A' '' Sales --exact
  sheets replace book.xlsx 'Acme Inc.' 'Acme Corp'
  sheets replace book.xlsx '^(\w+), (\w+)$' '$2 $1' 'Staff[Name]' --regex
  sheets replace book.xlsx 'Sheet1!' 'Data!' --formulas`,
		Args: cobra.RangeArgs(3, 4),
		RunE: func(cmd *cobra.Command, args []string) error {
			if err := atLeast(cmd, 0, "limit"); err != nil {
				return err
			}
			fn, err := replacer(args[1], args[2], useRegex, exact, caseSens)
			if err != nil {
				return err
			}
			var (
				ed    book.Editor
				sheet string
				r     *grid.Range
			)
			if len(args) == 4 {
				ed, sheet, r, err = a.editTarget(args[0], args[3])
			} else {
				ed, err = book.Edit(args[0], false)
			}
			if err != nil {
				return err
			}
			defer ed.Close()
			changed, skipped, err := ed.Replace(sheet, r, fn, fx)
			if err != nil {
				return err
			}
			if err := a.saveRange(args[0], ed, len(changed) == 0); err != nil {
				return err
			}
			out := replaceResult{File: args[0], Changed: changed, Unknown: len(skipped), Skipped: skipped[:min(5, len(skipped))], Total: len(changed), Warnings: ed.Warnings(), DryRun: a.dryRun}
			if limit > 0 && len(out.Changed) > limit {
				out.Changed = out.Changed[:limit]
			}
			if out.Changed == nil {
				out.Changed = []book.Replacement{}
			}
			if a.json {
				return a.printJSON(out)
			}
			a.printDryRun()
			if out.Total == 0 {
				a.printf("no cells matched\n")
				a.printWarnings(out.Warnings)
				return nil
			}
			a.say(false, "replaced in %s:\n", plural(out.Total, "cell"))
			for _, c := range out.Changed {
				a.say(false, "%s\t%s → %s\n", c.Ref, grid.Escape(grid.Truncate(c.Old, 60)), grid.Escape(grid.Truncate(c.New, 60)))
			}
			if out.Total > len(out.Changed) {
				a.say(false, "… and %d more\n", out.Total-len(out.Changed))
			}
			a.printWarnings(out.Warnings)
			return nil
		},
	}
	f := cmd.Flags()
	f.BoolVar(&useRegex, "regex", false, "<find> is a regular expression")
	f.BoolVar(&exact, "exact", false, "match whole values only")
	f.BoolVar(&caseSens, "case", false, "match case")
	f.BoolVar(&fx, "formulas", false, "replace in formula text instead of values")
	f.IntVarP(&limit, "limit", "n", 20, "most changes to list")
	return cmd
}

// numberedGroups writes $1 as ${1}, leaving $$ (a dollar sign) and ${name}
// alone.
func numberedGroups(s string) string {
	var b strings.Builder
	for i := 0; i < len(s); i++ {
		if s[i] != '$' || i+1 >= len(s) {
			b.WriteByte(s[i])
			continue
		}
		if s[i+1] == '$' {
			b.WriteString("$$")
			i++
			continue
		}
		j := i + 1
		for j < len(s) && s[j] >= '0' && s[j] <= '9' {
			j++
		}
		if j == i+1 {
			b.WriteByte('$')
			continue
		}
		b.WriteString("${" + s[i+1:j] + "}")
		i = j - 1
	}
	return b.String()
}

// unknownGroup finds a group a replacement names and the expression lacks,
// which Go replaces with nothing. The replacement names groups as ${1};
// a bare $name is Go's too.
func unknownGroup(re *regexp.Regexp, with string) string {
	for _, m := range groupRef.FindAllStringSubmatch(with, -1) {
		name := m[1] + m[2]
		if name == "" { // $$
			continue
		}
		if n, err := strconv.Atoi(name); err == nil && n <= re.NumSubexp() || err != nil && re.SubexpIndex(name) >= 0 {
			continue
		}
		return name
	}
	return ""
}

var groupRef = regexp.MustCompile(`\$(?:\$|\{(\w+)\}|(\w+))`)

// replacer builds the function replace runs over each value.
func replacer(find, with string, useRegex, exact, caseSens bool) (func(string) (string, bool), error) {
	if find == "" {
		return nil, errors.New("<find> is empty")
	}
	pattern := find
	if !useRegex {
		pattern = regexp.QuoteMeta(find)
		with = strings.ReplaceAll(with, "$", "$$")
	} else {
		// Checked as given, so an error shows the pattern as written.
		re, err := regexp.Compile(find)
		if err != nil {
			return nil, fmt.Errorf("--regex %q: %v", find, err)
		}
		// $1 is group 1 whatever follows, as in most tools; Go alone would
		// read $1TH as a group named 1TH.
		with = numberedGroups(with)
		if g := unknownGroup(re, with); g != "" {
			return nil, fmt.Errorf("<with> uses $%s, and --regex %q has no such group (%s): put parentheses around the part meant, or write $$ for a dollar sign", g, find, plural(re.NumSubexp(), "group"))
		}
	}
	if exact {
		pattern = "^(?:" + pattern + ")$"
	}
	if !caseSens {
		pattern = "(?i)" + pattern
	}
	re, err := regexp.Compile(pattern)
	if err != nil {
		return nil, fmt.Errorf("--regex %q: %v", find, err)
	}
	return func(s string) (string, bool) {
		if !re.MatchString(s) {
			return s, false
		}
		return re.ReplaceAllString(s, with), true
	}, nil
}

// holdsFormula tells whether a range, Sheet!A1:B2, holds a formula.
func holdsFormula(wb *grid.Workbook, ref string) bool {
	r, err := grid.ParseRef(ref, func(n string) bool { return wb.Sheet(n) != nil })
	if err != nil || r.Range == nil {
		return false
	}
	sh := wb.Sheet(r.Sheet)
	if sh == nil {
		return false
	}
	for col := r.Range.C1; col <= r.Range.C2; col++ {
		for row := r.Range.R1; row <= r.Range.R2; row++ {
			if c := sh.At(row, col); c != nil && c.Formula != "" {
				return true
			}
		}
	}
	return false
}
