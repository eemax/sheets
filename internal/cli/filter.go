package cli

import (
	"errors"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

type filterReport struct {
	File string `json:"file"`
	book.FilterResult
	// Counting are formulas that count the hidden rows all the same, Leaving
	// those that leave them out.
	Counting []string `json:"count_hidden,omitempty"`
	Leaving  []string `json:"leave_out_hidden,omitempty"`
	Warnings []string `json:"warnings,omitempty"`
	DryRun   bool     `json:"dry_run,omitempty"`
}

func (a *app) filterCmd() *cobra.Command {
	var clear, off, alone, reapply bool
	cmd := &cobra.Command{
		Use:   "filter <file> [target] ['Column condition'...]",
		Short: "Filter rows, as Excel's filter buttons; report, change or clear a filter",
		Long: `Show only the rows that meet conditions, as choosing in Excel's filter buttons
does: the other rows are hidden, not deleted, and Excel shows what is chosen.
Without conditions, say what is filtered and how many rows show.

  sheets filter book.xlsx Sales 'State = Open' 'Units > 100'
  sheets filter book.xlsx Sales 'Region in North, South'
  sheets filter book.xlsx Sales                       what is filtered now
  sheets filter book.xlsx Sales --clear State         that column lets all through
  sheets filter book.xlsx Sales --clear               every row shows again
  sheets filter book.xlsx Sales --off                 and the buttons go

Conditions, after a column's header or letter:
  = Open    <> Open    > 100    >= 2026-03-01    between 10 and 20
  in North, South      in 2026-03      in March      in Q1      blank    not blank
  contains ab    not contains ab    begins with ab    ends with ab    (= a*b, = a?b)
  top 10    bottom 5    top 10%    above average    below average
Two comparisons on one column join with and, or: 'Units < 10 or > 100'. As in
Excel, = and in go by what a cell shows (10%), > and < by its value, and case
does not count. The rows shown meet the conditions of every column.

A condition is added to those on other columns, and takes the place of one on its
own; --replace has these alone. The target is a sheet, an Excel table, or a
range with its header row; without one, the first sheet.

After values change, the rows shown stay, as in Excel, until --reapply. SUM and
its like count hidden rows too; SUBTOTAL(109,...) leaves them out.`,
		Args: cobra.MinimumNArgs(1),
		RunE: func(cmd *cobra.Command, args []string) error {
			if err := oneOf(cmd, "clear", "off", "reapply", "replace"); err != nil {
				return err
			}
			given := args[min(2, len(args)):]
			if (off || reapply) && len(given) > 0 {
				return fmt.Errorf("--%s takes no conditions", map[bool]string{true: "off", false: "reapply"}[off])
			}
			if alone && len(given) == 0 {
				return errors.New("--replace needs the conditions to have instead; --clear shows every row")
			}
			ref := ""
			if len(args) > 1 {
				ref = args[1]
			}
			change := clear || off || reapply || len(given) > 0
			if !change {
				return a.filtersNow(args[0], ref)
			}
			ed, err := book.Edit(args[0], false)
			if err != nil {
				return err
			}
			defer ed.Close()
			wb := ed.Workbook()
			sheet, o, err := filterTarget(wb, ref)
			if err != nil {
				return err
			}
			s := wb.Sheet(sheet)
			o.Off, o.Reapply, o.Alone, o.All = off, reapply, alone, clear && len(given) == 0
			at := o.Range
			for _, on := range filter.Of(wb, s) {
				if strings.EqualFold(on.Table, o.Table) && (o.Table != "" || at.R1 == 0) {
					at = on.Ref
				}
			}
			if at.R1 == 0 {
				for _, t := range s.Tables {
					if o.Table != "" && strings.EqualFold(t.Name, o.Table) {
						at = t.Range
					}
				}
			}
			if at.R1 > 0 {
				var labels []string
				for c := at.C1; c <= at.C2; c++ {
					l := filter.Label(wb, s, at.R1, c)
					labels = append(labels, l)
				}
				for _, g := range given {
					id, cond, err := filter.Split(g, labels, at.C1)
					if err != nil {
						return err
					}
					if clear {
						if cond != "" {
							return fmt.Errorf("%q: --clear takes the names of columns alone", g)
						}
						o.Clear = append(o.Clear, at.C1+id)
						continue
					}
					o.Set = append(o.Set, book.FilterChoice{Col: at.C1 + id, Cond: cond})
				}
			}
			res, err := ed.Filter(sheet, o)
			if err != nil {
				return err
			}
			if err := ed.Save(a.dryRun); err != nil {
				return err
			}
			a.track(args[0], ed)
			out := filterReport{File: args[0], FilterResult: res, Warnings: ed.Warnings(), DryRun: a.dryRun}
			if res.Hidden > 0 {
				r, _ := grid.ParseRange(res.Range[strings.LastIndex(res.Range, "!")+1:])
				out.Counting, out.Leaving = xlsx.FilterReaders(ed.Workbook(), sheet, r)
			}
			if a.json {
				return a.printJSON(out)
			}
			a.printDryRun()
			if off {
				a.printf("%s: the filter is off, all %s show\n", filterName(res), plural(res.Rows, "row"))
			} else {
				a.printFilter(out)
			}
			a.printWarnings(out.Warnings)
			return nil
		},
	}
	f := cmd.Flags()
	f.BoolVar(&clear, "clear", false, "let every row through again, or those a column named hid")
	f.BoolVar(&off, "off", false, "take the filter away, its buttons too")
	f.BoolVar(&alone, "replace", false, "have these conditions alone, none set before")
	f.BoolVar(&reapply, "reapply", false, "judge the rows again, after values changed")
	return cmd
}

func filterName(r book.FilterResult) string {
	if r.Table != "" {
		return "table " + r.Table + " (" + r.Range + ")"
	}
	return r.Range
}

// printFilter says a filter as it stands: how many rows show, and by what.
func (a *app) printFilter(r filterReport) {
	switch {
	case len(r.Columns) == 0 && r.Hidden == 0:
		a.printf("%s: nothing filtered, all %s show\n", filterName(r.FilterResult), plural(r.Rows, "row"))
	case len(r.Columns) == 0:
		a.printf("%s: nothing filtered; %d of %s hidden by hand\n", filterName(r.FilterResult), r.Hidden, plural(r.Rows, "row"))
	default:
		a.printf("%s: %d of %s shown, %d hidden\n", filterName(r.FilterResult), r.Shown, plural(r.Rows, "row"), r.Hidden)
	}
	for _, c := range r.Columns {
		a.printf("  %s %s\n", c.Header, c.Condition)
	}
	for _, n := range r.Notes {
		a.printf("note: %s\n", n)
	}
	if n := len(r.Counting); n > 0 {
		beside := ""
		if len(r.Leaving) > 0 {
			beside = " (as " + refList(r.Leaving, 3) + " does)"
		}
		a.printf("note: %s %s the hidden rows too: %s; SUBTOTAL(109,...) leaves them out%s\n", plural(n, "formula"), map[bool]string{true: "counts", false: "count"}[n == 1], refList(r.Counting, 5), beside)
	}
}

func refList(refs []string, most int) string {
	if n := len(refs) - most; n > 0 {
		return strings.Join(refs[:most], ", ") + fmt.Sprintf(" and %d more", n)
	}
	return strings.Join(refs, ", ")
}

// filtersNow reports the filters of a sheet, a table or a range.
func (a *app) filtersNow(file, ref string) error {
	wb, err := book.Open(file)
	if err != nil {
		return err
	}
	sheet, table := "", ""
	if t := tableNamed(wb, ref); t != "" {
		table = t
	}
	name, r, err := analyze.Resolve(wb, ref)
	if table != "" {
		for _, s := range wb.Sheets {
			if slices.ContainsFunc(s.Tables, func(t grid.NamedTable) bool { return t.Name == table }) {
				name, r, err = s.Name, nil, nil
			}
		}
	}
	if err != nil {
		return err
	}
	sheet = name
	s := wb.Sheet(sheet)
	var out []filterReport
	for _, on := range filter.Of(wb, s) {
		if table != "" && on.Table != table || r != nil && on.Ref.Intersect(*r).Empty() {
			continue
		}
		rep := filterReport{File: file, FilterResult: xlsx.StateOf(sheet, on, true)}
		if on.Active() {
			if show, hide, ok := on.Stale(); ok && len(show)+len(hide) > 0 {
				rep.Notes = append(rep.Notes, staleNote(show, hide)+": --reapply judges them again")
			}
			if rep.Hidden > 0 {
				rep.Counting, rep.Leaving = xlsx.FilterReaders(wb, sheet, on.Ref)
			}
		}
		out = append(out, rep)
	}
	if a.json {
		if out == nil {
			out = []filterReport{}
		}
		return a.printJSON(out)
	}
	if len(out) == 0 {
		what := cliSheetName(sheet)
		if table != "" {
			what = "table " + table
		}
		a.printf("%s has no filter\n", what)
	}
	for _, r := range out {
		a.printFilter(r)
	}
	return nil
}

func cliSheetName(name string) string { return "sheet " + grid.QuoteSheet(name) }

// staleNote says which rows no longer stand as their filter would have them.
func staleNote(show, hide []int) string {
	var says []string
	list := func(rows []int) string {
		var refs []string
		var runs []grid.Run
		for _, r := range rows {
			runs = grid.AddRun(runs, r, r)
		}
		for _, r := range runs {
			if r.From == r.To {
				refs = append(refs, fmt.Sprint(r.From))
			} else {
				refs = append(refs, fmt.Sprintf("%d:%d", r.From, r.To))
			}
		}
		return map[bool]string{true: "row ", false: "rows "}[len(rows) == 1] + refList(refs, 5)
	}
	if len(hide) > 0 {
		says = append(says, fmt.Sprintf("%s %s but no longer %s the filter", list(hide), map[bool]string{true: "shows", false: "show"}[len(hide) == 1], map[bool]string{true: "meets", false: "meet"}[len(hide) == 1]))
	}
	if len(show) > 0 {
		says = append(says, fmt.Sprintf("%s %s it and %s hidden", list(show), map[bool]string{true: "meets", false: "meet"}[len(show) == 1], map[bool]string{true: "is", false: "are"}[len(show) == 1]))
	}
	s := strings.Join(says, "; ")
	if len(hide) == 0 {
		s = strings.Replace(s, " it and", " the filter and", 1)
	}
	return s
}

// tableNamed is the Excel table a target names, alone or as Name[...].
func tableNamed(wb *grid.Workbook, ref string) string {
	name, _, _ := strings.Cut(strings.TrimSpace(ref), "[")
	if wb.Sheet(ref) != nil {
		return ""
	}
	for _, s := range wb.Sheets {
		for _, t := range s.Tables {
			if strings.EqualFold(t.Name, name) {
				return t.Name
			}
		}
	}
	return ""
}

// filterTarget finds what a filter is to be on: an Excel table, or a range of a
// sheet with its header row (none where the sheet has a filter already).
func filterTarget(wb *grid.Workbook, ref string) (string, book.FilterOptions, error) {
	var o book.FilterOptions
	if o.Table = tableNamed(wb, ref); o.Table != "" {
		for _, s := range wb.Sheets {
			for _, t := range s.Tables {
				if t.Name == o.Table {
					return s.Name, o, nil
				}
			}
		}
	}
	name, r, err := analyze.Resolve(wb, ref)
	if err != nil {
		return "", o, err
	}
	s := wb.Sheet(name)
	if r == nil {
		// A sheet: the filter it has, its one table, or its one block of data.
		if s.Filter.R1 > 0 {
			if len(s.Tables) > 0 {
				return "", o, fmt.Errorf("sheet %s has a filter over %s, and Excel tables with their own (%s): name the range or the table", grid.QuoteSheet(name), s.Filter, tableNames(s))
			}
			return name, o, nil
		}
		var plain []grid.Range
		for _, reg := range analyze.Regions(wb, s) {
			if reg.IsTable() && s.TableAt(reg.Range) == nil {
				plain = append(plain, grid.Range{R1: reg.HeaderRow, C1: reg.Range.C1, R2: reg.Body.R2, C2: reg.Range.C2})
			}
		}
		switch {
		case len(s.Tables) == 1 && len(plain) == 0:
			o.Table = s.Tables[0].Name
			return name, o, nil
		case len(s.Tables) == 0 && len(plain) == 1:
			o.Range = plain[0]
			return name, o, nil
		case len(s.Tables)+len(plain) == 0:
			return "", o, fmt.Errorf("sheet %s holds no table with a header row to filter: give a range with its header row, like %s!A1:F200", grid.QuoteSheet(name), grid.QuoteSheet(name))
		}
		var have []string
		for _, t := range s.Tables {
			have = append(have, t.Name)
		}
		for _, p := range plain {
			have = append(have, grid.FormatRef(name, p))
		}
		return "", o, fmt.Errorf("sheet %s holds several tables: name one of %s", grid.QuoteSheet(name), strings.Join(have, ", "))
	}
	for _, t := range s.Tables {
		if !t.Range.Intersect(*r).Empty() {
			o.Table = t.Name
			return name, o, nil
		}
	}
	used := s.Used()
	if r.R2 == grid.MaxRows {
		r.R1, r.R2 = max(r.R1, used.R1), used.R2
	}
	if r.C2 == grid.MaxCols {
		r.C1, r.C2 = max(r.C1, used.C1), used.C2
	}
	if r.Rows() == 1 { // a cell, or the header row: the block it is in
		if s.Filter.R1 > 0 && !s.Filter.Intersect(*r).Empty() {
			return name, o, nil
		}
		for _, reg := range analyze.Regions(wb, s) {
			if reg.IsTable() && !reg.Range.Intersect(*r).Empty() {
				o.Range = grid.Range{R1: reg.HeaderRow, C1: reg.Range.C1, R2: reg.Body.R2, C2: reg.Range.C2}
				if r.Cols() > 1 {
					o.Range.C1, o.Range.C2 = r.C1, r.C2
				}
				return name, o, nil
			}
		}
	}
	o.Range = *r
	return name, o, nil
}

func tableNames(s *grid.Sheet) string {
	var out []string
	for _, t := range s.Tables {
		out = append(out, t.Name)
	}
	return strings.Join(out, ", ")
}
