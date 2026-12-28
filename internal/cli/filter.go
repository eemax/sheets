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
  sheets filter book.xlsx 'State = Open'              without a target, the first sheet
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
does not count. A value may stand in quotes: = "blank" is that text, blank the
empty cells. The rows shown meet the conditions of every column.

A condition is added to those on other columns, and takes the place of one on its
own; --replace has these alone. The target is a sheet, an Excel table, or a
range with its header row; without one, the first sheet. Of two columns with one
header, say which by its letter: 'Amount (C) > 5'.

After values change, the rows shown stay, as in Excel, until --reapply. SUM and
its like count hidden rows too; SUBTOTAL(109,...) leaves them out.`,
		Args: cobra.MinimumNArgs(1),
		RunE: func(cmd *cobra.Command, args []string) error {
			if err := oneOf(cmd, "clear", "off", "reapply", "replace"); err != nil {
				return err
			}
			args, err := a.firstSheet(args, clear)
			if err != nil {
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
			if at := filterOver(wb, s, o); at.R1 > 0 {
				if !off {
					a.leftOut(wb, sheet, ref, &at)
				}
				for _, g := range given {
					col, cond, err := filterWords(wb, s, at, g)
					if err != nil {
						return err
					}
					a.tookFiltered(wb, sheet, at.R1, col, g)
					if clear {
						if cond != "" {
							return fmt.Errorf("%q: --clear takes the names of columns alone", g)
						}
						o.Clear = append(o.Clear, col)
						continue
					}
					o.Set = append(o.Set, book.FilterChoice{Col: col, Cond: cond})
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
				show := "all " + plural(res.Rows, "row") + " show"
				if res.Hidden > 0 {
					show = fmt.Sprintf("%d of %s hidden %s", res.Hidden, plural(res.Rows, "row"), res.HiddenBy)
				}
				a.say(res.Hidden > 0, "%s: the filter is off, %s\n", filterName(res), show)
			} else {
				a.printFilter(out, false)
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

// filterOver is the range of the filter o is about, as it stands or is to be put on;
// none where there is nothing to filter.
func filterOver(wb *grid.Workbook, s *grid.Sheet, o book.FilterOptions) grid.Range {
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
	return at
}

// filterWords parts "Units > 100" into the column of a filter over at that it names,
// and the condition.
func filterWords(wb *grid.Workbook, s *grid.Sheet, at grid.Range, words string) (col int, cond string, err error) {
	labels := make([]string, at.Cols())
	for i := range labels {
		labels[i] = filter.Label(wb, s, at.R1, at.C1+i)
	}
	id, cond, err := filter.Split(words, labels, at.C1)
	if err != nil && s.Filter == at {
		wide := labels
		for col := at.C2 + 1; col <= s.RowLen(at.R1) && !s.At(at.R1, col).IsEmpty(); col++ {
			wide = append(wide, filter.Label(wb, s, at.R1, col))
		}
		if _, _, found := filter.Split(words, wide, at.C1); found == nil && len(wide) > len(labels) {
			at.C2 = at.C1 + len(wide) - 1
			err = fmt.Errorf("%w. The filter is over %s and does not take in the columns beside it: take it off (sheets filter FILE %s --off), then filter %s", err, s.Filter, shellQuote(grid.QuoteSheet(s.Name)), cliRef(s.Name, at))
		}
	}
	return at.C1 + id, cond, err
}

// startsCondition is what follows a column's name in a condition.
var startsCondition = regexp.MustCompile(`(?i)[=<>]|\s(in|between|contains|begins\s+with|ends\s+with|top|bottom|above\s+average|below\s+average|not|blank)\b`)

// firstSheet puts the first sheet in where the target is left out and a condition
// follows the file, or with clear the name of a filtered column.
func (a *app) firstSheet(args []string, clear bool) ([]string, error) {
	if len(args) < 2 || !clear && !startsCondition.MatchString(args[1]) {
		return args, nil
	}
	wb, err := a.open(args[0])
	if err != nil {
		return nil, err
	}
	if tableNamed(wb, args[1]) != "" {
		return args, nil
	}
	if _, _, err := analyze.Resolve(wb, args[1]); err == nil {
		return args, nil
	}
	s := wb.FirstVisible()
	if s == nil {
		return args, nil
	}
	if clear {
		// The sheet's filter or a table's. A header two columns share is one too:
		// what follows says which there are.
		if !slices.ContainsFunc(filter.Of(wb, s), func(on filter.On) bool {
			labels := make([]string, on.Ref.Cols())
			for i := range labels {
				labels[i] = filter.Label(wb, s, on.Ref.R1, on.Ref.C1+i)
			}
			_, _, err := filter.Split(args[1], labels, on.Ref.C1)
			return err == nil || slices.ContainsFunc(labels, func(l string) bool { return strings.EqualFold(l, args[1]) })
		}) {
			return args, nil
		}
	}
	return append([]string{args[0], grid.QuoteSheet(s.Name)}, args[1:]...), nil
}

func filterName(r book.FilterResult) string {
	if r.Table != "" {
		return "table " + r.Table + " (" + r.Range + ")"
	}
	return r.Range
}

// printFilter says a filter as it stands: how many rows show, and by what. asked is that
// nothing else was: the answer is no routine then.
func (a *app) printFilter(r filterReport, asked bool) {
	switch {
	case len(r.Columns) == 0 && r.Hidden == 0:
		a.say(asked, "%s: nothing filtered, all %s show\n", filterName(r.FilterResult), plural(r.Rows, "row"))
	case len(r.Columns) == 0:
		a.printf("%s: nothing filtered; %d of %s hidden %s\n", filterName(r.FilterResult), r.Hidden, plural(r.Rows, "row"), r.HiddenBy)
	default:
		a.say(asked || r.Shown == 0, "%s: %d of %s shown, %d hidden\n", filterName(r.FilterResult), r.Shown, plural(r.Rows, "row"), r.Hidden)
	}
	for _, c := range r.Columns {
		a.say(asked || r.Shown == 0, "  %s %s\n", c.Header, c.Condition)
	}
	for _, n := range r.Notes {
		a.printf("note: %s\n", n)
	}
	if n := len(r.Counting); n > 0 {
		beside := ""
		if len(r.Leaving) > 0 {
			beside = " (as " + refList(r.Leaving, 3) + map[bool]string{true: " does)", false: " do)"}[len(r.Leaving) == 1]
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
	wb, err := a.open(file)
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
				rep.Notes = append(rep.Notes, filter.StaleWords(show, hide)+": --reapply judges them again")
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
		a.printFilter(r, true)
	}
	return nil
}

// filterInfo is a filter in use, as what reads a sheet tells it.
type filterInfo struct {
	Range string `json:"range"`
	Table string `json:"excel_table,omitempty"`
	Where string `json:"where"`
	Rows  int    `json:"rows"`
	Shown int    `json:"shown"`
	// Beside tells that it is over other columns, and hides rows here as well: a
	// hidden row is hidden across the sheet.
	Beside bool `json:"beside,omitempty"`
	says   string
	hidden []string // the rows it hides here
}

// filtersOver lists the filters in use over a range, and those beside it that hide
// some of its rows; byHand are the rows hidden there by none of them.
func filtersOver(wb *grid.Workbook, s *grid.Sheet, r grid.Range) (out []filterInfo, byHand []string) {
	if len(s.HiddenRows) == 0 && !s.Filtered() {
		return nil, nil
	}
	h := filter.HidingOf(wb, s).Within(r.R1, r.R2)
	for _, on := range h.By {
		beside := on.Ref.Intersect(r).Empty()
		if beside && len(on.Hidden) == 0 {
			continue
		}
		rows, shown := on.Counts()
		f := filterInfo{Range: on.Ref.String(), Table: on.Table, Where: on.Words(), Rows: rows, Shown: shown, Beside: beside, says: "filtered: " + on.Says(), hidden: runNames(on.Hidden, strconv.Itoa)}
		if beside {
			f.says = "the filter on " + on.Name() + " (" + on.Words() + ")"
		}
		out = append(out, f)
	}
	return out, runNames(h.ByHand, strconv.Itoa)
}

// filterSaid says filters in words; with here, which rows of the range each hides.
func filterSaid(fs []filterInfo, here bool) []string {
	var out []string
	for _, f := range fs {
		s := f.says
		switch {
		case f.Beside:
			s += " hides here: " + listRuns(f.hidden)
		case here && len(f.hidden) > 0:
			s += "; hidden here: " + listRuns(f.hidden)
		}
		if len(fs) > 1 && !f.Beside {
			s = f.Range + " " + s
		}
		out = append(out, s)
	}
	return out
}

func cliSheetName(name string) string { return "sheet " + grid.QuoteSheet(name) }

// tableNamed is the Excel table a target names, alone or as Name[...].
func tableNamed(wb *grid.Workbook, ref string) string {
	name, _, _ := strings.Cut(ref, "[")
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
