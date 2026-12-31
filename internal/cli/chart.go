package cli

import (
	"cmp"
	"errors"
	"fmt"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/query"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

type chartResult struct {
	File     string        `json:"file"`
	Sheet    string        `json:"sheet"`
	Anchor   string        `json:"anchor"`
	Type     string        `json:"type"`
	Title    string        `json:"title"`
	Subtitle string        `json:"subtitle,omitempty"`
	X        string        `json:"x"`
	Y        []string      `json:"y"`
	Points   int           `json:"points"`
	Drawn    []string      `json:"drawn,omitempty"` // what the chart says, and how
	DryRun   bool          `json:"dry_run,omitempty"`
	Warnings []string      `json:"warnings,omitempty"`
	Charts   []sheetCharts `json:"charts,omitempty"`
}

type sheetCharts struct {
	Sheet  string       `json:"sheet"`
	Charts []grid.Chart `json:"charts"`
}

func (a *app) chartCmd() *cobra.Command {
	cmd := &cobra.Command{
		Use:   "chart add|set|list|delete <file> ...",
		Short: "Add, change, list or delete charts",
		Long: `Add charts in the house style, give a chart that is there other data, series
or a title, list the charts in a workbook, or delete one.

  sheets chart add book.xlsx Sales                         # first label column by the number columns
  sheets chart add book.xlsx Sales --x Region --y Revenue --type bar
  sheets chart add book.xlsx Sales --x Date --y Units --type line --at Summary!B2
  sheets chart set book.xlsx Sales!H2 --through 14        # its data now runs to row 14
  sheets chart list book.xlsx
  sheets chart delete book.xlsx Sales!H2

The source is a table: a sheet name, an Excel table name, Sheet_2 for a
second table on a sheet (as in sheets query), or a range whose first row
is the header. --x names the category column (default: the first column of
labels or dates), --y the value columns (default: every number column).
Total rows are left out.

Say what the chart is about, and leave the rest to it: --title is the point
it makes, --focus the column or category that stands out (or name it in the
title), --against the plan the values are held against. The type defaults to
a line for dates, a bar chart for many or long labels, and columns
otherwise; a sum of money and a percentage each get a band of their own.
The unit comes from the cells' format.

Charts that would mislead are refused, with the way out: more than 8 series,
pies over 6 slices, value columns in different units on one axis.`,
	}
	var (
		ask chartAsk
	)
	add := &cobra.Command{
		Use:   "add <file> <table>",
		Short: "Add a chart of a table",
		Args:  cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			if err := xlsxOnly(args[0], "it cannot hold charts; convert it first: sheets convert "+args[0]+" book.xlsx"); err != nil {
				return err
			}
			ed, err := a.lineEditor(args[0], false)
			if err != nil {
				return err
			}
			defer ed.Close()
			if cmd.Flags().Changed("title") && strings.TrimSpace(ask.title) == "" {
				return errors.New("--title is empty: every chart has a title; leave the flag out for the columns' names")
			}
			ask.source = args[1]
			spec, res, err := a.chartSpec(ed.Workbook(), ask, ed.Spans)
			if err != nil {
				return err
			}
			var covers []string
			if sh := ed.Workbook().Sheet(spec.Sheet); sh != nil && ask.at != "" {
				row, col, _ := grid.ParseCell(spec.Anchor)
				on := ed.Spans(sh.Name, row, col, int(spec.Width), int(spec.Height))
				if c, _, over := a.places(sh).over(sh, on, ed.Spans); over {
					covers = append(covers, fmt.Sprintf("it lies over the chart at %s: rows of the usual height give it %s; put it elsewhere with --at, or make it lower with --size",
						grid.QuoteSheet(spec.Sheet)+"!"+c.Anchor, plural(rowsOf(int(spec.Height)), "row")))
				}
				if n, cells := holding(sh, on); n > 0 {
					covers = append(covers, fmt.Sprintf("it lies over %s that %s something: %s; put it elsewhere with --at, or leave that out for a place where nothing stands",
						plural(n, "cell"), map[bool]string{true: "holds", false: "hold"}[n == 1], grid.QuoteSheet(spec.Sheet)+"!"+listCells(cells, 5)))
				}
			}
			if err := ed.AddChart(spec); err != nil {
				return err
			}
			if err := ed.Save(a.dryRun); err != nil {
				return err
			}
			a.track(args[0], ed)
			res.File, res.DryRun = args[0], a.dryRun
			res.Warnings = append(append(append(covers, reconsider(spec)...), repeatedCategories(ed.Workbook(), spec)...), ed.Warnings()...)
			if a.json {
				return a.printJSON(res)
			}
			a.printDryRun()
			a.say(false, "added %s chart %q at %s: %s by %s, %s\n", res.Type, res.Title, grid.QuoteSheet(res.Sheet)+"!"+res.Anchor, strings.Join(res.Y, ", "), res.X, plural(res.Points, "point"))
			if res.Subtitle != "" {
				a.say(false, "  under the title: %s\n", res.Subtitle)
			}
			for _, d := range res.Drawn {
				a.printf("  %s\n", d)
			}
			a.printWarnings(res.Warnings)
			a.hint("sheets render %s %s", shellQuote(args[0]), shellQuote(res.Sheet))
			return nil
		},
	}
	f := add.Flags()
	f.StringVar(&ask.x, "x", "", "category column (header or letter)")
	f.StringSliceVar(&ask.y, "y", nil, "value columns (headers or letters; repeat or separate with commas)")
	f.StringVarP(&ask.typ, "type", "t", "", "column, bar, line, area, pie or scatter (default: chosen from the data)")
	f.BoolVar(&ask.stacked, "stacked", false, "stack the series (column, bar, area)")
	f.StringVar(&ask.title, "title", "", "chart title (default: the columns plotted)")
	f.StringVar(&ask.at, "at", "", "top-left cell, Sheet!H2 or H2 (default: right of the table, or of what stands beside it)")
	f.StringVar(&ask.size, "size", "", "width x height in pixels (default: 640x360, taller for many bars)")
	f.Var((*oneName)(&ask.focus), "focus", "what the chart is about: a value column, or one of the categories; the rest goes quiet")
	f.StringVar(&ask.against, "against", "", "the column the values are held against (a budget, a target, last year), drawn quietly behind")
	f.StringVar(&ask.subtitle, "subtitle", "", "a line under the title: what is measured, and its unit")

	list := &cobra.Command{
		Use:   "list <file> [sheet]",
		Short: "List charts with their type, title and data",
		Args:  cobra.RangeArgs(1, 2),
		RunE: func(cmd *cobra.Command, args []string) error {
			wb, err := a.open(args[0])
			if err != nil {
				return err
			}
			var out []sheetCharts
			for _, s := range wb.Sheets {
				if len(args) > 1 && !strings.EqualFold(s.Name, args[1]) {
					continue
				}
				if len(s.Charts) > 0 {
					sc := sheetCharts{Sheet: s.Name}
					for _, c := range s.Charts {
						sc.Charts = append(sc.Charts, c.Shown())
					}
					out = append(out, sc)
				}
			}
			if len(args) > 1 && wb.Sheet(args[1]) == nil {
				return wb.NoWorksheet(args[1])
			}
			if a.json {
				if out == nil {
					out = []sheetCharts{}
				}
				return a.printJSON(out)
			}
			if len(out) == 0 {
				a.printf("no charts\n")
				return nil
			}
			for _, sc := range out {
				for _, c := range sc.Charts {
					a.printf("%s  %s\n", grid.QuoteSheet(sc.Sheet)+"!"+c.Anchor, chartLine(c))
				}
			}
			return nil
		},
	}
	del := &cobra.Command{
		Use:   "delete <file> <Sheet!cell>",
		Short: "Delete the chart anchored at a cell",
		Args:  cobra.ExactArgs(2),
		RunE: func(cmd *cobra.Command, args []string) error {
			wb, err := a.chartBook(args[0])
			if err != nil {
				return err
			}
			sheet, cell, err := chartPlace(wb, args[1])
			if err != nil {
				return err
			}
			res, err := xlsx.DeleteChart(args[0], sheet, cell, a.dryRun)
			if err != nil {
				return err
			}
			a.trackBytes(args[0], res.Before, res.After)
			if a.json {
				out := map[string]any{"file": args[0], "deleted": chartRefText(sheet, cell)}
				if a.dryRun {
					out["dry_run"] = true
				}
				return a.printJSON(out)
			}
			a.printDryRun()
			a.say(false, "deleted the chart at %s\n", chartRefText(sheet, cell))
			return nil
		},
	}
	cmd.AddCommand(add, a.chartSetCmd(), list, del)
	return cmd
}

// chartLine describes a chart in one line.
func chartLine(c grid.Chart) string {
	line := c.Type
	if line == "" {
		line = "chart"
	}
	if c.Title != "" {
		line += fmt.Sprintf(" %q", c.Title)
	}
	var series []string
	for _, s := range c.Series {
		series = append(series, s.Values)
	}
	if len(series) > 0 {
		line += " · " + plural(len(series), "series") + ": " + strings.Join(series, ", ")
	}
	return line
}

// chartAsk is what a chart is asked to be.
type chartAsk struct {
	source, x, typ, title, subtitle, at, size, focus, against string
	y                                                         []string
	stacked                                                   bool
}

// chartSpec works out a chart of a table from the flags.
func (a *app) chartSpec(wb *grid.Workbook, ask chartAsk, spans spanner) (book.ChartSpec, *chartResult, error) {
	source, x, y, typ, stacked, title, at := ask.source, ask.x, ask.y, ask.typ, ask.stacked, ask.title, ask.at
	var spec book.ChartSpec
	t, err := a.chartTable(wb, source)
	if err != nil {
		return spec, nil, err
	}
	if t.Rows < 1 {
		return spec, nil, fmt.Errorf("table %s has no data rows", query.Quote(t.Name))
	}
	body := t.Body()
	a.leftOut(wb, t.Sheet, source, &body)
	find := func(name string) (int, bool) {
		for i, c := range t.Columns {
			if strings.EqualFold(c.Name, strings.TrimSpace(name)) {
				a.tookColumn(t.Sheet, t.Body().R1, c.Index(), name, "", true)
				return i, true
			}
		}
		if col, ok := grid.ColIndex(strings.TrimSpace(name)); ok {
			for i, c := range t.Columns {
				if c.Index() == col {
					a.tookColumn(t.Sheet, t.Body().R1, col, name, "", false)
					return i, true
				}
			}
		}
		return 0, false
	}
	columns := func() string {
		var names []string
		for _, c := range t.Columns {
			names = append(names, c.Name)
		}
		return strings.Join(names, ", ")
	}
	cellsOf := func(c query.Column, from, to int) string {
		return xlsx.ChartRef(t.Sheet, grid.Range{R1: from, C1: c.Index(), R2: to, C2: c.Index()})
	}
	unit := func(c query.Column) string { // as the chart reads it
		return xlsx.ReadUnit(wb, cellsOf(c, t.HeaderRow(), t.HeaderRow()), cellsOf(c, t.Body().R1, t.Body().R2)).Kind()
	}
	numeric := func(c query.Column) bool {
		switch c.Kind {
		case "integer", "decimal", "currency", "percent":
			return true
		}
		return false
	}

	// Categories.
	xi := -1
	if x != "" {
		i, ok := find(x)
		if !ok {
			return spec, nil, fmt.Errorf("--x %s: no such column in %s (columns: %s)", x, query.Quote(t.Name), columns())
		}
		xi = i
	} else {
		for i, c := range t.Columns {
			if !numeric(c) || typ == "scatter" {
				xi = i
				break
			}
		}
		if xi < 0 {
			xi = 0
		}
	}
	xc := t.Columns[xi]

	// Values.
	var ys []int
	if len(y) > 0 {
		for _, name := range y {
			i, ok := find(name)
			if !ok {
				return spec, nil, fmt.Errorf("--y %s: no such column in %s (columns: %s)", name, query.Quote(t.Name), columns())
			}
			if !numeric(t.Columns[i]) {
				return spec, nil, fmt.Errorf("--y %s holds %s, not numbers", t.Columns[i].Name, t.Columns[i].Kind)
			}
			if slices.Contains(ys, i) {
				return spec, nil, fmt.Errorf("--y names %s twice: a series drawn over itself does not show", t.Columns[i].Name)
			}
			ys = append(ys, i)
		}
	} else {
		for i, c := range t.Columns {
			if i == xi || !numeric(c) || analyze.IDLike(c.Name) {
				continue
			}
			ys = append(ys, i)
		}
		if len(ys) == 0 {
			return spec, nil, fmt.Errorf("%s has no number columns to plot (columns: %s)", query.Quote(t.Name), columns())
		}
		if len(ys) > xlsx.MaxSeries {
			return spec, nil, fmt.Errorf("%s has %d number columns; pick at most %d with --y", query.Quote(t.Name), len(ys), xlsx.MaxSeries)
		}
	}
	against := -1 // the column the others are held against
	if ask.against != "" {
		i, ok := find(ask.against)
		if !ok {
			return spec, nil, fmt.Errorf("--against %s: no such column in %s (columns: %s)", ask.against, query.Quote(t.Name), columns())
		}
		if !numeric(t.Columns[i]) {
			return spec, nil, fmt.Errorf("--against %s holds %s, not numbers", t.Columns[i].Name, t.Columns[i].Kind)
		}
		against = i
		if len(y) == 0 { // the first column in its unit
			ys = slices.DeleteFunc(ys, func(k int) bool {
				return k == i || unit(t.Columns[k]) != unit(t.Columns[i])
			})
			if len(ys) > 1 {
				var names []string
				for _, k := range ys {
					names = append(names, t.Columns[k].Name)
				}
				return spec, nil, fmt.Errorf("--against %s: say with --y which column is held against it (%s)", t.Columns[i].Name, strings.Join(names, ", "))
			}
		}
		ys = slices.DeleteFunc(ys, func(k int) bool { return k == i })
		if len(ys) != 1 {
			return spec, nil, fmt.Errorf("--against holds one column against another: give the one with --y")
		}
		if typ == "pie" || typ == "scatter" || typ == "area" || stacked {
			return spec, nil, fmt.Errorf("--against is for columns, bars and lines")
		}
		ys = append(ys, i)
	}
	// One axis, one unit: different units on one axis mislead. A measure and
	// its percentage each get a part of the chart instead.
	rate := 0
	if pair := unitPair(ys, func(i int) bool { return unit(t.Columns[i]) == "percent" }); pair > 0 && !stacked && (typ == "" || typ == "column") {
		rate = pair
	}
	if len(y) == 0 && rate == 0 {
		groups := map[string][]string{}
		var order []string
		for _, i := range ys {
			u := unit(t.Columns[i])
			if groups[u] == nil {
				order = append(order, u)
			}
			groups[u] = append(groups[u], t.Columns[i].Name)
		}
		if len(order) > 1 {
			var parts []string
			example, of := groups[order[0]][0], order[0]
			word := func(name string) string { // --y is a list, by commas
				if i, ok := find(name); ok && strings.Contains(name, ",") {
					return grid.ColName(t.Columns[i].Index())
				}
				return name
			}
			for _, u := range order {
				parts = append(parts, u+": "+strings.Join(groups[u], ", "))
				if strings.HasPrefix(u, "currency") {
					example, of = groups[u][0], u // money is usually the story
				}
			}
			ways := "--y " + shellQuote(word(example))
			if g := groups[of]; len(g) > 1 {
				ways += ", or --y " + shellQuote(word(example)) + " --against " + shellQuote(word(g[1]))
			}
			if g := groups["percent"]; g != nil && of != "percent" && !stacked && (typ == "" || typ == "column") {
				ways += ", or --y " + shellQuote(word(example)+","+word(g[0])) + ", each in a band of its own"
			}
			return spec, nil, fmt.Errorf("%s has number columns in different units (%s); pick the ones to plot with --y, e.g. %s", query.Quote(t.Name), strings.Join(parts, "; "), ways)
		}
	}
	for _, i := range ys[1:] {
		if rate == 0 && unit(t.Columns[i]) != unit(t.Columns[ys[0]]) {
			return spec, nil, fmt.Errorf("%s (%s) and %s (%s) have different units; one axis cannot show both honestly, so chart them separately", t.Columns[ys[0]].Name, unit(t.Columns[ys[0]]), t.Columns[i].Name, unit(t.Columns[i]))
		}
	}

	points := body.Rows()
	cats := make([]string, 0, points)
	for r := body.R1; r <= body.R2; r++ {
		text := ""
		if v := wb.Value(wb.Sheet(t.Sheet), r, xc.Index()); v != nil {
			text = strings.TrimSpace(grid.Display(v, wb.FormatOf(v), wb.Date1904))
		}
		cats = append(cats, text)
	}
	dates := xc.Kind == "date" || xc.Kind == "datetime"
	if typ == "" {
		switch {
		case rate > 0 || dates && points < 3:
			typ = "column"
		case dates || points > 2 && inTime(cats) && against < 0:
			typ = "line"
		case points > 12 && !(against >= 0 && inTime(cats)) || longLabels(cats):
			typ = "bar"
		default:
			typ = "column"
		}
	}
	if typ == "scatter" && !numeric(xc) {
		return spec, nil, fmt.Errorf("a scatter plot needs numbers on the x axis; %s holds %s", xc.Name, xc.Kind)
	}

	w, h := uint(640), uint(360)
	if typ == "bar" { // each bar is a line to read
		h = max(h, uint(100+24*points))
	}
	if ask.size != "" {
		var err error
		if w, h, err = parseSize(ask.size); err != nil {
			return spec, nil, err
		}
	}
	s := wb.Sheet(t.Sheet)
	placeSheet := s.Name
	anchor := ""
	if at != "" {
		r, err := grid.ParseRef(at, wb.HasSheet)
		if err != nil || r.Range == nil {
			return spec, nil, fmt.Errorf("--at %q: give a cell, like H2 or Summary!B2", at)
		}
		if r.Sheet != "" {
			ps := wb.Sheet(r.Sheet)
			if ps == nil {
				return spec, nil, fmt.Errorf("--at %s: %w", at, wb.NoWorksheet(r.Sheet))
			}
			placeSheet = ps.Name
		}
		if r.Range.Rows() > 1 || r.Range.Cols() > 1 {
			return spec, nil, fmt.Errorf("--at %s: give one cell, the chart's top left (%s); --size sets how large it is", at, grid.CellName(r.Range.R1, r.Range.C1))
		}
		anchor = r.Range.String()
	} else {
		tr, _ := grid.ParseRange(t.Range)
		anchor = a.places(s).freePlace(s, tr, int(w), int(h), spans)
	}

	column := func(c query.Column) grid.Range {
		return grid.Range{R1: body.R1, C1: c.Index(), R2: body.R2, C2: c.Index()}
	}
	header := func(c query.Column) string {
		return xlsx.ChartRef(s.Name, grid.Range{R1: t.HeaderRow(), C1: c.Index(), R2: t.HeaderRow(), C2: c.Index()})
	}
	if rate == 1 { // the measure first, then its percentage
		slices.Reverse(ys)
		rate = 2
	}
	var names []string
	for _, i := range ys {
		names = append(names, t.Columns[i].Name)
	}
	spec = book.ChartSpec{
		Sheet: placeSheet, Anchor: anchor, Type: typ, Stacked: stacked, Title: title, Subtitle: ask.subtitle,
		Width: w, Height: h, Rate: rate, Categories: xlsx.ChartRef(s.Name, column(xc)), CategoryName: header(xc),
	}
	if against >= 0 {
		spec.Against = len(ys)
	}
	for _, i := range ys {
		spec.Series = append(spec.Series, book.SeriesSpec{Name: header(t.Columns[i]), Values: xlsx.ChartRef(s.Name, column(t.Columns[i]))})
	}
	// What the title names is what the chart is about, unless told otherwise.
	focus, told := ask.focus, true
	if focus == "" && title != "" {
		told = false
		focus = xlsx.TitleFocus(title, typ, stacked, against >= 0, rate > 0, names, cats)
	}
	spec.FocusGiven = ask.focus != ""
	if focus != "" && !strings.EqualFold(focus, "none") {
		if err := spec.FocusOn(wb, focus, false); err != nil && told {
			return spec, nil, err
		}
	}
	if err := spec.Filled(wb); err != nil {
		return spec, nil, err
	}
	var drawn []string
	loud := ""
	switch spec.Focus {
	case xlsx.FocusSeries:
		loud = names[spec.FocusSeries]
	case xlsx.FocusCategory:
		loud = spec.FocusText
	}
	switch {
	case loud != "" && !told:
		drawn = append(drawn, loud+" stands out, as the title names it (--focus none: nothing does)")
	case loud != "":
		drawn = append(drawn, loud+" stands out, the rest is quiet")
	case rate > 0:
		drawn = append(drawn, names[1]+" stands out over "+names[0]+" (--focus "+shellQuote(names[0])+" for the other way round)")
	case ask.focus == "" && typ != "scatter" && (len(ys) > 1 && against < 0 || points > 1 && !dates && !inTime(cats)):
		drawn = append(drawn, "nothing stands out: if the chart is about one of them, name it with --focus")
	}
	head, under := spec.Heading()
	kind := typ
	if stacked {
		kind = "stacked " + typ
	}
	return spec, &chartResult{Sheet: placeSheet, Anchor: anchor, Type: kind, Title: head, Subtitle: under, X: xc.Name, Y: names, Points: points, Drawn: drawn}, nil
}

// chartTable finds the table a chart plots: by table name (as sheets query
// names them) or by range, whose first row is the header.
func (a *app) chartTable(wb *grid.Workbook, source string) (*query.Table, error) {
	var tables []*query.Table
	if a.runEd != nil {
		tables = a.runEd.charts.tables
		if t := a.runEd.charts.ranges[source]; t != nil {
			return t, nil
		}
	}
	if tables == nil {
		var err error
		tables, err = query.Tables(wb, nil)
		if err != nil {
			return nil, err
		}
		if a.runEd != nil {
			a.runEd.charts.tables = tables
		}
	}
	for _, t := range tables {
		if strings.EqualFold(t.Name, source) {
			return t, nil
		}
	}
	r, err := grid.ParseRef(source, wb.HasSheet)
	if err == nil && wb.ChartSheet(r.Sheet) {
		return nil, wb.NoWorksheet(r.Sheet)
	}
	if err == nil && r.Range != nil {
		sheet := r.Sheet
		if sheet == "" {
			sheet = wb.FirstVisible().Name
		}
		ts, err := query.Tables(wb, []query.Extra{{Name: "chart source", Sheet: sheet, Range: *r.Range}})
		if err != nil {
			return nil, err
		}
		if a.runEd != nil {
			if a.runEd.charts.ranges == nil {
				a.runEd.charts.ranges = make(map[string]*query.Table)
			}
			a.runEd.charts.ranges[source] = ts[0]
		}
		return ts[0], nil
	}
	if s := wb.Sheet(source); s != nil {
		var here []*query.Table
		for _, t := range tables {
			if strings.EqualFold(t.Sheet, s.Name) {
				here = append(here, t)
			}
		}
		if len(here) == 1 {
			return here[0], nil
		}
		if len(here) > 1 {
			var names []string
			for _, t := range here {
				names = append(names, shellQuote(t.Name))
			}
			return nil, fmt.Errorf("sheet %s has several tables: give one of %s, or a range", grid.QuoteSheet(s.Name), strings.Join(names, ", "))
		}
		return nil, fmt.Errorf("give the chart's range including its header, such as %s!A1:D20", grid.QuoteSheet(s.Name))
	}
	var names []string
	for _, t := range tables {
		names = append(names, query.Quote(t.Name))
	}
	return nil, fmt.Errorf("no table %q (tables: %s)", source, strings.Join(names, ", "))
}

func parseSize(s string) (uint, uint, error) {
	w, h, ok := strings.Cut(strings.ToLower(s), "x")
	wi, err1 := strconv.Atoi(strings.TrimSpace(w))
	hi, err2 := strconv.Atoi(strings.TrimSpace(h))
	if !ok || err1 != nil || err2 != nil || wi < 200 || hi < 150 || wi > 4000 || hi > 4000 {
		return 0, 0, fmt.Errorf("--size %q: give width x height in pixels, like 640x360 (at least 200x150)", s)
	}
	return uint(wi), uint(hi), nil
}

// repeatedCategories warns when a chart's categories repeat: charts plot
// rows, so "revenue by region" over orders shows each order, not each
// region's total.
func repeatedCategories(wb *grid.Workbook, spec book.ChartSpec) []string {
	if spec.Type == "line" || spec.Type == "scatter" || spec.Type == "area" {
		return nil
	}
	r, err := grid.ParseRef(spec.Categories, nil)
	if err != nil || r.Range == nil {
		return nil
	}
	s := wb.Sheet(r.Sheet)
	if s == nil {
		return nil
	}
	seen := map[string]bool{}
	repeats := 0
	for row := r.Range.R1; row <= r.Range.R2; row++ {
		v := wb.Value(s, row, r.Range.C1)
		if v == nil {
			continue
		}
		k := grid.Display(v, wb.FormatOf(v), wb.Date1904)
		if seen[k] {
			repeats++
		}
		seen[k] = true
	}
	if repeats == 0 {
		return nil
	}
	return []string{fmt.Sprintf("the categories repeat (%s); the chart shows each row, not a total per category. For totals, aggregate first: sheets query FILE 'SELECT ..., SUM(...) AS ... FROM ... GROUP BY 1' --into Summary, then chart Summary", plural(repeats, "repeated value"))}
}

// oneName is a flag given once: given again, both names are kept, so that what
// reads them can say that only one will do, rather than drop the first.
type oneName string

func (n *oneName) String() string { return string(*n) }
func (n *oneName) Type() string   { return "string" }
func (n *oneName) Set(v string) error {
	if *n != "" {
		v = string(*n) + ", " + v
	}
	*n = oneName(v)
	return nil
}

// rowsOf is how many rows of the usual height a chart covers.
func rowsOf(pixels int) int { return (pixels + 19) / 20 }

// spanner is book.Editor.Spans: how far a drawing reaches is for the widths of columns and
// the heights of rows to say.
type spanner func(sheet string, row, col, width, height int) grid.Range

// chartOver finds a chart that one lying on these cells would lie over or under, and the
// last row of that chart.
func chartOver(s *grid.Sheet, on grid.Range, spans spanner) (c grid.Chart, end int, over bool) {
	for _, c := range s.Charts {
		r, k, ok := grid.ParseCell(c.Anchor)
		if !ok {
			continue
		}
		its := grid.Range{R1: r, C1: k, R2: r, C2: k}
		if row, col, ok := grid.ParseCell(c.To); ok {
			its.R2, its.C2 = row, col
		} else {
			w, h := c.Width, c.Height
			if w <= 0 || h <= 0 {
				w, h = usualChartWidth, usualChartHeight
			}
			its = spans(s.Name, r, k, w, h)
		}
		if !its.Intersect(on).Empty() {
			return c, its.R2, true
		}
	}
	return grid.Chart{}, 0, false
}

// holding counts the cells of a range that hold something, and gives them as ranges.
func holding(s *grid.Sheet, r grid.Range) (n int, cells []string) {
	var open, done []grid.Range // those that reach the row before
	at := 0
	var row []grid.Range
	end := func() {
		var next []grid.Range
		for _, o := range row {
			if i := slices.IndexFunc(open, func(b grid.Range) bool { return b.C1 == o.C1 && b.C2 == o.C2 && b.R2 == at-1 }); i >= 0 {
				o.R1 = open[i].R1
				open = slices.Delete(open, i, i+1)
			}
			next = append(next, o)
		}
		done, open, row = append(done, open...), next, nil
	}
	s.Each(r, func(rw, col int, c *grid.Cell) {
		if c.IsEmpty() {
			return
		}
		if rw != at {
			end()
			at = rw
		}
		n++
		if k := len(row) - 1; k >= 0 && row[k].C2 == col-1 {
			row[k].C2 = col
		} else {
			row = append(row, grid.Range{R1: rw, C1: col, R2: rw, C2: col})
		}
	})
	end()
	done = append(done, open...)
	slices.SortFunc(done, func(a, b grid.Range) int { return cmp.Or(a.R1-b.R1, a.C1-b.C1) })
	for _, d := range done {
		if d.Rows()*d.Cols() == 1 {
			cells = append(cells, grid.CellName(d.R1, d.C1))
		} else {
			cells = append(cells, d.String())
		}
	}
	return n, cells
}

// freePlace is where a chart of a table goes when nobody says: right of it, a column
// between, or right of what stands beside it there; below the charts already there, a row
// between. Where the sheet ends before the chart does, below all there is.
func (p *chartPlaces) freePlace(s *grid.Sheet, table grid.Range, width, height int, spans spanner) string {
	row, col, under := table.R1, table.C2+2, false
	key := chartSlot{table, width, height}
	if p != nil {
		if last, ok := p.last[key]; ok {
			row, col, under = last.row, last.col, last.under
		}
	}
	for {
		on := grid.Range{}
		if col <= grid.MaxCols {
			on = spans(s.Name, row, col, width, height)
		}
		if !under && (col > grid.MaxCols || on.C2 == grid.MaxCols) {
			row, col, under = max(s.Used().R2, table.R2)+2, table.C1, true
			continue
		}
		beside := col
		if !under {
			for _, pv := range s.Pivots {
				if !pv.Range.Intersect(on).Empty() {
					col = max(col, pv.Range.C2+2)
				}
			}
		}
		if col != beside {
			continue
		}
		if n, _ := holding(s, on); n > 0 && !under {
			// Right of all that stands beside these rows, not in a gap of it.
			s.Each(grid.Range{R1: on.R1, C1: on.C1, R2: on.R2, C2: grid.MaxCols}, func(_, c int, cell *grid.Cell) {
				if !cell.IsEmpty() {
					col = max(col, c+2)
				}
			})
			continue
		}
		_, end, over := p.over(s, on, spans)
		if !over {
			if p != nil && p.last != nil {
				p.last[key] = chartStart{row, col, under}
			}
			return grid.CellName(row, col)
		}
		if row = end + 2; row > grid.MaxRows {
			return grid.CellName(table.R1, table.C1) // full to its last row
		}
	}
}

const usualChartWidth = 640

const usualChartHeight = 360
