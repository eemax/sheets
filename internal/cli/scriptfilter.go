package cli

import (
	"fmt"
	"slices"
	"strings"

	"github.com/dop251/goja"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// Filters in Office Scripts: a sheet's AutoFilter, a table's, a table column's
// Filter, and the rows of a range that show (getVisibleView). Criteria go
// through the same conditions as sheets filter.

type jsAutoFilter struct {
	w *jsWorksheet
	t *jsTable // a table's own; nil for the sheet's
}

func (w *jsWorksheet) GetAutoFilter() *jsAutoFilter { return &jsAutoFilter{w: w} }

func (t *jsTable) GetAutoFilter() *jsAutoFilter {
	t.own("getAutoFilter")
	return &jsAutoFilter{t.GetWorksheet(), t}
}

func (t *jsTable) ClearFilters()   { t.GetAutoFilter().ClearCriteria() }
func (t *jsTable) ReapplyFilters() { t.GetAutoFilter().Reapply() }

// on is the filter as it stands.
func (f *jsAutoFilter) on() (filter.On, bool) {
	for _, o := range filter.Of(f.w.s.state(), f.w.s.sheet(f.w.ref)) {
		if f.t == nil && o.Table == "" || f.t != nil && strings.EqualFold(o.Table, f.t.name) {
			return o, true
		}
	}
	return filter.On{}, false
}

func (f *jsAutoFilter) change(o book.FilterOptions) {
	s := f.w.s
	if f.t != nil {
		o.Table, o.Range = f.t.name, grid.Range{}
	} else if sh := s.sheet(f.w.ref); len(sh.Spills) != 0 && !o.All && !o.Off {
		area := o.Range
		if on, ok := f.on(); ok {
			if area.Empty() {
				area = on.Ref
			}
			for _, c := range on.Columns {
				col := on.Ref.C1 + c.ID
				if !slices.Contains(o.Clear, col) {
					s.spillSource(sh, grid.Range{R1: area.R1 + 1, R2: area.R2, C1: col, C2: col})
				}
			}
		}
		for _, c := range o.Set {
			s.spillSource(sh, grid.Range{R1: area.R1 + 1, R2: area.R2, C1: c.Col, C2: c.Col})
		}
	}
	res, err := s.rangeEditor().Filter(s.sheetName(f.w.ref), o)
	s.must(err)
	switch {
	case o.Off:
		s.done = append(s.done, "took the filter off "+filterName(res))
	case len(res.Columns) == 0:
		s.done = append(s.done, fmt.Sprintf("%s: nothing filtered, %d of %s shown", filterName(res), res.Shown, plural(res.Rows, "row")))
	default:
		var says []string
		for _, c := range res.Columns {
			says = append(says, c.Header+" "+c.Condition)
		}
		s.done = append(s.done, fmt.Sprintf("filtered %s: %s · %d of %s shown", filterName(res), strings.Join(says, "; "), res.Shown, plural(res.Rows, "row")))
	}
	s.warnings = append(s.warnings, res.Notes...)
}

// Apply puts a filter on a range, and hides the rows of it that do not meet the
// criteria of a column, counted from 0.
func (f *jsAutoFilter) Apply(rng goja.Value, column goja.Value, criteria goja.Value) {
	s := f.w.s
	rg := s.rangeArg(rng, f.w.GetRange("A1"))
	if !strings.EqualFold(rg.sheet.name, f.w.ref.name) {
		s.fail("autoFilter.apply: %s is on another sheet than this filter, which is %s's; use that sheet's getAutoFilter()", rg.GetAddress(), f.w.ref.name)
	}
	area := rg.bounded()
	if !isGiven(criteria) {
		if isGiven(column) {
			f.ClearColumnCriteria(column)
			return
		}
		if f.t == nil {
			s.must(s.editor().View(s.sheetName(f.w.ref), book.ViewOptions{Filter: &area}))
		}
		return
	}
	if !isGiven(column) {
		s.fail("autoFilter.apply: criteria need the column they are for, counted from 0")
	}
	n := s.whole(column, "autoFilter.apply: the column")
	if n < 0 || n >= area.Cols() {
		s.fail("autoFilter.apply: column %d is outside %s, whose columns count from 0", n, rg.GetAddress())
	}
	f.change(book.FilterOptions{Range: area, Set: []book.FilterChoice{{Col: area.C1 + n, Cond: s.criteria(criteria.ToObject(s.vm))}}})
}

func (f *jsAutoFilter) Remove() {
	if f.t != nil {
		f.change(book.FilterOptions{Off: true})
		return
	}
	s := f.w.s
	if _, ok := f.on(); ok {
		f.change(book.FilterOptions{Off: true})
		return
	}
	s.must(s.editor().View(s.sheetName(f.w.ref), book.ViewOptions{NoFilter: true}))
}

func (f *jsAutoFilter) ClearCriteria() {
	if o, ok := f.on(); ok && o.Active() {
		f.change(book.FilterOptions{All: true})
	}
}

func (f *jsAutoFilter) ClearColumnCriteria(column goja.Value) {
	n := f.w.s.whole(column, "autoFilter.clearColumnCriteria: the column")
	o, ok := f.on()
	if ok && (n < 0 || n >= o.Ref.Cols()) {
		f.w.s.fail("autoFilter.clearColumnCriteria: column %d is outside %s, whose columns count from 0", n, o.Ref)
	}
	f.clearColumn(n)
}

func (f *jsAutoFilter) clearColumn(n int) {
	if o, ok := f.on(); ok && o.Active() {
		f.change(book.FilterOptions{Clear: []int{o.Ref.C1 + n}})
	}
}

func (f *jsAutoFilter) Reapply() {
	if o, ok := f.on(); ok && o.Active() {
		f.change(book.FilterOptions{Reapply: true})
	}
}

func (f *jsAutoFilter) GetEnabled() bool        { _, ok := f.on(); return ok }
func (f *jsAutoFilter) GetIsDataFiltered() bool { o, ok := f.on(); return ok && o.Active() }
func (f *jsAutoFilter) GetRange() goja.Value {
	o, ok := f.on()
	if !ok {
		return goja.Undefined()
	}
	return f.w.s.vm.ToValue(&jsRange{s: f.w.s, sheet: f.w.ref, r: o.Ref})
}

// jsFilter is a table column's filter.
type jsFilter struct{ c *jsTableColumn }

func (c *jsTableColumn) GetFilter() *jsFilter {
	c.t.own("getFilter")
	return &jsFilter{c}
}

func (f *jsFilter) set(cond string) {
	f.c.t.GetAutoFilter().change(book.FilterOptions{Set: []book.FilterChoice{{Col: f.c.GetRange().r.C1, Cond: cond}}})
}

func (f *jsFilter) Clear() {
	f.c.t.GetAutoFilter().clearColumn(f.c.GetRange().r.C1 - f.c.t.GetRange().r.C1)
}
func (f *jsFilter) Apply(criteria goja.Value) {
	if !isGiven(criteria) {
		f.c.t.s.fail("filter.apply: give the criteria, like {filterOn: ExcelScript.FilterOn.values, values: [\"Open\"]}")
	}
	f.set(f.c.t.s.criteria(criteria.ToObject(f.c.t.s.vm)))
}
func (f *jsFilter) ApplyValuesFilter(values goja.Value) {
	f.set(f.c.t.s.valuesCondition(values))
}
func (f *jsFilter) ApplyCustomFilter(one string, two goja.Value, oper string) {
	f.set(f.c.t.s.customCondition(one, two, oper))
}
func (f *jsFilter) ApplyTopItemsFilter(n int)      { f.set(fmt.Sprintf("top %d", n)) }
func (f *jsFilter) ApplyBottomItemsFilter(n int)   { f.set(fmt.Sprintf("bottom %d", n)) }
func (f *jsFilter) ApplyTopPercentFilter(n int)    { f.set(fmt.Sprintf("top %d%%", n)) }
func (f *jsFilter) ApplyBottomPercentFilter(n int) { f.set(fmt.Sprintf("bottom %d%%", n)) }
func (f *jsFilter) ApplyDynamicFilter(what string) { f.set(f.c.t.s.dynamicCondition(what)) }

// criteria turns an ExcelScript.FilterCriteria into a condition.
func (s *scriptSession) criteria(o *goja.Object) string {
	s.keys(o, "the filter's criteria", "filterOn", "criterion1", "criterion2", "operator", "values", "dynamicCriteria")
	get := func(key string) string {
		if v := o.Get(key); isGiven(v) {
			return v.String()
		}
		return ""
	}
	on := strings.ToLower(get("filterOn"))
	switch on {
	case "values":
		return s.valuesCondition(o.Get("values"))
	case "custom":
		return s.customCondition(get("criterion1"), o.Get("criterion2"), get("operator"))
	case "topitems", "bottomitems", "toppercent", "bottompercent":
		cond := on[:3] + " " + get("criterion1")
		if strings.HasPrefix(on, "bottom") {
			cond = "bottom " + get("criterion1")
		}
		if strings.HasSuffix(on, "percent") {
			cond += "%"
		}
		return cond
	case "dynamic":
		return s.dynamicCondition(get("dynamicCriteria"))
	case "":
		s.fail("a filter's criteria need filterOn, like ExcelScript.FilterOn.values")
	}
	s.fail("filterOn %q: sheets filters by values, custom, topItems, bottomItems, topPercent, bottomPercent and dynamic", get("filterOn"))
	return ""
}

func (s *scriptSession) valuesCondition(v goja.Value) string {
	if !isGiven(v) || v.ExportType() == nil {
		s.fail("a values filter needs values, like [\"Open\", \"Late\"]")
	}
	arr, ok := v.(*goja.Object)
	if !ok || arr.ClassName() != "Array" {
		s.fail("a values filter needs a list of values, like [\"Open\", \"Late\"], not %s", v)
	}
	var out []string
	for i := 0; i < int(arr.Get("length").ToInteger()); i++ {
		work.Poll()
		item := arr.Get(fmt.Sprint(i))
		if _, text := item.Export().(string); !text {
			if o, ok := item.(*goja.Object); ok && isGiven(o.Get("date")) {
				// {date: "2026-03-01", specificity: "Month"}
				day, cut := o.Get("date").String(), 10
				if x := o.Get("specificity"); isGiven(x) {
					n, known := map[string]int{"year": 4, "month": 7, "day": 10}[strings.ToLower(x.String())]
					if !known {
						s.fail("a date's specificity %q: sheets takes a year, a month or a day", x)
					}
					cut = n
				}
				out = append(out, day[:min(cut, len(day))])
				continue
			}
		}
		text := item.String()
		if text == "" {
			out = append(out, "blank")
			continue
		}
		out = append(out, `"`+strings.ReplaceAll(text, `"`, `""`)+`"`)
	}
	if len(out) == 0 {
		s.fail("a values filter needs values, like [\"Open\", \"Late\"]")
	}
	return "in " + strings.Join(out, ", ")
}

func (s *scriptSession) customCondition(one string, two goja.Value, oper string) string {
	text := func(v string) string {
		if strings.EqualFold(v, "blank") { // the word alone is the empty cells
			return `"` + v + `"`
		}
		return v
	}
	test := func(c string) string {
		c = strings.TrimSpace(c)
		switch c {
		case "=":
			return "blank"
		case "<>":
			return "not blank"
		}
		for _, op := range []string{"<>", ">=", "<=", "=", ">", "<"} {
			if strings.HasPrefix(c, op) {
				return op + " " + text(strings.TrimSpace(c[len(op):]))
			}
		}
		return "= " + text(c)
	}
	cond := test(one)
	if !isGiven(two) || two.String() == "" {
		return cond
	}
	switch strings.ToLower(oper) {
	case "", "and":
		return cond + " and " + test(two.String())
	case "or":
		return cond + " or " + test(two.String())
	}
	s.fail("the operator %q between two criteria: give ExcelScript.FilterOperator.and or .or", oper)
	return ""
}

func (s *scriptSession) dynamicCondition(what string) string {
	low := strings.ToLower(what)
	switch low {
	case "aboveaverage":
		return "above average"
	case "belowaverage":
		return "below average"
	}
	if period, ok := strings.CutPrefix(low, "alldatesinperiod"); ok {
		if q, ok := strings.CutPrefix(period, "quarter"); ok {
			return "in Q" + q
		}
		return "in " + period
	}
	s.fail("the dynamic filter %q changes with the day it is applied, or is one sheets does not judge: give the dates (>= 2026-03-01)", what)
	return ""
}

// jsRangeView is the part of a range that shows: Office Scripts' RangeView.
type jsRangeView struct {
	rg   *jsRange
	rows []int
	cols []int
}

func (r *jsRange) GetVisibleView() *jsRangeView {
	b, sh := r.bounded(), r.s.sheet(r.sheet)
	r.s.state()
	v := &jsRangeView{rg: r}
	for n := b.R1; n <= b.R2; n++ {
		work.Poll()
		if !sh.RowHidden(n) {
			v.rows = append(v.rows, n)
		}
	}
	for n := b.C1; n <= b.C2; n++ {
		if !sh.ColHidden(n) {
			v.cols = append(v.cols, n)
		}
	}
	return v
}

func (v *jsRangeView) cells(resolve bool, fn func(c *grid.Cell, row, col int) any) goja.Value {
	s := v.rg.s
	if len(v.rows)*len(v.cols) > readLimit {
		s.fail("%s shows %d cells; read it in parts", v.rg.GetAddress(), len(v.rows)*len(v.cols))
	}
	sh := s.sheet(v.rg.sheet)
	var rows []any
	for _, row := range v.rows {
		work.Poll()
		var line []any
		for _, col := range v.cols {
			var c *grid.Cell
			if resolve {
				c = s.cellValue(sh, row, col)
			} else {
				c = sh.At(row, col)
			}
			line = append(line, fn(c, row, col))
		}
		rows = append(rows, s.array(line))
	}
	return s.array(rows)
}

func (v *jsRangeView) GetValues() goja.Value   { return v.cells(true, v.rg.value) }
func (v *jsRangeView) GetTexts() goja.Value    { return v.cells(true, v.rg.text) }
func (v *jsRangeView) GetFormulas() goja.Value { return v.cells(false, v.rg.formulaOf) }
func (v *jsRangeView) GetRowCount() int        { return len(v.rows) }
func (v *jsRangeView) GetColumnCount() int     { return len(v.cols) }
func (v *jsRangeView) GetRange() *jsRange      { return v.rg }

// GetRows are the rows of the view, each a view of one row.
func (v *jsRangeView) GetRows() goja.Value {
	var out []any
	for _, n := range v.rows {
		work.Poll()
		r := v.rg.r
		r.R1, r.R2 = n, n
		out = append(out, &jsRangeView{rg: v.rg.sub(r), rows: []int{n}, cols: slices.Clone(v.cols)})
	}
	return v.rg.s.array(out)
}

func (v *jsRangeView) GetCellAddresses() goja.Value {
	return v.cells(false, func(_ *grid.Cell, row, col int) any {
		return grid.FormatRef(v.rg.sheet.name, grid.Range{R1: row, C1: col, R2: row, C2: col})
	})
}

// GetRowHidden tells whether the rows of the range are hidden.
func (r *jsRange) GetRowHidden() goja.Value {
	return r.lineHidden(false)
}
func (r *jsRange) GetColumnHidden() goja.Value { return r.lineHidden(true) }

// lineHidden is null where some lines are hidden and some are not, as in Excel.
func (r *jsRange) lineHidden(cols bool) goja.Value {
	b, sh := r.bounded(), r.s.sheet(r.sheet)
	from, to, hidden := b.R1, b.R2, sh.RowHidden
	if cols {
		from, to, hidden = b.C1, b.C2, sh.ColHidden
	}
	n := 0
	for i := from; i <= to; i++ {
		work.Poll()
		if hidden(i) {
			n++
		}
	}
	if n > 0 && n <= to-from {
		return goja.Null()
	}
	return r.s.vm.ToValue(n > 0)
}
