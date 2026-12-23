package xlsx

import (
	"bytes"
	"cmp"
	"errors"
	"fmt"
	"regexp"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// FilterChoice is a condition on a column of a filter.
type FilterChoice struct {
	Col  int // the sheet's column
	Cond string
}

// FilterOptions say what to change in a filter.
type FilterOptions struct {
	// Table is the Excel table whose filter it is; "" for the sheet's own, over
	// Range with its header row (the zero Range for the one the sheet has).
	Table string
	Range grid.Range
	Set   []FilterChoice
	// Alone has only the conditions of Set stay, none given before.
	Alone bool
	// Clear are columns to let everything through again; All clears them all.
	Clear []int
	All   bool
	// Reapply judges the rows again, as Excel's button does.
	Reapply bool
	// Off takes the buttons away too, and every row shows.
	Off bool
}

// FilterColumn is what is chosen in one column.
type FilterColumn struct {
	Column    string `json:"column"`
	Header    string `json:"header"`
	Condition string `json:"condition"`
}

// FilterResult is a filter as it stands.
type FilterResult struct {
	Range   string         `json:"range"`
	Table   string         `json:"table,omitempty"`
	Columns []FilterColumn `json:"columns"`
	Rows    int            `json:"rows"`
	Shown   int            `json:"shown"`
	Hidden  int            `json:"hidden"`
	Notes   []string       `json:"notes,omitempty"`
}

func (r *FilterResult) note(format string, args ...any) {
	if n := fmt.Sprintf(format, args...); !slices.Contains(r.Notes, n) {
		r.Notes = append(r.Notes, n)
	}
}

// filterOn finds the filter of an Excel table, or the sheet's own.
func filterOn(wb *grid.Workbook, s *grid.Sheet, table string) (filter.On, bool) {
	for _, o := range filter.Of(wb, s) {
		if strings.EqualFold(o.Table, table) {
			return o, true
		}
	}
	return filter.On{}, false
}

// Filter sets, changes, clears or removes a filter and hides the rows it does
// not let through, as Excel does.
func (e *Editor) Filter(sheet string, o FilterOptions) (FilterResult, error) {
	var res FilterResult
	if err := e.tablesFresh(); err != nil {
		return res, err
	}
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return res, err
	}
	s := e.wb.Sheet(sheet)
	on, has := filterOn(e.wb, s, o.Table)
	if o.Table == "" {
		if has && o.Range.R1 > 0 && o.Range != on.Ref && (o.Range.R1 != on.Ref.R1 || o.Range.C1 != on.Ref.C1 || o.Range.C2 != on.Ref.C2) && !o.Off {
			return res, &CannotDo{fmt.Sprintf("the sheet's filter is over %s, and a sheet has one (an Excel table has its own): filter that, or take it off first", on.Ref), fmt.Sprintf("sheets filter <file> %s --off", cliSheet(sheet))}
		}
	} else if !has {
		t, _, err := e.tableIs(o.Table)
		if err != nil {
			return res, err
		}
		if t.headers == 0 {
			return res, fmt.Errorf("Excel table %s shows no header row, and its filter is on it", t)
		}
	}
	if o.Off {
		if !has {
			return res, fmt.Errorf("%s has no filter", cliSheet(sheet))
		}
		return e.filterOff(sheet, on)
	}
	// What is chosen now, and what will be.
	want := filter.Filter{Ref: on.Filter.RefOr(o.Range)}
	if o.Table != "" && !has {
		t, _, _ := e.tableIs(o.Table)
		want.Ref = t.ref
		want.Ref.R2 -= t.totals
	}
	if want.Ref.R1 == 0 {
		return res, fmt.Errorf("sheet %s has no filter: say what to filter by (sheets filter <file> %s 'Column = value')", grid.QuoteSheet(sheet), cliSheet(sheet))
	}
	if has {
		want.Columns = slices.Clone(on.Columns)
		if o.Table == "" && o.Range.R1 > 0 && o.Range.R2 != on.Ref.R2 {
			want.Ref.R2 = o.Range.R2
		}
	}
	if has && o.Table == "" && want.Ref.R2 == on.Ref.R2 && (len(o.Set) > 0 || o.Reapply) {
		if n := e.takeBelow(s, &want.Ref); n > 0 {
			res.note("the filter takes in the %s below it, as in Excel: it is now over %s", map[bool]string{true: "row", false: countOf(n, "row")}[n == 1], want.Ref)
		}
	}
	if want.Ref.Rows() < 2 {
		return res, fmt.Errorf("%s holds a header row alone: a filter needs rows under it", grid.FormatRef(sheet, want.Ref))
	}
	if o.Table == "" {
		if t, _, ok := e.tableOver(sheet, want.Ref); ok {
			return res, fmt.Errorf("%s overlaps Excel table %s, which has a filter of its own: filter %s", want.Ref, t, t.name)
		}
	}
	for i := range want.Columns {
		if c := &want.Columns[i]; o.All || o.Alone || slices.Contains(o.Clear, want.Ref.C1+c.ID) {
			want.Set(filter.Column{ID: c.ID})
		}
	}
	value := func(row, col int) (grid.Cell, bool) {
		v, _, ok := e.Evaluate(sheet, row, col)
		return v, ok
	}
	rows := want.Rows()
	built := map[int]filter.Column{}
	for _, x := range o.Set {
		id := x.Col - want.Ref.C1
		if id < 0 || id >= want.Ref.Cols() {
			return res, fmt.Errorf("column %s is outside the filter's %s", grid.ColName(x.Col), want.Ref)
		}
		label := filter.Label(e.wb, s, want.Ref.R1, x.Col)
		cells, err := filter.Cells(e.wb, s, rows, x.Col, value)
		if err != nil {
			return res, fmt.Errorf("%s: %w", label, err)
		}
		c, notes, err := filter.Build(id, x.Cond, cells, e.wb.Date1904)
		if err != nil {
			return res, fmt.Errorf("%s: %w", label, err)
		}
		if was, twice := built[id]; twice {
			if c, err = filter.Join(was, c); err != nil {
				return res, fmt.Errorf("%s: %w", label, err)
			}
		}
		built[id] = c
		want.Set(c)
		for _, n := range notes {
			res.note("%s: %s", label, n)
		}
	}
	judged := filter.Over(e.wb, s, o.Table, &want)
	show, err := judged.Judge(value)
	if err != nil {
		return res, err
	}
	if o.Table == "" && want.Active() {
		if row := want.Ref.R2 + 1; !emptyIn(s, grid.Range{R1: row, C1: want.Ref.C1, R2: row, C2: want.Ref.C2}) {
			what := "row"
			if totalRow(s, want.Ref, row) {
				what = "the total in row"
			}
			res.note("%s %d stands right below the filter: Excel takes it in when someone reapplies the filter there; an empty row between them keeps it out", what, row)
		}
	}
	if err := e.setFilter(sheet, o.Table, has, on, &want, show); err != nil {
		return res, err
	}
	res = e.filterState(sheet, o.Table, res.Notes)
	return res, nil
}

// takeBelow has a filter take in the rows written right below it, as Excel does
// when it is applied again; unlike Excel not a total, which nobody means as a row
// of data. It gives how many.
func (e *Editor) takeBelow(s *grid.Sheet, r *grid.Range) int {
	n := 0
	for row := r.R2 + 1; row <= s.Used().R2; row++ {
		if emptyIn(s, grid.Range{R1: row, C1: r.C1, R2: row, C2: r.C2}) || totalRow(s, *r, row) {
			break
		}
		if _, _, ok := e.tableOver(s.Name, grid.Range{R1: row, C1: r.C1, R2: row, C2: r.C2}); ok {
			break
		}
		n++
	}
	r.R2 += n
	return n
}

func emptyIn(s *grid.Sheet, r grid.Range) bool {
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			if c := s.At(row, col); c != nil && !c.IsEmpty() {
				return false
			}
		}
	}
	return true
}

// totalRow tells whether a row below a filter sums up its rows: a formula there
// reads several of them in its own column.
func totalRow(s *grid.Sheet, r grid.Range, row int) bool {
	for col := r.C1; col <= r.C2; col++ {
		c := s.At(row, col)
		if c == nil || c.Formula == "" {
			continue
		}
		for _, u := range formula.RefUses(c.Formula) {
			if u.Sheet == "" && u.Range.C1 == col && u.Range.C2 == col && u.Range.R2 > u.Range.R1 && u.Range.R2 > r.R1 && u.Range.R1 <= r.R2 {
				return true
			}
		}
	}
	return false
}

// tableOver finds an Excel table that shares cells with r.
func (e *Editor) tableOver(sheet string, r grid.Range) (tableNow, int, bool) {
	for i, t := range e.tablesOn(sheet) {
		if !t.ref.Intersect(r).Empty() {
			return t, i, true
		}
	}
	return tableNow{}, 0, false
}

// setFilter writes a filter: its element, and which rows are hidden.
func (e *Editor) setFilter(sheet, table string, has bool, was filter.On, want *filter.Filter, show []bool) error {
	rows := want.Rows()
	s := e.wb.Sheet(sheet)
	// Excel shows every row the filter lets through, one hidden by hand too.
	for i, yes := range show {
		if row := rows.R1 + i; yes == s.RowHidden(row) {
			if err := e.f.SetRowVisible(sheet, row, yes); err != nil {
				return err
			}
		}
	}
	// Rows it no longer reaches show.
	if has {
		for row := rows.R2 + 1; row <= was.Ref.R2; row++ {
			if s.RowHidden(row) && was.Active() {
				if err := e.f.SetRowVisible(sheet, row, true); err != nil {
					return err
				}
			}
		}
	}
	e.rowsShown(sheet)
	if table != "" {
		_, i, err := e.tableIs(table)
		if err != nil {
			return err
		}
		t, _, err := e.settle(i)
		if err != nil {
			return err
		}
		if !has { // buttons a person took off
			t.xml = bytes.Replace(t.xml, []byte("<tableColumns"), []byte(`<autoFilter ref="`+want.Ref.String()+`"/><tableColumns`), 1)
		}
		t.xml = filterEl.ReplaceAllFunc(t.xml, func(el []byte) []byte { return filterElement(el, want) })
		t.choice = want.Active()
		e.edits++
		return e.settleEdits()
	}
	if !has || was.Ref != want.Ref {
		r := want.Ref
		if err := e.View(sheet, ViewOptions{Filter: &r}); err != nil {
			return err
		}
	}
	if e.patches.filters == nil {
		e.patches.filters = map[string]*filter.Filter{}
	}
	e.patches.filters[sheet] = want
	e.edits++
	return e.settleEdits()
}

// filterElement writes a filter's columns into its element; how its rows were
// sorted stays.
func filterElement(el []byte, f *filter.Filter) []byte {
	g := filterClose.FindSubmatch(el)
	if g == nil {
		return el
	}
	inner := f.XML() + string(sortStateEl.Find(g[2]))
	if inner == "" {
		return []byte("<autoFilter" + string(g[1]) + "/>")
	}
	return []byte("<autoFilter" + strings.TrimRight(string(g[1]), " ") + ">" + inner + "</autoFilter>")
}

// filterOff takes a filter away: every row it was over shows.
func (e *Editor) filterOff(sheet string, on filter.On) (FilterResult, error) {
	var res FilterResult
	rows := on.Rows()
	res.Range, res.Table = grid.FormatRef(sheet, on.Ref), on.Table
	res.Rows, res.Shown = rows.Rows(), rows.Rows()
	s := e.wb.Sheet(sheet)
	if on.Active() {
		for row := rows.R1; row <= rows.R2; row++ {
			if s.RowHidden(row) {
				if err := e.f.SetRowVisible(sheet, row, true); err != nil {
					return res, err
				}
			}
		}
	} else if rows, shown := on.Counts(); shown < rows {
		res.Shown, res.Hidden = shown, rows-shown // hidden by hand
	}
	e.rowsShown(sheet)
	if on.Table == "" {
		return res, errors.Join(e.View(sheet, ViewOptions{NoFilter: true}), e.settleEdits())
	}
	_, i, err := e.tableIs(on.Table)
	if err != nil {
		return res, err
	}
	t, _, err := e.settle(i)
	if err != nil {
		return res, err
	}
	t.xml = filterEl.ReplaceAll(t.xml, nil)
	t.choice, t.filter = false, false
	e.edits++
	return res, e.settleEdits()
}

// filterState tells a filter as it stands, and what reads the rows it hides.
func (e *Editor) filterState(sheet, table string, notes []string) FilterResult {
	s := e.wb.Sheet(sheet)
	on, ok := filterOn(e.wb, s, table)
	res := StateOf(sheet, on, ok)
	res.Notes = notes
	return res
}

// StateOf tells a filter as it stands.
func StateOf(sheet string, on filter.On, ok bool) FilterResult {
	res := FilterResult{Table: on.Table, Columns: []FilterColumn{}}
	if !ok {
		return res
	}
	res.Range = grid.FormatRef(sheet, on.Ref)
	res.Rows, res.Shown = on.Counts()
	res.Hidden = res.Rows - res.Shown
	for _, c := range on.Columns {
		if c.Active() {
			res.Columns = append(res.Columns, FilterColumn{grid.ColName(on.Ref.C1 + c.ID), on.Label(c.ID), on.ColumnWords(c)})
		}
	}
	return res
}

var (
	sheetPrOpen = regexp.MustCompile(`<sheetPr\b[^>]*>`)
	worksheetEl = regexp.MustCompile(`<worksheet\b[^>]*>`)
)

// setFilter writes a filter set anew into its sheet's part, and that it is in
// use, which has Excel show its rows' numbers blue and offer to clear it.
func (pt *patches) setFilter(b []byte, f *filter.Filter) []byte {
	i := bytes.LastIndex(b, []byte("sheetData>"))
	if i < 0 {
		return b
	}
	done := false
	tail := filterEl.ReplaceAllFunc(b[i:], func(el []byte) []byte {
		if done {
			return el
		}
		done = true
		return filterElement(el, f)
	})
	b = append(bytes.Clone(b[:i]), tail...)
	if !f.Active() {
		return b
	}
	if m := sheetPrOpen.Find(b[:i]); m != nil {
		return bytes.Replace(b, m, []byte(setAttr(string(m), "filterMode", "true")), 1)
	}
	return worksheetEl.ReplaceAllFunc(b, func(m []byte) []byte { return append(bytes.Clone(m), `<sheetPr filterMode="true"></sheetPr>`...) })
}

// FilterReaders finds the formulas that work out many cells of which a filter
// hides some: those that count the hidden ones all the same (SUM), and those that
// leave them out (SUBTOTAL, AGGREGATE).
func FilterReaders(wb *grid.Workbook, sheet string, r grid.Range) (count, leave []string) {
	s := wb.Sheet(sheet)
	var tables []formula.Table
	for _, on := range wb.Sheets {
		for _, t := range on.Tables {
			tables = append(tables, formula.Table{Name: t.Name, Sheet: on.Name, Ref: t.Range, Headers: map[bool]int{true: 0, false: 1}[t.Headless], Totals: t.Totals, Columns: t.Columns})
		}
	}
	hides := func(x grid.Range) bool {
		if x = x.Intersect(r); x.Empty() || x.Rows() < 2 {
			return false
		}
		rows, shown := filter.CountRows(s, x)
		return shown < rows
	}
	for _, on := range wb.Sheets {
		on.Each(on.Used(), func(row, col int, c *grid.Cell) {
			if c.Formula == "" {
				return
			}
			calls := formula.Calls(c.Formula)
			sums := slices.ContainsFunc(calls, func(f string) bool { return sumsUp[f] })
			leaves := slices.ContainsFunc(calls, func(f string) bool { return f == "SUBTOTAL" || f == "AGGREGATE" })
			if !sums && !leaves {
				return
			}
			text := c.Formula
			if strings.Contains(text, "[") {
				for _, t := range tables {
					text = formula.TableToCells(text, on.Name, row, col, t)
				}
			}
			if !slices.ContainsFunc(formula.RefUses(text), func(u formula.RefUse) bool {
				return strings.EqualFold(cmp.Or(u.Sheet, on.Name), sheet) && hides(u.Range)
			}) {
				return
			}
			at := grid.CellName(row, col)
			if on != s {
				at = grid.FormatRef(on.Name, grid.Range{R1: row, C1: col, R2: row, C2: col})
			}
			if leaves {
				leave = append(leave, at)
			} else {
				count = append(count, at)
			}
		})
	}
	return count, leave
}

var sumsUp = func() map[string]bool {
	m := map[string]bool{}
	for _, f := range strings.Fields("SUM SUMIF SUMIFS SUMPRODUCT AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS MIN MAX MINIFS MAXIFS MEDIAN MODE MODE.SNGL PRODUCT STDEV STDEV.S STDEV.P VAR VAR.S VAR.P LARGE SMALL PERCENTILE PERCENTILE.INC QUARTILE QUARTILE.INC GROUPBY PIVOTBY") {
		m[f] = true
	}
	return m
}()
