package xlsx

import (
	"bytes"
	"cmp"
	"errors"
	"fmt"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// FilterChoice is a condition on a column of a filter.
type FilterChoice struct {
	Col  int // the sheet's column
	Cond string
	Is   *filter.Column // the choice itself, where Cond is ""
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
	// asked is a question, which puts no filter on the sheet (see Asking).
	asked bool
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
	// HiddenBy says who hides rows where nothing is chosen: by hand, or by the
	// filter on a table beside it.
	HiddenBy string   `json:"hidden_by,omitempty"`
	Notes    []string `json:"notes,omitempty"`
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

// filtering is a change of a filter as both editors see it: they supply the
// workbook and write what plan decides.
type filtering struct {
	wb     *grid.Workbook
	s      *grid.Sheet
	tables []tableNow // the sheet's
	// table finds an Excel table by its name, or says why it cannot.
	table func(name string) (tableNow, error)
	// value is a formula's result where the workbook holds none.
	value func(row, col int) (grid.Cell, bool)
	// cells are a column's; plan has them read once.
	cells func(rows grid.Range, col int) ([]filter.Cell, error)
}

// filterPlan is what a change of a filter does.
type filterPlan struct {
	FilterOptions
	on  filter.On // the filter as it was
	has bool      // there was one
	// want is the filter to be, nil when it goes; anew, that its buttons are put on
	// its range, new or another than it was.
	want *filter.Filter
	anew bool
	// show tells which rows from first on show; none where the rows stay.
	first int
	show  []bool
	notes []string
	off   FilterResult // what to say of one that goes
	was   []grid.Run   // the rows hidden before
}

// Filter sets, changes, clears or removes a filter and hides the rows it does
// not let through, as Excel does.
func (e *Editor) Filter(sheet string, o FilterOptions) (FilterResult, error) {
	defer func() { e.hid = true }()
	var res FilterResult
	if err := e.tablesFresh(); err != nil {
		return res, err
	}
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return res, err
	}
	g := &filtering{wb: e.wb, s: e.wb.Sheet(sheet), tables: e.tablesOn(sheet),
		table: func(name string) (tableNow, error) { t, _, err := e.tableIs(name); return t, err },
		value: func(row, col int) (grid.Cell, bool) {
			v, _, ok := e.Evaluate(sheet, row, col)
			return v, ok
		}}
	p, err := g.plan(o)
	if err != nil {
		return res, err
	}
	if p.want == nil {
		return p.off, e.filterOff(sheet, p)
	}
	if err := e.setFilter(sheet, p); err != nil {
		return res, err
	}
	return p.done(e.wb, e.wb.Sheet(sheet)), nil
}

// done tells the filter as it stands on the sheet after the change.
func (p *filterPlan) done(wb *grid.Workbook, s *grid.Sheet) FilterResult {
	if p.want == nil {
		return p.off
	}
	on, ok := filterOn(wb, s, p.Table)
	res := StateOf(s.Name, on, ok)
	res.Notes = p.notes
	if p.Reapply {
		rows := p.want.Rows()
		res.note("%s", cmp.Or(filter.MovedWords(p.was, s.HiddenRows, rows.R1, rows.R2), "the rows shown met the filter already"))
	}
	return res
}

// plan works out a change of a filter: what is chosen after it, which rows show,
// and what is said of it, or why it is refused.
func (g *filtering) plan(o FilterOptions) (*filterPlan, error) {
	sheet, s := g.s.Name, g.s
	on, has := filterOn(g.wb, s, o.Table)
	if o.asked && has && o.Table == "" && o.Range.R1 > 0 && (o.Range.R1 != on.Ref.R1 || o.Range.C1 != on.Ref.C1 || o.Range.C2 != on.Ref.C2) {
		on, has = filter.On{}, false // a question may be of another range than the filter's
	}
	if g.cells == nil {
		read := map[int][]filter.Cell{}
		g.cells = func(rows grid.Range, col int) ([]filter.Cell, error) {
			var err error
			if read[col] == nil {
				read[col], err = filter.Cells(g.wb, s, rows, col, g.value)
			}
			return read[col], err
		}
	}
	p := &filterPlan{FilterOptions: o, on: on, has: has, was: slices.Clone(s.HiddenRows)}
	var res FilterResult // of which the notes are kept
	if o.Table == "" {
		if has && o.Range.R1 > 0 && o.Range != on.Ref && (o.Range.R1 != on.Ref.R1 || o.Range.C1 != on.Ref.C1 || o.Range.C2 != on.Ref.C2) && !o.Off {
			return nil, &CannotDo{fmt.Sprintf("the sheet's filter is over %s, and a sheet has one (an Excel table has its own): filter that, or take it off first", on.Ref), fmt.Sprintf("sheets filter <file> %s --off", cliSheet(sheet))}
		}
	} else if !has {
		t, err := g.table(o.Table)
		if err != nil {
			return nil, err
		}
		if t.headers == 0 {
			return nil, fmt.Errorf("Excel table %s shows no header row, and its filter is on it", t)
		}
	}
	if !has && (o.Off || o.All || o.Reapply || len(o.Clear) > 0) {
		if o.Table != "" {
			return nil, fmt.Errorf("Excel table %s has no filter", o.Table)
		}
		return nil, fmt.Errorf("sheet %s has no filter", grid.QuoteSheet(sheet))
	}
	if o.Off {
		p.goes(sheet)
		return p, nil
	}
	// What is chosen now, and what will be.
	want := filter.Filter{Ref: on.Filter.RefOr(o.Range)}
	if o.Table != "" && !has {
		t, _ := g.table(o.Table)
		want.Ref = t.ref
		want.Ref.R2 -= t.totals
	}
	if want.Ref.R1 == 0 {
		return nil, fmt.Errorf("sheet %s has no filter: say what to filter by (sheets filter <file> %s 'Column = value')", grid.QuoteSheet(sheet), cliSheet(sheet))
	}
	if has {
		want.Columns = slices.Clone(on.Columns)
		if o.Table == "" && o.Range.R1 > 0 && o.Range.R2 != on.Ref.R2 {
			want.Ref.R2 = o.Range.R2
		}
	}
	if has && o.Table == "" && want.Ref.R2 == on.Ref.R2 && (len(o.Set) > 0 || len(o.Clear) > 0 || o.Reapply || o.asked) {
		if n := g.takeBelow(&want.Ref); n > 0 {
			res.note("the filter takes in the %s below it, as in Excel: it is now over %s", map[bool]string{true: "row", false: countOf(n, "row")}[n == 1], want.Ref)
		}
	}
	if err := checkPivot(s, nil, want.Ref); err != nil {
		return nil, err
	}
	if want.Ref.Rows() < 2 {
		return nil, fmt.Errorf("%s holds a header row alone: a filter needs rows under it", grid.FormatRef(sheet, want.Ref))
	}
	if o.Table == "" {
		if t, ok := g.tableOver(want.Ref); ok {
			return nil, fmt.Errorf("%s overlaps Excel table %s, which has a filter of its own: filter %s", want.Ref, t, t.name)
		}
	}
	for i := range want.Columns {
		if c := &want.Columns[i]; o.All || o.Alone || slices.Contains(o.Clear, want.Ref.C1+c.ID) {
			want.Set(filter.Column{ID: c.ID})
		}
	}
	rows := want.Rows()
	built := map[int]filter.Column{}
	for _, x := range o.Set {
		id := x.Col - want.Ref.C1
		if id < 0 || id >= want.Ref.Cols() {
			return nil, fmt.Errorf("column %s is outside the filter's %s", grid.ColName(x.Col), want.Ref)
		}
		label := filter.Label(g.wb, s, want.Ref.R1, x.Col)
		if x.Is != nil {
			c := *x.Is
			c.ID = id
			want.Set(c)
			continue
		}
		cells, err := g.cells(rows, x.Col)
		if err != nil {
			return nil, fmt.Errorf("%s: %w", label, err)
		}
		c, notes, err := filter.Build(id, x.Cond, cells, g.wb.Date1904)
		if err != nil {
			return nil, fmt.Errorf("%s: %w", label, err)
		}
		if was, twice := built[id]; twice {
			if c, err = filter.Join(was, c); err != nil {
				return nil, fmt.Errorf("%s: %w", label, err)
			}
		}
		built[id] = c
		want.Set(c)
		for _, n := range notes {
			res.note("%s: %s", label, n)
		}
	}
	show, err := filter.Over(g.wb, s, o.Table, &want).JudgeBy(func(col int) ([]filter.Cell, error) { return g.cells(rows, col) })
	if err != nil {
		return nil, err
	}
	if o.Table == "" && want.Active() {
		if row := want.Ref.R2 + 1; !emptyIn(s, grid.Range{R1: row, C1: want.Ref.C1, R2: row, C2: want.Ref.C2}) {
			what := "row"
			if analyze.IsTotal(g.wb, s, row, grid.Range{R1: want.Ref.R1 + 1, C1: want.Ref.C1, R2: row - 1, C2: want.Ref.C2}) || totalRow(s, want.Ref, row) {
				what = "the total in row"
			}
			res.note("%s %d stands right below the filter: Excel takes it in when someone reapplies the filter there; an empty row between them keeps it out", what, row)
		}
	}
	if !has { // a header merged over several columns has one button, on its last
		for i := range want.Columns {
			c := &want.Columns[i]
			if col := want.Ref.C1 + c.ID; slices.ContainsFunc(s.Merges, func(m grid.Range) bool { return m.Contains(want.Ref.R1, col) && m.C2 > col }) {
				c.HideButton()
			}
		}
	}
	// Excel shows every row the filter lets through, one hidden by hand too.
	if has && on.Active() { // rows it no longer reaches show
		for row := rows.R2 + 1; row <= on.Ref.R2; row++ {
			show = append(show, true)
		}
	}
	p.want, p.anew, p.first, p.show, p.notes = &want, !has || on.Ref != want.Ref, rows.R1, show, res.Notes
	return p, nil
}

// goes has the filter go, and every row it was over show.
func (p *filterPlan) goes(sheet string) {
	rows := p.on.Rows()
	p.off = FilterResult{Range: grid.FormatRef(sheet, p.on.Ref), Table: p.on.Table, Rows: rows.Rows(), Shown: rows.Rows()}
	if p.on.Active() {
		p.first, p.show = rows.R1, slices.Repeat([]bool{true}, rows.Rows())
	} else if rows, shown := p.on.Counts(); shown < rows {
		p.off.Shown, p.off.Hidden, p.off.HiddenBy = shown, rows-shown, p.on.HiddenBy()
	}
}

// takeBelow has a filter take in the rows written right below it, as Excel does
// when it is applied again; unlike Excel not a total, which nobody means as a row
// of data. It gives how many.
func (g *filtering) takeBelow(r *grid.Range) int {
	s, n := g.s, 0
	for row := r.R2 + 1; row <= s.Used().R2; row++ {
		if emptyIn(s, grid.Range{R1: row, C1: r.C1, R2: row, C2: r.C2}) || analyze.IsTotal(g.wb, s, row, grid.Range{R1: r.R1 + 1, C1: r.C1, R2: row - 1, C2: r.C2}) || totalRow(s, *r, row) {
			break
		}
		if _, ok := g.tableOver(grid.Range{R1: row, C1: r.C1, R2: row, C2: r.C2}); ok {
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
func (g *filtering) tableOver(r grid.Range) (tableNow, bool) {
	for _, t := range g.tables {
		if !t.ref.Intersect(r).Empty() {
			return t, true
		}
	}
	return tableNow{}, false
}

// setFilter writes a filter: its element, and which rows are hidden.
func (e *Editor) setFilter(sheet string, p *filterPlan) error {
	if err := e.showRows(sheet, p.first, p.show, e.wb.Sheet(sheet)); err != nil {
		return err
	}
	if p.Table != "" {
		return e.tableFilter(p)
	}
	if p.anew {
		r := p.want.Ref
		if err := e.buttons(sheet, &r); err != nil {
			return err
		}
	}
	if e.patches.filters == nil {
		e.patches.filters = map[string]*filter.Filter{}
	}
	e.patches.filters[sheet] = p.want
	e.edits++
	return e.settleEdits()
}

// tableFilter writes the filter of an Excel table into its part.
func (e *Editor) tableFilter(p *filterPlan) error {
	_, i, err := e.tableIs(p.Table)
	if err != nil {
		return err
	}
	t, _, err := e.settle(i)
	if err != nil {
		return err
	}
	t.xml = p.tablePart(t.xml)
	if t.choice = p.want != nil && p.want.Active(); p.want == nil {
		t.filter = false
	}
	e.edits++
	return e.settleEdits()
}

// tablePart is an Excel table's part with its filter as planned.
func (p *filterPlan) tablePart(b []byte) []byte {
	if p.want == nil {
		return filterEl.ReplaceAll(b, nil)
	}
	if !p.has { // buttons a person took off
		b = bytes.Replace(b, []byte("<tableColumns"), []byte(`<autoFilter ref="`+p.want.Ref.String()+`"/><tableColumns`), 1)
	}
	return filterEl.ReplaceAllFunc(b, func(el []byte) []byte { return filterElement(el, p.want) })
}

// turned gives the rows from first on that show and were hidden (came), and those
// the other way (went), where show says which are to. s is the sheet before.
func turned(s *grid.Sheet, first int, show []bool) (came, went []int) {
	for i, yes := range show {
		switch row := first + i; {
		case yes != s.RowHidden(row):
		case yes:
			came = append(came, row)
		default:
			went = append(went, row)
		}
	}
	return came, went
}

// unfolded are those of the rows marked as summing up a folded group whose group
// is no longer folded, as in Excel, once one of its rows, those of came, shows.
// before tells that such a row stands above its group.
func unfolded(marks []int, level func(row int) int, before bool, came []int) (out []int) {
	step := -1
	if before {
		step = 1
	}
	for _, mark := range marks {
		if len(came) == 0 {
			break
		}
		for k := mark + step; k > 0 && level(k) > level(mark); k += step {
			if _, shows := slices.BinarySearch(came, k); shows {
				out = append(out, mark)
				break
			}
		}
	}
	return out
}

// showRows shows the rows from first on, or hides them. was is the sheet with the
// rows hidden now. A folded group one of whose rows comes to show is no longer
// folded.
func (e *Editor) showRows(sheet string, first int, show []bool, was *grid.Sheet) error {
	came, went := turned(was, first, show)
	for i, rows := range [][]int{came, went} {
		for _, row := range rows {
			if err := e.f.SetRowVisible(sheet, row, i == 0); err != nil {
				return err
			}
		}
	}
	e.rowsShown(sheet)
	if len(came) == 0 || len(was.Outline.FoldedRows) == 0 {
		return nil
	}
	before, err := e.summaryBefore(sheet, false)
	if err != nil {
		return err
	}
	l, err := e.linesOf(sheet, false)
	if err != nil {
		return err
	}
	for _, mark := range unfolded(was.Outline.FoldedRows, func(row int) int { return l.get(row).level }, before, came) {
		st := l.get(mark)
		st.folded = false
		if err := l.set(mark, st); err != nil {
			return err
		}
	}
	return nil
}

// viewFilter puts filter buttons on a range for view and scripts, or takes them
// off. A filter in use keeps its choice, over more rows or fewer too; another range
// is refused, as filtering by it is.
func (e *Editor) viewFilter(sheet string, at *grid.Range) error {
	if at != nil {
		if err := e.checkPivot(sheet, *at); err != nil {
			return err
		}
	}
	s := e.wb.Sheet(sheet)
	if s == nil || e.patches.noFilter[sheet] {
		return e.buttons(sheet, at)
	}
	on, has := filterOn(e.wb, s, "")
	if !has || !on.Active() {
		return e.buttons(sheet, at)
	}
	if at == nil {
		_, err := e.Filter(sheet, FilterOptions{Off: true})
		return err
	}
	r := clip(*at, e.used(sheet))
	if r == on.Ref {
		return nil
	}
	res, err := e.Filter(sheet, FilterOptions{Range: r, Reapply: true})
	e.warnings = append(e.warnings, res.Notes...)
	return err
}

// filterElement writes a filter's columns into its element; how its rows were
// sorted stays.
func filterElement(el []byte, f *filter.Filter) []byte {
	g := filterClose.FindSubmatch(el)
	if g == nil {
		return el
	}
	inner := f.XML() + string(sortStateEl.Find(g[2]))
	open := setAttr("<autoFilter"+strings.TrimRight(string(g[1]), " ")+">", "ref", f.Ref.String())
	if inner == "" {
		return []byte(strings.TrimSuffix(open, ">") + "/>")
	}
	return []byte(open + inner + "</autoFilter>")
}

// filterOff takes a filter away.
func (e *Editor) filterOff(sheet string, p *filterPlan) error {
	if len(p.show) > 0 {
		if err := e.showRows(sheet, p.first, p.show, e.wb.Sheet(sheet)); err != nil {
			return err
		}
	}
	e.rowsShown(sheet)
	if p.Table != "" {
		return e.tableFilter(p)
	}
	return errors.Join(e.buttons(sheet, nil), e.settleEdits())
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
	if len(res.Columns) == 0 && res.Hidden > 0 {
		res.HiddenBy = on.HiddenBy()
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
	at := bytes.Index(b, []byte("<sheetData"))
	return append(filterInUse(b[:at:at], "true"), b[at:]...)
}

// filterInUse says in a sheet's part, of which head is what stands before its
// rows, that a filter hides some; yes is how the editor writes that.
func filterInUse(head []byte, yes string) []byte {
	if m := sheetPrOpen.Find(head); m != nil {
		return bytes.Replace(head, m, []byte(setAttr(string(m), "filterMode", yes)), 1)
	}
	return worksheetEl.ReplaceAllFunc(head, func(m []byte) []byte {
		return append(bytes.Clone(m), `<sheetPr filterMode="`+yes+`"></sheetPr>`...)
	})
}

// FilterReaders finds the formulas that work out many cells of which a filter
// hides some: those that count the hidden ones all the same (SUM), and those that
// leave them out (SUBTOTAL, AGGREGATE with an odd option). One that does both
// counts them.
func FilterReaders(wb *grid.Workbook, sheet string, r grid.Range) (count, leave []string) {
	s := wb.Sheet(sheet)
	var tables []formula.Table
	for _, on := range wb.Sheets {
		for _, t := range on.Tables {
			tables = append(tables, formula.Table{Name: t.Name, Sheet: on.Name, Ref: t.Range, Headers: map[bool]int{true: 0, false: 1}[t.Headless], Totals: t.Totals, Columns: t.Columns})
		}
	}
	names := map[string][]grid.DefinedName{} // those that stand for cells, by name
	for _, n := range wb.Names {
		if strings.Contains(n.Ref, "!") && !strings.Contains(n.Ref, "(") {
			low := strings.ToLower(n.Name)
			names[low] = append(names[low], n)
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
			if c.Formula == "" || !strings.Contains(c.Formula, "(") {
				return
			}
			text := c.Formula
			if strings.Contains(text, "[") {
				for _, t := range tables {
					text = formula.TableToCells(text, on.Name, row, col, t)
				}
			}
			for _, n := range namesIn(text, names) {
				text = formula.NameToCells(text, on.Name, n, func(home string) bool {
					ref, ok := wb.Defined(home)(n.Name)
					return ok && strings.TrimPrefix(ref, "=") == strings.TrimPrefix(n.Ref, "=")
				})
			}
			counts, leaves := false, false
			for _, u := range formula.RefCalls(text) {
				if !strings.EqualFold(cmp.Or(u.Sheet, on.Name), sheet) || !hides(u.Range) {
					continue
				}
				switch readsHidden(u) {
				case hiddenCounted:
					counts = true
				case hiddenLeft:
					leaves = true
				}
			}
			at := grid.CellName(row, col)
			if on != s {
				at = grid.FormatRef(on.Name, grid.Range{R1: row, C1: col, R2: row, C2: col})
			}
			switch {
			case counts:
				count = append(count, at)
			case leaves:
				leave = append(leave, at)
			}
		})
	}
	return count, leave
}

// namesIn gives those of names, keyed in lower case, that a formula has a word for,
// each once.
func namesIn(f string, names map[string][]grid.DefinedName) (out []grid.DefinedName) {
	if len(names) == 0 {
		return nil
	}
	seen := map[string]bool{}
	for _, w := range strings.FieldsFunc(f, func(r rune) bool {
		return r < utf8.RuneSelf && !unicode.IsLetter(r) && !unicode.IsDigit(r) && !strings.ContainsRune(`_.\?`, r)
	}) {
		if w = strings.ToLower(w); names[w] != nil && !seen[w] {
			seen[w] = true
			out = append(out, names[w]...)
		}
	}
	return out
}

const (
	hiddenNot     = iota // it reads no values of the rows, or picks some out
	hiddenCounted        // hidden rows with the others
	hiddenLeft           // the rows shown alone
)

// readsHidden tells what the call a reference stands in does with rows a filter
// hides.
func readsHidden(u formula.CalledUse) int {
	for i := len(u.In) - 1; i >= 0; i-- {
		c := u.In[i]
		switch {
		case c.Name == "SUBTOTAL":
			return hiddenLeft // by any of its functions, while a filter is in use
		case c.Name == "AGGREGATE":
			option := ""
			if len(c.Args) > 1 {
				option = strings.TrimSpace(c.Args[1])
			}
			switch n, err := strconv.Atoi(option); {
			case option == "":
				return hiddenCounted // 0
			case err != nil:
				return hiddenNot // worked out: which, it does not say
			case engine.AggregateLeavesHidden(n):
				return hiddenLeft
			}
			return hiddenCounted
		case passesOn[c.Name]:
			continue // what stands around it reads the cells
		case picks[c.Name]:
			return hiddenNot
		case c.Within["SUBTOTAL"] && c.Within["OFFSET"]:
			return hiddenLeft // SUMPRODUCT(SUBTOTAL(103,OFFSET(A2,ROW(A2:A9)-2,0))*B2:B9) weighs each row by whether it shows
		}
		return hiddenCounted
	}
	return hiddenNot // no function: each cell for itself
}

func wordSet(s string) map[string]bool {
	m := map[string]bool{}
	for _, f := range strings.Fields(s) {
		m[f] = true
	}
	return m
}

var (
	// passesOn give cells to the function around them.
	passesOn = wordSet("INDEX OFFSET CHOOSE INDIRECT")
	// picks look one row up, or read where cells are and not what they hold.
	picks = wordSet("ROW ROWS COLUMN COLUMNS AREAS ISREF SHEET SHEETS CELL ADDRESS FORMULATEXT ISFORMULA MATCH XMATCH LOOKUP VLOOKUP HLOOKUP XLOOKUP GETPIVOTDATA HYPERLINK")
)

// rejudge has the rows of a filter stand as its other columns' choices have
// them, when columns from..to of the sheet go, as Excel does. Without do it only
// says whether that can be done.
func (e *Editor) rejudge(sheet, table string, from, to int, do bool) error {
	wb := e.wb
	if !e.fresh() {
		now, err := e.stateNow()
		if err != nil {
			return err
		}
		wb = now
	}
	s := wb.Sheet(sheet)
	if s == nil {
		return nil
	}
	on, ok := filterOn(wb, s, table)
	if !ok {
		return nil
	}
	goes := func(c filter.Column) bool { return on.Ref.C1+c.ID >= from && on.Ref.C1+c.ID <= to }
	left := filter.Filter{Ref: on.Ref}
	went := ""
	for _, c := range on.Columns {
		if !c.Active() {
			continue
		}
		if goes(c) {
			went = on.Label(c.ID)
			continue
		}
		left.Columns = append(left.Columns, c)
	}
	if went == "" {
		return nil
	}
	rows := on.Rows()
	refuse := func(why string) error {
		target := cliSheet(sheet)
		if table != "" {
			target = table
		}
		return &CannotDo{fmt.Sprintf("%s is filtered by column %s and by others, and with that column gone %s: clear the filter first", grid.FormatRef(sheet, on.Ref), went, why), fmt.Sprintf("sheets filter <file> %s --clear", target)}
	}
	for _, c := range left.Columns {
		for row := rows.R1; row <= rows.R2; row++ {
			at := s.At(row, on.Ref.C1+c.ID)
			if at == nil || at.Formula == "" {
				continue
			}
			d := formula.DepsOf(at.Formula)
			if len(d.Tables) > 0 || slices.ContainsFunc(formula.RefUses(at.Formula), func(u formula.RefUse) bool { return u.Range.C1 <= to && u.Range.C2 >= from }) {
				return refuse(grid.CellName(row, on.Ref.C1+c.ID) + ", which decides on its row, may lose what it reads")
			}
		}
	}
	show, err := filter.Over(wb, s, table, &left).Judge(func(row, col int) (grid.Cell, bool) {
		v, _, ok := e.Evaluate(sheet, row, col)
		return v, ok
	})
	if err != nil {
		return refuse(err.Error())
	}
	if !do {
		return nil
	}
	n := 0
	for _, yes := range show {
		if yes {
			n++
		}
	}
	if err := e.showRows(sheet, rows.R1, show, s); err != nil {
		return err
	}
	if table != "" || len(left.Columns) > 0 {
		e.warnings = append(e.warnings, fmt.Sprintf("the filter on column %s went with it, and the rows were judged by the rest again, as in Excel: %d of %s show", went, n, countOf(rows.Rows(), "row")))
	}
	return nil
}

// checkHiddenAmong refuses to delete rows some of which a filter hides: Excel
// leaves those, and deletes the ones shown.
func (e *Editor) checkHiddenAmong(sheet string, from, to int) error {
	wb := e.wb
	if s := wb.Sheet(sheet); from == to || s == nil || !s.Filtered() {
		return nil
	}
	if !e.fresh() {
		now, err := e.stateNow()
		if err != nil {
			return err
		}
		wb = now
	}
	return hiddenAmong(wb, sheet, from, to)
}

func hiddenAmong(wb *grid.Workbook, sheet string, from, to int) error {
	return hiddenAmongNow(wb, sheet, from, to, nil)
}

// A bottom-up deletion can still ask the original sheet which rows are
// hidden. In a refusal, though, the filter must be named as it stands now.
func hiddenAmongNow(wb *grid.Workbook, sheet string, from, to int, now func(grid.Range) (grid.Range, bool)) error {
	s := wb.Sheet(sheet)
	if s == nil {
		return nil
	}
	for _, on := range filter.InUse(wb, s) {
		r := on.Rows()
		if from <= on.Ref.R1 && to >= on.Ref.R1 {
			continue // the filter goes with its header
		}
		var shown, hides []grid.Run
		for row := from; row <= to; row++ {
			if row&255 == 0 {
				work.Poll()
			}
			if row >= r.R1 && row <= r.R2 && s.RowHidden(row) {
				hides = grid.AddRun(hides, row, row)
			} else {
				shown = grid.AddRun(shown, row, row)
			}
		}
		if len(hides) > 0 && len(shown) > 0 {
			if now != nil {
				var ok bool
				if on.Ref, ok = now(on.Ref); !ok {
					return errUpgrade
				}
			}
			target := on.Table
			if target == "" {
				target = cliSheet(sheet)
			}
			return &CannotDo{fmt.Sprintf("the filter over %s hides %s of rows %d:%d, which Excel would leave, deleting only those shown (%s): delete those, or clear the filter first", grid.FormatRef(sheet, on.Ref), shownRuns(hides), from, to, shownRuns(shown)), fmt.Sprintf("sheets filter <file> %s --clear", target)}
		}
	}
	return nil
}

func shownRuns(runs []grid.Run) string {
	var out []string
	for i, r := range runs {
		if i == 5 {
			out = append(out, "…")
			break
		}
		if r.From == r.To {
			out = append(out, fmt.Sprint(r.From))
		} else {
			out = append(out, fmt.Sprintf("%d:%d", r.From, r.To))
		}
	}
	return strings.Join(out, ", ")
}
