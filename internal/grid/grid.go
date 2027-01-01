// Package grid is the format-neutral model of a workbook. Readers for a file
// format (xlsx today) produce a Workbook; everything that analyses or
// displays data works on this model only.
package grid

import (
	"errors"
	"fmt"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/work"
)

// Kind is the type of a cell's value.
type Kind uint8

const (
	Empty Kind = iota
	Text
	Number
	Bool
	Error
	Picture
)

func (k Kind) String() string {
	return [...]string{"empty", "text", "number", "bool", "error", "picture"}[k]
}

// Cell is a single cell. Dates and times are numbers carrying a date Format,
// exactly as spreadsheets store them. Fields are ordered to keep the struct
// small: sheets hold millions of these.
type Cell struct {
	Kind Kind
	Bool bool
	// Pending marks a formula whose value is unknown: the file holds no
	// cached result, or the cached result is stale. See Workbook.Value. One without a
	// formula holds something that cannot be told: a date that is none.
	Pending bool
	// Computed marks a formula value calculated by sheets rather than read
	// from the file (or an attempt to, when Pending is still set).
	Computed bool
	// Shared marks a formula stored as part of a filled-down group.
	Shared bool
	// Unprefixed marks a formula stored calling a function added after
	// Excel 2007 without the prefix Excel needs (as openpyxl writes it):
	// Excel shows #NAME? for it, so its value is unknown.
	Unprefixed bool
	Fmt        uint16  // index into Workbook.Formats
	Num        float64 // Number value
	Text       string  // text, error code, or picture digest:description
	Formula    string  // without the leading '='; empty for constants
}

// Room is how many cells to make at a time for the rows of a sheet: what Go hands
// out without a rest. What rows leave of the last is lost while the sheet is held, so
// it is not many.
const Room = 32760 / 48

// IsEmpty reports whether the cell has neither value nor formula.
func (c *Cell) IsEmpty() bool { return c.Kind == Empty && c.Formula == "" && !c.Pending }

// Sheet is one worksheet. Cells are stored in ragged rows: rows[r-1] holds
// columns 1..len(rows[r-1]).
type Sheet struct {
	Name   string
	Hidden bool
	Merges []Range
	// Tables are named tables defined in the file (Excel "Format as
	// Table"), which carry their own style and filter.
	Tables []NamedTable
	// Charts on the sheet.
	Charts []Chart
	// HiddenRows and HiddenCols are the rows and columns hidden in the
	// file (filtered out, or hidden by hand), as sorted runs.
	HiddenRows, HiddenCols []Run
	// FlatRows are those of HiddenRows that are 0 high: no filter shows them.
	FlatRows []Run
	// Outline is how rows and columns are grouped.
	Outline Outline
	// Filter is the range of the sheet's filter, whose first row shows
	// the filter buttons; zero when there is none.
	Filter Range
	// FilterMode and FilterChoice tell that the sheet's filter is in use:
	// the file says it hides rows, or holds what was chosen in it.
	FilterMode, FilterChoice bool
	// FilterXML is that filter's element in the file, "" for buttons alone
	// (see internal/filter).
	FilterXML string
	// Notes and Links are the notes and hyperlinks on cells, by row and
	// column.
	Notes []Note
	Links []Link
	// Spills are the ranges dynamic array formulas fill, each starting at
	// its formula's cell.
	Spills []Range
	// Arrays are the ranges of all array formulas, dynamic ones and those
	// entered with Ctrl+Shift+Enter, each starting at its formula's cell:
	// Excel evaluates them as arrays.
	Arrays []Range
	// WhatIf are the cells what-if data tables fill (Data > What-If
	// Analysis > Data Table): Excel changes none of them alone.
	WhatIf []Range
	Pivots []Pivot
	rows   [][]Cell
	maxCol int
	lent   bool // the list rows is another sheet's too: see Lend
	finds  *finds
}

// Note is a note on a cell: an Excel note, or a comment thread (Excel
// 365's comments), whose replies follow the first comment in Text.
type Note struct {
	Row, Col int
	Author   string
	Text     string
	Thread   bool
}

// Link is a hyperlink on a cell, to a web address or file (URL) or to a
// place in the workbook (Location: Sheet!A1, or a name).
type Link struct {
	Row, Col int
	URL      string
	Location string
	Tooltip  string
	Display  string // label stored on the link, distinct from the cell text
	Span     Range  // nonempty only when the link covers several cells
}

// Run is a run of row or column numbers, From to To inclusive.
type Run struct{ From, To int }

// RowHidden reports whether row r is hidden.
func (s *Sheet) RowHidden(r int) bool { return inRuns(s.HiddenRows, r) }

// RowFlat tells whether row r is hidden by its height alone.
func (s *Sheet) RowFlat(r int) bool { return inRuns(s.FlatRows, r) }

// Filtered reports whether a filter is in use on the sheet, its own or a
// table's.
func (s *Sheet) Filtered() bool {
	for _, t := range s.Tables {
		if t.Choice {
			return true
		}
	}
	return s.FilterInUse()
}

// FilterInUse reports whether the sheet's own filter hides rows.
func (s *Sheet) FilterInUse() bool { return s.FilterMode || s.FilterChoice }

// ColHidden reports whether column c is hidden.
func (s *Sheet) ColHidden(c int) bool { return inRuns(s.HiddenCols, c) }

func inRuns(runs []Run, n int) bool {
	i := sort.Search(len(runs), func(i int) bool { return runs[i].To >= n })
	return i < len(runs) && runs[i].From <= n
}

// AddRun adds n..m to runs read in order, joining it to the last run when
// they touch.
func AddRun(runs []Run, n, m int) []Run {
	if len(runs) > 0 && runs[len(runs)-1].To >= n-1 && runs[len(runs)-1].From <= n {
		runs[len(runs)-1].To = max(runs[len(runs)-1].To, m)
		return runs
	}
	return append(runs, Run{n, m})
}

// Chart is a chart placed on a sheet.
type Chart struct {
	Anchor string `json:"anchor"` // top-left cell
	Type   string `json:"type"`   // column, bar, line, area, pie, scatter, ...; "stacked column"
	Title  string `json:"title,omitempty"`
	// Under is the line under the title, smaller and lighter.
	Under  string        `json:"subtitle,omitempty"`
	Series []ChartSeries `json:"series"`

	// Helpers are series sheets draws over hidden names for the chart's looks
	// (a line's end, the bar that stands out): not data of their own.
	Helpers []ChartSeries `json:"-"`

	// For drawing it.
	To          string `json:"-"` // bottom-right cell, when anchored to two cells
	Width       int    `json:"-"` // pixels, when anchored by size
	Height      int    `json:"-"`
	Legend      string `json:"-"` // legend position (t, b, l, r, tr), "" for none
	ValueFormat string `json:"-"` // number format of the value axis
	Reversed    bool   `json:"-"` // categories run from the far end (maxMin)
	CrossesMax  bool   `json:"-"` // the value axis crosses at the last category
	VisibleOnly bool   `json:"-"` // hidden rows and columns are left out
	// Part is the chart's part in the file, which holds the rest of its look.
	Part string `json:"-"`
	// InAnchor and InTo are how far into its anchor cells the chart starts
	// and ends, in pixels.
	InAnchor [2]int `json:"-"`
	InTo     [2]int `json:"-"`
}

// ChartSeries is the data of one series, as references (Sheet!$B$2:$B$9).
type ChartSeries struct {
	Name       string `json:"name,omitempty"`
	Categories string `json:"categories,omitempty"`
	Values     string `json:"values"`

	Color       string   `json:"-"` // hex RGB, "" when themed
	PointColors []string `json:"-"` // per data point (pie slices, the bar that stands out); "" for none of its own
	Kind        string   `json:"-"` // plot type of this series (in combined charts)
	// Outline marks a line drawn along the edge of an area series of the
	// same data: part of how the area looks, not data of its own.
	Outline bool `json:"-"`
	Index   int  `json:"-"` // its place among the series, however they are drawn
	// Fixed is what the series draws from values of its own, without cells.
	Fixed FixedSeries `json:"-"`
}

// FixedSeries are values written into a chart, in the place of references.
type FixedSeries struct {
	Name       string
	Categories []string
	Values     []float64 // NaN for none
}

// None tells that a series has no values of its own.
func (f FixedSeries) None() bool { return f.Name == "" && f.Categories == nil && f.Values == nil }

// Shown returns the chart as described to a reader: without the outline
// series, which only draw an area's edge.
func (c Chart) Shown() Chart {
	var series []ChartSeries
	for _, s := range c.Series {
		if !s.Outline {
			series = append(series, s)
		}
	}
	c.Series = series
	return c
}

// NamedTable is a table object stored in the file.
type NamedTable struct {
	Name   string
	Range  Range
	Totals int // totals rows at the bottom of Range
	// Headless is a table without a header row.
	Headless bool
	Filter   bool // its header row shows filter buttons
	Choice   bool // something is chosen in them, which hides rows
	// FilterXML is the filter's element in the file, "" for buttons alone.
	FilterXML string
	Columns   []string // column names, left to right
	// Calculated holds, per column, the formula Excel fills into its new
	// rows (a calculated column); "" for columns without one.
	Calculated []string
	Style      string // its table style, "" for none
}

// TableAt returns the named table overlapping r, if any.
func (s *Sheet) TableAt(r Range) *NamedTable {
	for i := range s.Tables {
		if !s.Tables[i].Range.Intersect(r).Empty() {
			return &s.Tables[i]
		}
	}
	return nil
}

// NewSheet returns an empty sheet.
func NewSheet(name string) *Sheet { return &Sheet{Name: name, finds: &finds{}} }

// Clone copies a sheet with its cells, so that setting cells of one leaves
// the other.
func (s *Sheet) Clone() *Sheet {
	c := *s
	c.finds = &finds{}
	c.rows, c.lent = make([][]Cell, len(s.rows)), false
	for i, r := range s.rows {
		c.rows[i] = append([]Cell(nil), r...)
	}
	return &c
}

// CloneRows copies a sheet with the cells of rows from..to, so that setting
// those of one leaves the other; it shares the rest.
func (s *Sheet) CloneRows(from, to int) *Sheet {
	c := *s
	c.rows, c.lent = append([][]Cell(nil), s.rows...), false
	for i := max(from, 1); i <= min(to, len(c.rows)); i++ {
		c.rows[i-1] = append([]Cell(nil), c.rows[i-1]...)
	}
	return &c
}

// ShareRows has the rows of wb that are the same as in o be o's, so that the two hold them
// once. The sheets are told by their names.
func (wb *Workbook) ShareRows(o *Workbook) {
	n := min(len(wb.Formats), len(o.Formats))
	if !slices.Equal(wb.Formats[:n], o.Formats[:n]) {
		return // a cell's Fmt says something else there
	}
	for _, s := range wb.Sheets {
		was := o.Sheet(s.Name)
		if was == nil || was == s {
			continue
		}
		for i := range min(len(s.rows), len(was.rows)) {
			if len(s.rows[i]) > 0 && !s.SharesRow(was, i+1) && slices.Equal(s.rows[i], was.rows[i]) {
				s.OwnList()
				s.rows[i] = was.rows[i]
			}
		}
	}
}

// Set stores a cell, growing the sheet as needed.
func (s *Sheet) Set(row, col int, c Cell) {
	s.OwnList()
	for len(s.rows) < row {
		s.rows = append(s.rows, nil)
	}
	r := s.rows[row-1]
	if len(r) < col {
		if cap(r) >= col {
			r = r[:col]
		} else {
			nr := make([]Cell, col, max(col, 2*cap(r)))
			copy(nr, r)
			r = nr
		}
		s.rows[row-1] = r
	}
	r[col-1] = c
	s.maxCol = max(s.maxCol, col)
}

// Take adds what was read of the rows of a sheet that follow s's: row 1 of o
// is the one after base.
func (s *Sheet) Take(o *Sheet, base int) {
	s.OwnList()
	for i, r := range o.rows {
		row := base + i + 1
		if r == nil {
			continue
		}
		for len(s.rows) < row {
			s.rows = append(s.rows, nil)
		}
		if s.rows[row-1] == nil {
			s.rows[row-1] = r
			continue
		}
		for c := range r {
			if !r[c].IsEmpty() {
				s.Set(row, c+1, r[c])
			}
		}
	}
	s.maxCol = max(s.maxCol, o.maxCol)
	for _, x := range o.HiddenRows {
		s.HiddenRows = AddRun(s.HiddenRows, x.From, x.To)
	}
	for _, x := range o.FlatRows {
		s.FlatRows = AddRun(s.FlatRows, x.From, x.To)
	}
	for _, l := range o.Outline.Rows {
		s.Outline.Rows = AddLevel(s.Outline.Rows, l.From, l.To, l.Level)
	}
	s.Outline.FoldedRows = append(s.Outline.FoldedRows, o.Outline.FoldedRows...)
	s.Merges, s.Arrays, s.WhatIf = append(s.Merges, o.Merges...), append(s.Arrays, o.Arrays...), append(s.WhatIf, o.WhatIf...)
	if s.Filter.R1 == 0 {
		s.Filter = o.Filter
	}
	if s.FilterXML == "" {
		s.FilterXML = o.FilterXML
	}
	s.FilterMode, s.FilterChoice = s.FilterMode || o.FilterMode, s.FilterChoice || o.FilterChoice
}

// Unshare has the sheet hold its formulas' rows alone: others may go on reading those
// they were given.
func (s *Sheet) Unshare() {
	s.rows, s.lent = slices.Clone(s.rows), false
	for r, cells := range s.rows {
		if slices.ContainsFunc(cells, func(c Cell) bool { return c.Formula != "" }) {
			s.rows[r] = slices.Clone(cells)
		}
	}
}

// Doubt marks the formulas a file's results do not hold for as pending, and
// tells whether there are any.
func (s *Sheet) Doubt(old func(row, col int) bool) (any bool) {
	for r, cells := range s.rows {
		for c := range cells {
			if cells[c].Formula != "" && old(r+1, c+1) {
				cells[c].Pending, any = true, true
			}
		}
	}
	return any
}

// SetRow stores a whole row, from column A on, in place of what it held. The
// sheet keeps the slice.
func (s *Sheet) SetRow(row int, cells []Cell) {
	s.OwnList()
	for len(s.rows) < row {
		s.rows = append(s.rows, nil)
	}
	s.rows[row-1] = cells
	s.maxCol = max(s.maxCol, len(cells))
}

// Row gives the cells of a row as the sheet stores them, from column A on.
func (s *Sheet) Row(row int) []Cell {
	if row < 1 || row > len(s.rows) {
		return nil
	}
	return s.rows[row-1]
}

// At returns a pointer to the cell, or nil when it lies outside the stored
// area (which means it is empty).
func (s *Sheet) At(row, col int) *Cell {
	if row < 1 || row > len(s.rows) || col < 1 {
		return nil
	}
	r := s.rows[row-1]
	if col > len(r) {
		return nil
	}
	return &r[col-1]
}

// Get returns the cell value, the zero Cell when empty.
func (s *Sheet) Get(row, col int) Cell {
	if c := s.At(row, col); c != nil {
		return *c
	}
	return Cell{}
}

// RowLen returns the number of stored columns in a row.
func (s *Sheet) RowLen(row int) int {
	if row < 1 || row > len(s.rows) {
		return 0
	}
	return len(s.rows[row-1])
}

// Beside gives the first and the last column out to which the rows of r hold
// nothing but in r: 1 and MaxCols where they hold nothing else at all.
func (s *Sheet) Beside(r Range) (first, last int) {
	first, last = 1, MaxCols
	for row := r.R1; row <= min(r.R2, s.Rows()); row++ {
		for c := min(r.C1-1, s.RowLen(row)); c >= first; c-- {
			if x := s.At(row, c); x != nil && !x.IsEmpty() {
				first = c + 1
			}
		}
		for c := r.C2 + 1; c <= min(last, s.RowLen(row)); c++ {
			if x := s.At(row, c); x != nil && !x.IsEmpty() {
				last = c - 1
			}
		}
	}
	return first, last
}

// Held gives the cells beside r, in its rows, that hold something: runs down a
// column, {column, first row, last row}, by columns and then by rows.
func (s *Sheet) Held(r Range) (out [][3]int) {
	var runs [][3]int
	open := map[int]int{} // the run each column is in, by its number in runs
	for row := r.R1; row <= min(r.R2, s.Rows()); row++ {
		for c := 1; c <= s.RowLen(row); c++ {
			if c == r.C1 {
				c = r.C2
				continue
			}
			if x := s.At(row, c); x == nil || x.IsEmpty() {
				continue
			}
			if i, ok := open[c]; ok && runs[i][2] == row-1 {
				runs[i][2] = row
				continue
			}
			open[c] = len(runs)
			runs = append(runs, [3]int{c, row, row})
		}
	}
	slices.SortFunc(runs, func(a, b [3]int) int { return slices.Compare(a[:], b[:]) })
	return runs
}

// Used returns the bounding box of all non-empty cells.
func (s *Sheet) Used() Range {
	used := Range{R1: 1, C1: 1}
	minCol := 0
	for r, row := range s.rows {
		first, last := 0, len(row)-1
		for first <= last && row[first].IsEmpty() {
			first++
		}
		if first > last {
			continue
		}
		for row[last].IsEmpty() {
			last--
		}
		if used.R2 == 0 {
			used.R1, minCol = r+1, first+1
		}
		used.R2, used.C2, minCol = r+1, max(used.C2, last+1), min(minCol, first+1)
	}
	if used.R2 == 0 {
		return Range{1, 1, 0, 0}
	}
	used.C1 = minCol
	return used
}

// Formulas are the places of the formulas, row by row. work does a job of so many rows
// in parts, side by side if it will.
func (s *Sheet) Formulas(work func(n int, part func(from, to int))) [][2]int {
	const lot = 512
	found := make([][][2]int, (len(s.rows)+lot-1)/lot)
	work(len(found), func(from, to int) {
		for i := from; i < to; i++ {
			for r := i * lot; r < min((i+1)*lot, len(s.rows)); r++ {
				for c := range s.rows[r] {
					if s.rows[r][c].Formula != "" {
						found[i] = append(found[i], [2]int{r + 1, c + 1})
					}
				}
			}
		}
	})
	return slices.Concat(found...)
}

// Each calls fn for every non-empty cell inside r in row-major order.
func (s *Sheet) Each(r Range, fn func(row, col int, c *Cell)) {
	for row := max(r.R1, 1); row <= min(r.R2, len(s.rows)); row++ {
		if row&255 == 0 {
			work.Poll()
		}
		cells := s.rows[row-1]
		for col := max(r.C1, 1); col <= min(r.C2, len(cells)); col++ {
			if c := &cells[col-1]; !c.IsEmpty() {
				fn(row, col, c)
			}
		}
	}
}

// DefinedName is a named range or constant.
type DefinedName struct {
	Name  string
	Ref   string
	Scope string // sheet name for sheet-local names, empty for global
}

// Defined gives a function that tells what a name stands for as seen from a
// sheet, without its =: the sheet's own before the workbook's.
func (wb *Workbook) Defined(sheet string) func(name string) (string, bool) {
	return func(name string) (string, bool) {
		text, found, sheet := "", false, sheet
		if i := strings.LastIndex(name, "!"); i >= 0 {
			sheet, name = name[:i], name[i+1:] // Rates!Tax
		}
		for _, n := range wb.Names {
			if !strings.EqualFold(n.Name, name) {
				continue
			}
			own := n.Scope != "" && strings.EqualFold(n.Scope, sheet)
			if own || !found && n.Scope == "" {
				text, found = strings.TrimPrefix(n.Ref, "="), true
			}
			if own {
				break
			}
		}
		return text, found
	}
}

// Workbook is a whole file.
type Workbook struct {
	Path        string
	Format      string // file format, e.g. "xlsx"
	Size        int64  // bytes on disk
	Sheets      []*Sheet
	ChartSheets []string // tabs with a chart but no cells
	Names       []DefinedName
	Formats     []Format // indexed by Cell.Fmt; Formats[0] is General
	Date1904    bool
	// Calculation settings that change how Excel gets a result.
	PrecisionAsDisplayed, Iterate bool
	// Styled counts the entries of styling sheets recorded (sheets style
	// --list), kept as hidden names that Names leaves out.
	Styled int
	// Respelled: a sheet's part is valid XML, and written otherwise than Excel writes it:
	// comments among its rows, values in single quotes, a blank in an end tag, a row or a
	// cell without its number. Or a table's part is, or the one that lists the sheets and
	// the names.
	Respelled bool
	// Torn are the sheets whose rows are not well formed (one that does not end, a cell in
	// none). They are read as far as they go; an edit of the sheet is refused.
	Torn       []string
	EditLimit  string   // layout can be read but cannot be edited safely
	PartDamage []string // what failed validation in the package
	// Told is what its reading found wrong with the file, for people: a quote that is never
	// closed, text that is not there.
	Told []string
	// OpenQuote is the line of a CSV file on which a quote opens that is never closed, else 0:
	// the rest of the file is one value here. It is read, and nothing is made of it.
	OpenQuote int
	// CSV gives the file's spelling before its fields were read as values.
	// Nil for a workbook that did not come from delimited text.
	CSV interface {
		Spelling(row, col int) (raw, field string, ok bool)
		DecimalComma() bool
	}
	// Resolver computes values of Pending formula cells. Nil when the
	// format cannot evaluate formulas.
	Resolver Resolver
	// Late tells that what has no result here had no time to be worked out before, and
	// is not tried again: Resolver says it is unknown at once.
	Late bool
	// Linked gives the values the file keeps of the workbooks its formulas
	// link to; nil when it links to none.
	Linked Linked
	// resolved are the results the file held for cells Value worked out,
	// where it held one (see AsRead).
	resolved map[cellAt]Cell
	// OnUnknown observes failed requests for a value, including those a
	// script makes indirectly, e.g. to identify a table's header.
	OnUnknown func(sheet string, row, col int)
}

// RuleFormula is a formula of a conditional format or a validation.
type RuleFormula struct {
	Sheet, Where  string // the rule's cells, as the file lists them: "A2:A9 C2"
	Kind, Formula string
}

// cellAt is a cell of a sheet as read.
type cellAt struct {
	s        *Sheet
	row, col int
}

// Linked are the values a file keeps of other workbooks. book is the number
// formulas give one: 1 for [1]Sheet!A1.
type Linked interface {
	// ExternalCell gives the value kept of a cell; kept is false when there
	// is none.
	ExternalCell(book int, sheet string, row, col int) (c Cell, kept bool)
	// ExternalExtent bounds the cells kept of a sheet; ok is false when the
	// linked workbook is not known, or has no such sheet.
	ExternalExtent(book int, sheet string) (rows, cols int, ok bool)
}

// Resolver evaluates formulas.
type Resolver interface {
	Resolve(sheet string, row, col int) (Cell, error)
}

// Sheet finds a sheet by name, case-insensitively.
func (w *Workbook) Sheet(name string) *Sheet {
	for _, s := range w.Sheets {
		if s.Name == name {
			return s
		}
	}
	for _, s := range w.Sheets {
		if strings.EqualFold(s.Name, name) {
			return s
		}
	}
	return nil
}

// ChartSheet reports whether name is the tab of a chart alone.
func (w *Workbook) ChartSheet(name string) bool {
	return slices.ContainsFunc(w.ChartSheets, func(n string) bool { return strings.EqualFold(n, name) })
}

// HasSheet includes chart tabs: their names are taken, even ones like A1
// that would otherwise be read as a cell address.
func (w *Workbook) HasSheet(name string) bool { return w.Sheet(name) != nil || w.ChartSheet(name) }

// NoWorksheet explains why a worksheet could not be found.
func (w *Workbook) NoWorksheet(name string) error {
	if w.ChartSheet(name) {
		return fmt.Errorf("%q is a chart sheet, not a worksheet; choose a worksheet (%s) or use Excel", name, strings.Join(w.SheetNames(), ", "))
	}
	return fmt.Errorf("sheet %q not found (sheets: %s)", name, strings.Join(w.SheetNames(), ", "))
}

// SheetNames lists worksheet names in workbook order.
func (w *Workbook) SheetNames() []string {
	names := make([]string, len(w.Sheets))
	for i, s := range w.Sheets {
		names[i] = s.Name
	}
	return names
}

// FirstVisible returns the first sheet that is not hidden.
func (w *Workbook) FirstVisible() *Sheet {
	for _, s := range w.Sheets {
		if !s.Hidden {
			return s
		}
	}
	if len(w.Sheets) > 0 {
		return w.Sheets[0]
	}
	return nil
}

// FormatOf returns the number format of a cell.
func (w *Workbook) FormatOf(c *Cell) Format {
	if int(c.Fmt) < len(w.Formats) {
		return w.Formats[c.Fmt]
	}
	return Format{}
}

// ErrLater is what a Resolver gives where there was no time for a result, which there may be
// for who asks next.
var ErrLater = errors.New("not evaluated yet")

// Value returns the cell with its formula value resolved when needed. The
// cell in the sheet is updated so each formula is evaluated at most once.
// A formula the resolver cannot evaluate stays Pending (shown as "?"), and one it has not
// come to (ErrLater, or a panic) is evaluated when it is asked for again.
func (w *Workbook) Value(s *Sheet, row, col int) *Cell {
	c := s.At(row, col)
	if c == nil || !c.Pending {
		return c
	}
	if c.Computed || w.Resolver == nil {
		if w.OnUnknown != nil {
			w.OnUnknown(s.Name, row, col)
		}
		return c
	}
	c.Computed = true // attempted, whatever the outcome
	tried := false
	defer func() {
		if !tried {
			c.Computed = false
		}
	}()
	v, err := w.Resolver.Resolve(s.Name, row, col)
	tried = err != ErrLater
	if err != nil {
		if w.OnUnknown != nil {
			w.OnUnknown(s.Name, row, col)
		}
		return c
	}
	if c.Kind != Empty {
		if w.resolved == nil {
			w.resolved = map[cellAt]Cell{}
		}
		w.resolved[cellAt{s, row, col}] = Cell{Kind: c.Kind, Text: c.Text, Num: c.Num, Bool: c.Bool}
	}
	c.Pending = false
	c.Kind, c.Text, c.Num, c.Bool = v.Kind, v.Text, v.Num, v.Bool
	return c
}

// Copy copies a workbook with its cells: changing one leaves the other. The
// resolver is left out, as it works on the workbook it was made for.
func (w *Workbook) Copy() *Workbook {
	c := *w
	c.Sheets = make([]*Sheet, len(w.Sheets))
	for i, s := range w.Sheets {
		c.Sheets[i] = s.Clone()
		c.Sheets[i].ownLists()
	}
	c.Names, c.Formats = slices.Clone(w.Names), slices.Clone(w.Formats)
	c.Resolver, c.resolved, c.OnUnknown = nil, nil, nil
	return &c
}

// ownLists gives a sheet copied its own lists of what it has beside cells.
func (s *Sheet) ownLists() {
	s.Merges, s.HiddenRows, s.HiddenCols = slices.Clone(s.Merges), slices.Clone(s.HiddenRows), slices.Clone(s.HiddenCols)
	s.FlatRows = slices.Clone(s.FlatRows)
	s.Notes, s.Links = slices.Clone(s.Notes), slices.Clone(s.Links)
	s.Spills, s.Arrays, s.WhatIf = slices.Clone(s.Spills), slices.Clone(s.Arrays), slices.Clone(s.WhatIf)
	s.Pivots = slices.Clone(s.Pivots)
	for i := range s.Pivots {
		s.Pivots[i].Sources = slices.Clone(s.Pivots[i].Sources)
	}
	s.Tables, s.Charts = slices.Clone(s.Tables), slices.Clone(s.Charts)
	for i := range s.Tables {
		s.Tables[i].Columns, s.Tables[i].Calculated = slices.Clone(s.Tables[i].Columns), slices.Clone(s.Tables[i].Calculated)
	}
	for i := range s.Charts {
		s.Charts[i].Series = slices.Clone(s.Charts[i].Series)
	}
	o := &s.Outline
	o.Rows, o.Cols, o.FoldedRows, o.FoldedCols = slices.Clone(o.Rows), slices.Clone(o.Cols), slices.Clone(o.FoldedRows), slices.Clone(o.FoldedCols)
}

// With gives a sheet with some cells replaced (an empty one: cleared). The
// rows without one are shared with s, which stays as it is.
func (s *Sheet) With(cells map[[2]int]Cell) *Sheet {
	c := *s
	c.rows, c.lent = append(make([][]Cell, 0, len(s.rows)), s.rows...), false
	own := map[int]bool{}
	for pos, v := range cells {
		if i := pos[0] - 1; i < len(c.rows) && !own[i] {
			c.rows[i] = append([]Cell(nil), c.rows[i]...)
		}
		own[pos[0]-1] = true
		if pos[0] > len(c.rows) || pos[1] > len(c.rows[pos[0]-1]) {
			if v.IsEmpty() {
				continue
			}
		}
		c.Set(pos[0], pos[1], v)
	}
	return &c
}

// SharesRow tells whether a row's cells are those of another sheet, not only
// alike: a sheet made by With shares the rows it left alone.
func (s *Sheet) SharesRow(o *Sheet, row int) bool {
	n := s.RowLen(row)
	return n == o.RowLen(row) && (n == 0 || &s.rows[row-1][0] == &o.rows[row-1][0])
}

// RowPending tells whether a formula of a row has no result, or one out of date: each
// workbook works it out for itself, so one that shares the row may show another.
func (s *Sheet) RowPending(row int) bool {
	if row < 1 || row > len(s.rows) {
		return false
	}
	for i := range s.rows[row-1] {
		if s.rows[row-1][i].Pending {
			return true
		}
	}
	return false
}

// Rows is how many rows the sheet holds cells for, from the first.
func (s *Sheet) Rows() int { return len(s.rows) }

// AsRead is cell c of a sheet as the file holds it. A formula whose value
// Value worked out is Pending again, with the result the file held, if any:
// an editor that took the value for a stored one would never store it, and
// what a command happened to look at would decide what it saves.
func (w *Workbook) AsRead(s *Sheet, row, col int, c *Cell) Cell {
	out := *c
	if out.Computed && !out.Pending && out.Formula != "" {
		was := w.resolved[cellAt{s, row, col}]
		out.Kind, out.Text, out.Num, out.Bool = was.Kind, was.Text, was.Num, was.Bool
		out.Pending, out.Computed = true, false
	}
	return out
}

// ResolveRange resolves all pending formulas in a range.
func (w *Workbook) ResolveRange(s *Sheet, r Range) {
	if w.Resolver == nil {
		return
	}
	s.Each(r, func(row, col int, c *Cell) {
		if c.Pending {
			w.Value(s, row, col)
		}
	})
}
