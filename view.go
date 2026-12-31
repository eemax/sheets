package sheets

import (
	"cmp"
	"fmt"
	"iter"
	"sort"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// A View is what a program needs to draw a sheet, beyond what its cells hold. It
// is of one version of the workbook, never changes, and is safe for use by
// several goroutines.
//
// Colours are #RRGGBB, "" for the automatic one. Widths of columns are in digits
// of the workbook's own font (Font, at FontSize), the cell's margins included,
// and heights of rows in points, as Excel counts them.
type View struct {
	Sheet    string
	State    string // visible, hidden, or very hidden (which Excel's menus do not list)
	TabColor string

	Font     string
	FontSize float64 // points

	GridLines   bool
	Headings    bool // column letters and row numbers
	Zeros       bool // cells of 0 show it, rather than nothing
	Formulas    bool // cells show their formulas
	RightToLeft bool // column A is on the right
	Zoom        int  // percent
	// FrozenRows and FrozenCols stay in place, counted from the first.
	FrozenRows, FrozenCols int
	Protected              bool // only cells whose look is Unlocked can be typed into
	// ProtectedUnread is only of a View that First gives while the sheet is read: whether
	// it is protected is not known yet, and Protected says nothing.
	ProtectedUnread bool

	// The sizes of what Rows and Cols do not list; RestHidden hides those rows.
	Width, Height float64
	RestHidden    bool
	Rows, Cols    []Lines

	Merged      []Area
	Filter      Area // of the sheet's own filter; Row2 is 0 where it has none
	Tables      []Table
	Charts      []Chart
	Drawings    []Drawing
	Sparklines  []Sparkline
	Notes       []Note
	Links       []Link
	Validations []Validation
	Rules       []Rule // the conditional formats, the first to win first

	// Read is 0. Only First gives a View of a sheet that is still being read: then
	// the last row whose look is known.
	Read int

	w     *Workbook
	sheet *xlsx.Sight
	rest  struct { // once it is read
		once fault.Once
		view *View
	}
	paint struct {
		sync.Mutex
		*xlsx.Painting
		wb *grid.Workbook
	}
}

// Lines are a run of rows, or of columns, alike in size, From to To.
type Lines struct {
	From, To int
	Size     float64 // a width or a height; 0 for a row the file gives none: what its text takes
	Fitted   bool    // of rows: Size is what the text took when last shown
	Hidden   bool
	Level    int  // how deep they are grouped, 0 for not
	Folded   bool // they sum up a group that is folded away
}

// Table is an Excel table.
type Table struct {
	Name    string
	Area    Area
	Header  bool // its first row is one
	Totals  bool // its last row is one
	Filter  bool // the header shows filter buttons
	Columns []string
	Style   string
	// Plain: its style is not one Excel comes with, and Look leaves it out.
	Plain bool
}

// Note is a note on a cell, or a thread of comments.
type Note struct {
	Place  Place
	Author string
	Text   string
	Thread bool
}

// Link is a link on a cell, to an address (URL) or a place in the workbook (To).
type Link struct {
	Place        Place
	URL, To, Tip string
}

// Validation is what cells accept.
type Validation struct {
	Areas  []Area
	Rule   string // as `sheets validate` takes it: "list Yes,No", "whole 1..10"
	Prompt string // shown when the cell is chosen
	Error  string // shown when it refuses
	Warns  bool   // it warns, and lets the value in
	Arrow  bool   // a list, with an arrow to choose from it
}

// Rule is a conditional format.
type Rule struct {
	Area string // the cells, as the file lists them: "A2:F9 H2:H9"
	Says string // what it does, as `sheets cond` takes it
	Stop bool   // where it holds, those after it do not count
}

// Spot is where a thing lies on a sheet: from a point in one cell to a point in
// another, or, where ToRow is 0, over Width and Height. Distances are pixels, 96
// to the inch. Row is 0 for what is tied to no cell: X and Y are then from the
// sheet's corner.
type Spot struct {
	Row, Col, X, Y int
	ToRow, ToCol   int
	ToX, ToY       int
	Width, Height  int
}

// Chart is a chart, with what it plots as references (Costs!$B$2:$B$9).
type Chart struct {
	Spot
	Type        string // column, bar, line, area, pie, scatter, ...; "stacked column"
	Title       string
	Legend      string // where it is: t, b, l, r, tr; "" for none
	ValueFormat string // the number format of the value axis
	Reversed    bool   // categories run from the far end
	CrossesMax  bool   // the value axis stands at the last category
	VisibleOnly bool   // only cells in visible rows and columns are plotted
	Series      []Series
}

// Series is one series of a chart.
type Series struct {
	Kind                     string // its own type, in a chart of several
	Name, Categories, Values string
	Color                    string   // "" for the next of the theme's accents
	PointColors              []string // of its points, by their number: a pie's slices, the bar that stands out; "" for the series' own
}

// Drawing is a picture, a shape or another thing on a sheet that is no chart.
type Drawing struct {
	Spot
	Kind, Name string
	Alt        string // what it shows, in words
	Text       string // of a shape
}

// Sparkline is a chart within a cell.
type Sparkline struct {
	Place Place
	Kind  string // line, column, or winloss
	Data  string
	Color string
}

// Look is how a cell looks.
type Look struct {
	Font         string
	Size         float64 // points
	Bold, Italic bool
	Strike       bool
	Underline    string // single, double, singleAccounting, doubleAccounting; "" for none
	Color        string
	// Fill is the colour behind the cell. Where Pattern is not "", Fill is the
	// colour that pattern (or gradient) comes to from afar.
	Fill, Pattern            string
	Top, Bottom, Left, Right Edge
	DiagonalUp, DiagonalDown Edge
	Align                    string // left, center, right, fill, justify, centerContinuous, distributed; "" by what the cell holds
	VAlign                   string // top, center, justify, distributed; "" for the bottom
	Wrap, Shrink             bool
	Indent                   int  // steps, of three spaces each
	Rotate                   int  // degrees, counter-clockwise: -90 to 90
	Stacked                  bool // letters upright, one below the other
	NumberFormat             string
	Unlocked                 bool // can be typed into on a protected sheet
}

// Edge is a line along a cell: thin, medium, thick, double, hair, dashed,
// dotted, ...; there is none where Style is "".
type Edge struct{ Style, Color string }

// Seen is what a person sees of a cell: its look, with what the conditional
// formats paint over it.
type Seen struct {
	Look
	Own  Look  // without them
	By   []int // the rules that painted, by their place in View.Rules
	Bar  *Bar
	Icon *Icon
	// Unknown are rules that may paint here too, which cannot be worked out:
	// Why says why.
	Unknown []int
	Why     string
}

// Bar is a data bar in a cell, From and To as shares of its width.
type Bar struct {
	From, To float64
	Axis     float64 // where bars begin, when some go the other way; else 0
	Color    string
	Gradient bool
	Alone    bool // the value itself is not shown
}

// Icon is an icon in a cell: the Nth of its Set, from 0 for the lowest.
type Icon struct {
	Set   string
	N     int
	Alone bool // the value itself is not shown
}

// View gives what is needed to draw a sheet. A .csv file looks like nothing: its
// View is that of a new workbook.
func (w *Workbook) View(sheet string) (v *View, err error) {
	defer w.caught(&err)
	if w.state != nil && w.kind == "xlsx" {
		if v, ok, err := w.early(sheet, true); ok {
			return v, err
		}
	}
	wb, err := w.grid()
	if err != nil {
		return nil, err
	}
	sh := wb.Sheet(sheet)
	if sh == nil {
		return nil, w.noSheet(sheet, wb.SheetNames())
	}
	if w.kind != "xlsx" {
		return &View{Sheet: sh.Name, State: "visible", Font: "Calibri", FontSize: 11, GridLines: true, Headings: true, Zeros: true, Zoom: 100, Width: 8.43, Height: 15, w: w}, nil
	}
	s, err := w.state.Sight()
	if err != nil {
		return nil, err
	}
	rules, err := w.state.Rules(sh.Name)
	if err != nil {
		return nil, err
	}
	return w.viewOf(s, sh.Name, rules)
}

func (w *Workbook) noSheet(sheet string, names []string) error {
	return fmt.Errorf("%s has no sheet %s: it has %s", w.name, sheet, strings.Join(names, ", "))
}

func (w *Workbook) viewOf(s *xlsx.Sight, sheet string, rules []xlsx.Rule) (*View, error) {
	x := s.Sheet(sheet)
	if x == nil {
		return nil, fmt.Errorf("%s is a chart sheet, which has no cells", sheet)
	}
	name := x.Name
	v := &View{Sheet: name, State: x.State, TabColor: x.TabColor, Font: s.Font, FontSize: s.Size,
		GridLines: x.GridLines, Headings: x.Headings, Zeros: x.Zeros, Formulas: x.Formulas, RightToLeft: x.RightToLeft, Zoom: x.Zoom,
		FrozenRows: x.Freeze.Rows, FrozenCols: x.Freeze.Cols, Protected: x.Protected,
		Width: x.DefaultWidth, Height: x.DefaultHeight, RestHidden: x.RestHidden, w: w, sheet: s}
	for _, r := range x.Rows {
		v.Rows = append(v.Rows, Lines{From: r.From, To: r.To, Size: r.Height, Fitted: r.Fitted, Hidden: r.Hidden})
	}
	for _, c := range x.Cols {
		v.Cols = append(v.Cols, Lines{From: c.From, To: c.To, Size: c.Width, Hidden: c.Hidden})
	}
	v.Rows = grouped(v.Rows, x.Outline.Rows, x.Outline.FoldedRows, 0)
	v.Cols = grouped(v.Cols, x.Outline.Cols, x.Outline.FoldedCols, x.DefaultWidth)
	area := func(r grid.Range) Area { return areaOf(name, r) }
	for _, m := range x.Merges {
		v.Merged = append(v.Merged, area(m))
	}
	if x.Filter.R1 > 0 {
		v.Filter = area(x.Filter)
	}
	for _, t := range x.Tables {
		out := Table{Name: t.Name, Area: area(t.Range), Header: !t.Headless, Totals: t.Totals > 0, Filter: t.Filter, Columns: t.Columns, Style: t.Style}
		for _, p := range x.PlainTables {
			out.Plain = out.Plain || p == t.Name
		}
		v.Tables = append(v.Tables, out)
	}
	for _, c := range x.Charts {
		out := Chart{Spot: Spot(c.Place), Type: c.Type, Title: c.Title, Legend: c.Legend, ValueFormat: c.ValueFormat,
			Reversed: c.Reversed, CrossesMax: c.CrossesMax, VisibleOnly: c.VisibleOnly}
		n := 0
		for _, d := range c.Series {
			ser := Series(d)
			if ser.Color == "" && len(s.Accents) > 0 {
				ser.Color = s.Accents[n%len(s.Accents)]
			}
			n++
			out.Series = append(out.Series, ser)
		}
		v.Charts = append(v.Charts, out)
	}
	for _, d := range x.Drawn {
		v.Drawings = append(v.Drawings, Drawing{Spot(d.Place), d.Kind, d.Name, d.Alt, d.Text})
	}
	for _, l := range x.Sparklines {
		v.Sparklines = append(v.Sparklines, Sparkline{Place{name, l.Row, l.Col}, l.Kind, l.Data, l.Color})
	}
	for _, n := range x.Notes {
		v.Notes = append(v.Notes, Note{Place{name, n.Row, n.Col}, n.Author, n.Text, n.Thread})
	}
	for _, l := range x.Links {
		v.Links = append(v.Links, Link{Place{name, l.Row, l.Col}, l.URL, l.Location, l.Tooltip})
	}
	for _, d := range x.Validations {
		out := Validation{Rule: d.Rule, Prompt: d.Prompt, Error: d.Error, Warns: d.Warn, Arrow: d.Arrow}
		for _, r := range d.Ranges {
			out.Areas = append(out.Areas, area(r))
		}
		v.Validations = append(v.Validations, out)
	}
	for _, r := range rules {
		v.Rules = append(v.Rules, Rule{r.Range, r.Says, r.Stop})
	}
	return v, nil
}

// grouped lays how lines are grouped over runs of them.
func grouped(runs []Lines, levels []grid.Level, folded []int, size float64) []Lines {
	if len(levels)+len(folded) == 0 {
		return runs
	}
	ends := map[int]bool{} // where a run begins
	for _, r := range runs {
		ends[r.From], ends[r.To+1] = true, true
	}
	for _, l := range levels {
		ends[l.From], ends[l.To+1] = true, true
	}
	isFolded := map[int]bool{}
	for _, n := range folded {
		ends[n], ends[n+1], isFolded[n] = true, true, true
	}
	var at []int
	for n := range ends {
		at = append(at, n)
	}
	sort.Ints(at)
	var out []Lines
	for i := 0; i+1 < len(at); i++ {
		x, listed := Lines{Size: size}, false
		for _, r := range runs[sort.Search(len(runs), func(k int) bool { return runs[k].To >= at[i] }):] {
			if r.From <= at[i] {
				x, listed = r, true
			}
			break
		}
		for _, l := range levels {
			if l.From <= at[i] && at[i] <= l.To {
				x.Level, listed = l.Level, true
			}
		}
		x.Folded = isFolded[at[i]]
		if x.From, x.To = at[i], at[i+1]-1; listed || x.Folded {
			out = append(out, x)
		}
	}
	return out
}

// Look is how a cell looks of itself: its format, and what the style of its
// Excel table gives it.
func (v *View) Look(row, col int) (l Look) {
	defer v.w.met(func() { l = Look{Font: v.Font, Size: v.FontSize, NumberFormat: "General"} })
	if v.sheet == nil {
		return Look{Font: v.Font, Size: v.FontSize, NumberFormat: "General", Unlocked: false}
	}
	if v.Read > 0 && row > v.Read {
		if all := v.whole(); all != nil {
			return all.Look(row, col)
		}
	}
	return lookOf(v.sheet.LookAt(v.Sheet, row, col))
}

func lookOf(l xlsx.CellLook) Look {
	return Look{Font: l.Font, Size: l.Size, Bold: l.Bold, Italic: l.Italic, Strike: l.Strike, Underline: l.Underline,
		Color: l.Color, Fill: l.Fill, Pattern: l.Pattern, Top: Edge(l.Top), Bottom: Edge(l.Bottom), Left: Edge(l.Left), Right: Edge(l.Right),
		DiagonalUp: Edge(l.DiagonalUp), DiagonalDown: Edge(l.DiagonalDown), Align: l.Align, VAlign: l.VAlign, Wrap: l.Wrap, Shrink: l.Shrink,
		Indent: l.Indent, Rotate: l.Rotate, Stacked: l.Stacked, NumberFormat: l.NumberFormat, Unlocked: l.Unlocked}
}

// Reach is the block around all cells that hold something or have a look of
// their own; Row2 is 0 when there is none.
func (v *View) Reach() (a Area) {
	defer v.w.met(func() { a = Area{Sheet: v.Sheet} })
	if v.Read > 0 {
		if all := v.whole(); all != nil {
			return all.Reach()
		}
	}
	out := v.w.Used(v.Sheet)
	if v.sheet == nil {
		return out
	}
	u := areaOf(v.Sheet, v.sheet.Styles(v.Sheet).Used())
	switch {
	case u.Row2 < u.Row1:
		return out
	case out.Row2 == 0:
		return u
	}
	return Area{v.Sheet, min(u.Row1, out.Row1), min(u.Col1, out.Col1), max(u.Row2, out.Row2), max(u.Col2, out.Col2)}
}

// Seen goes through the cells of an area, row by row, with what a person sees of
// each. What rules paint is worked out by sheets' own calculator, for the cells
// asked about: ask for a screenful.
func (v *View) Seen(a Area) iter.Seq2[Place, Seen] {
	return func(yield func(Place, Seen) bool) {
		for row := max(a.Row1, 1); row <= min(a.Row2, MaxRows); row++ {
			line := v.seen(row, max(a.Col1, 1), min(a.Col2, MaxCols))
			for i, s := range line {
				if !yield(Place{v.Sheet, row, max(a.Col1, 1) + i}, s) {
					return
				}
			}
		}
	}
}

func (v *View) seen(row, from, to int) (line []Seen) {
	defer v.w.met(func() { // the cells as they are, and why no more is known
		v.paint.Lock()
		v.paint.Painting, v.paint.wb = nil, nil
		v.paint.Unlock()
		line = nil
		for col := from; col <= to; col++ {
			l := v.Look(row, col)
			line = append(line, Seen{Look: l, Own: l, Why: v.w.Fault().Error()})
		}
	})
	if v.Read > 0 && row > v.Read {
		if all := v.whole(); all != nil {
			return all.seen(row, from, to)
		}
	}
	out := make([]Seen, 0, max(to-from+1, 0))
	for col := from; col <= to; col++ {
		l := v.Look(row, col)
		out = append(out, Seen{Look: l, Own: l})
	}
	if v.Read > 0 {
		for i := range out {
			out[i].Why = notReadYet
		}
	}
	if len(v.Rules) == 0 {
		return out
	}
	v.paint.Lock()
	defer v.paint.Unlock()
	whole := false
	defer func() {
		if !whole { // broken off: its rules begin anew, over the results there are
			v.paint.Painting = nil
		}
	}()
	if v.paint.wb == nil {
		var err error
		if v.paint.wb, err = v.w.state.Grid(); err == nil && v.paint.wb.Resolver != nil {
			v.paint.wb, err = v.w.state.Cells() // results it lacks are worked out in place
		}
		must(err)
		if v.paint.wb == nil {
			return out
		}
	}
	if v.paint.Painting == nil || v.paint.Tired() {
		rules, err := v.w.state.Rules(v.Sheet)
		must(err)
		v.paint.Painting = xlsx.PaintOn(v.paint.wb, rules, v.Sheet)
	}
	for i := range out {
		out[i].painted(v.paint.At(row, from+i), v.paint.Painting)
	}
	whole = true
	return out
}

// painted lays what the rules give a cell over its look.
func (s *Seen) painted(c xlsx.CellPaint, p *xlsx.Painting) {
	by := map[int]bool{}
	for _, i := range c.By {
		if i >= 0 {
			by[i] = true
		}
	}
	color := func(c string) string {
		if c == "" || c == "none" || c == "?" {
			return ""
		}
		return "#" + c
	}
	k := &c.Look
	if k.Fill != "" {
		s.Fill, s.Pattern = color(k.Fill), k.Pattern
	}
	if k.Color != "" {
		s.Color = color(k.Color)
	}
	if k.Bold != nil {
		s.Bold = *k.Bold
	}
	if k.Italic != nil {
		s.Italic = *k.Italic
	}
	if k.Strike != nil {
		s.Strike = *k.Strike
	}
	if k.Under != nil {
		s.Underline = k.Line
	}
	s.NumberFormat = cmp.Or(k.NumFmt, s.NumberFormat)
	for side, e := range map[string]*Edge{"top": &s.Top, "bottom": &s.Bottom, "left": &s.Left, "right": &s.Right} {
		if l, ok := k.Borders[side]; ok {
			*e = Edge{l.Style, color(l.Color)}
		}
	}
	if b := c.Bar; b != nil {
		by[b.Rule] = true
		s.Bar = &Bar{b.From, b.To, b.Axis, color(b.Color), b.Gradient, b.BarOnly}
	}
	if i := c.Icon; i != nil {
		by[i.Rule] = true
		s.Icon = &Icon{i.Set, i.N, i.IconOnly}
	}
	for i := range p.Rules {
		if by[i] {
			s.By = append(s.By, i)
		}
	}
	if s.Unknown = c.Unknown; len(c.Unknown) > 0 {
		s.Why = p.Why(c.Unknown[0])
	}
}
