package xlsx

import (
	"archive/zip"
	"bytes"
	"cmp"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"github.com/eemax/sheets/internal/grid"
)

// A Sight is what a program needs to draw a workbook's sheets beyond the
// values of their cells: sizes, looks, what is frozen, hidden or merged, and
// what lies on them. It never changes once read.
type Sight struct {
	// The workbook's own font. Column widths count its digits: at 11 points
	// Calibri's are 7 pixels wide, at 96 to the inch.
	Font    string
	Size    float64
	Active  string       // the sheet the workbook opens on
	Accents []string     // the theme's six accent colours, which a chart's series without a colour take in turn
	Sheets  []SheetSight // the worksheets, in order; chart sheets are not among them

	looks   []sightLook
	palette *sightPalette
}

// SheetSight is one sheet of a Sight. Rows and columns count from 1.
type SheetSight struct {
	Name     string
	State    string // visible, hidden, or very hidden (which Excel's menus do not list)
	TabColor string // #RRGGBB, "" for none

	GridLines   bool
	Headings    bool // column letters and row numbers
	Zeros       bool // cells of 0 show it, rather than nothing
	Formulas    bool // cells show their formulas
	RightToLeft bool // column A is on the right
	Zoom        int  // percent
	Freeze      Freeze
	Protected   bool // only cells whose look is Unlocked can be typed into

	// Widths are in digits of the workbook's own font, the cell's margins
	// included, heights in points. These are of what Cols and Rows do not list.
	DefaultWidth, DefaultHeight float64
	RestHidden                  bool // rows not in Rows are hidden
	Cols                        []ColSize
	Rows                        []RowSize
	Outline                     grid.Outline // grouped rows and columns

	Merges       []grid.Range
	Filter       grid.Range // the sheet's own filter; R1 is 0 where it has none
	Tables       []grid.NamedTable
	PlainTables  []string // tables in a style not known here: LookAt leaves it out
	Charts       []ChartSight
	Drawn        []Drawn // pictures, shapes and whatever else lies on the sheet
	Sparklines   []Sparkline
	Notes        []grid.Note
	Links        []grid.Link
	Validations  []ValidationSight
	Conditionals []Conditional

	cells  *Styles
	tables []sightTable
}

// Freeze is how many rows and columns stay in place, from the first.
type Freeze struct{ Rows, Cols int }

// ColSize is a run of columns of one size and look.
type ColSize struct {
	From, To int
	Width    float64
	Hidden   bool
	Style    int // of the cells the file does not have
}

// RowSize is a run of rows of one size and look.
type RowSize struct {
	From, To int
	Height   float64 // 0 where the file gives none: the default, or what the text takes
	Fitted   bool    // Height is what the text took when last shown, and goes with it
	Hidden   bool
	Style    int // of the cells the file does not have; -1 for none, which leaves them their column's
}

// Place is where a thing lies: from a point in one cell to a point in another,
// or, where ToRow is 0, over Width and Height. Distances are pixels, at 96 to
// the inch. Row is 0 for what is not tied to cells: X and Y are then from the
// sheet's corner.
type Place struct {
	Row, Col, X, Y int
	ToRow, ToCol   int
	ToX, ToY       int
	Width, Height  int
}

// ChartSight is a chart. Colours are #RRGGBB, "" for the ones Excel gives by
// itself (Sight.Accents, in turn).
type ChartSight struct {
	Place
	Type        string // column, bar, line, area, pie, scatter, ...; "stacked column"
	Title       string
	Legend      string // where it is: t, b, l, r, tr; "" for none
	ValueFormat string // the number format of the value axis
	Reversed    bool   // categories run from the far end
	CrossesMax  bool   // the value axis stands at the last category
	VisibleOnly bool   // hidden rows and columns are left out
	Series      []SeriesSight
}

// SeriesSight is what one series of a chart plots, as references
// (Sheet!$B$2:$B$9), or as Excel writes values the chart holds itself: "Rate",
// {"Low","High"}, {0.05,0.25}.
type SeriesSight struct {
	Kind                     string // its own type, in a chart of more than one
	Name, Categories, Values string
	Color                    string
	PointColors              []string // by point, the slices of a pie or the bar that stands out: "" for one without
}

// Drawn is a thing on a sheet other than a chart.
type Drawn struct {
	Place
	Kind string // picture, shape, line, group, chart (of a kind not read here), or other
	Name string
	Alt  string // what it shows, in words, where somebody wrote them
	Text string // of a shape
}

// Sparkline is a chart within a cell.
type Sparkline struct {
	Row, Col int
	Kind     string // line, column, or winloss
	Data     string // Sheet1!B2:M2
	Color    string
}

// ValidationSight is what cells accept.
type ValidationSight struct {
	Validation
	Ranges []grid.Range
	Arrow  bool // a list, with an arrow to choose from it
}

// Conditional is a rule that gives cells a look by what they hold.
type Conditional struct {
	Ranges   []grid.Range
	Rule     string // as sheets cond says it: "< 0", "top 10", =$E2="Late", "scale F8696B-63BE7B", "bars 638EC6", "icons 3Arrows"
	Priority int    // 1 comes first
	Stop     bool   // where it holds, those after it do not count
}

// sightTable is a table's style where it lies.
type sightTable struct {
	tableLaid
	accent int
}

// Sights reads what a workbook looks like. It goes through every sheet once,
// for its rows and the format of each cell, and does not read what they hold.
func Sights(data []byte) (*Sight, error) { return sightsOf(data, nil, "", true) }

// sightsOf is Sights, of the sheet named alone unless only is "", with what was
// read of the sheets already. all is false for a sheet still being read: what other
// parts hold that lies on it is left out but for its tables.
func sightsOf(data []byte, read map[string]*sightPart, only string, all bool) (*Sight, error) {
	if bytes.HasPrefix(data, oleMagic) {
		return nil, errCompound
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, fmt.Errorf("not an xlsx file: %w", err)
	}
	p := &pkg{files: map[string]*zip.File{}, now: map[string][]byte{}}
	for _, f := range zr.File {
		p.files[strings.ToLower(f.Name)] = f
	}
	wbPath, relsPath, _, err := p.workbookParts()
	if err != nil {
		return nil, err
	}
	var x struct {
		Views []struct {
			Active int `xml:"activeTab,attr"`
		} `xml:"bookViews>workbookView"`
		Sheets []xSheet `xml:"sheets>sheet"`
	}
	if err := p.decode(wbPath, &x); err != nil {
		return nil, fmt.Errorf("reading workbook: %w", err)
	}
	rels, err := p.rels(relsPath, path.Dir(wbPath))
	if err != nil {
		return nil, fmt.Errorf("reading workbook relationships: %w", err)
	}
	byID := map[string]xRel{}
	var stylesPart, themePart string
	for _, r := range rels {
		byID[r.ID] = r
		switch {
		case strings.HasSuffix(r.Type, "/styles"):
			stylesPart = r.Target
		case strings.HasSuffix(r.Type, "/theme"):
			themePart = r.Target
		}
	}
	s := &Sight{palette: p.sightPalette(themePart, stylesPart)}
	if err := s.readLooks(p, stylesPart); err != nil {
		return nil, err
	}
	for i := 4; i < 10 && i < len(s.palette.scheme); i++ {
		if c := s.palette.scheme[i]; c != "" {
			s.Accents = append(s.Accents, "#"+c)
		}
	}
	var people map[string]string
	for i, xs := range x.Sheets {
		rel, ok := byID[xs.relID()]
		if !ok || !strings.HasSuffix(rel.Type, "/worksheet") {
			continue
		}
		if only != "" && !strings.EqualFold(only, xs.Name) {
			continue
		}
		have := read[xs.Name]
		if have == nil {
			have = p.sightPart(rel.Target)
		}
		sh, err := s.sheet(have)
		if err != nil {
			return nil, fmt.Errorf("reading sheet %q: %w", xs.Name, err)
		}
		sh.Name, sh.State = xs.Name, map[string]string{"hidden": "hidden", "veryHidden": "very hidden"}[xs.State]
		sh.State = cmp.Or(sh.State, "visible")
		if i == 0 && len(x.Views) == 0 || len(x.Views) > 0 && x.Views[0].Active == i {
			s.Active = xs.Name
		}
		parts := p.sheetParts(rel.Target)
		sh.Links = linksOf(sh.links, parts.links)
		if all && (parts.comments != "" || parts.threads != "") {
			if people == nil {
				people = p.people(rels)
			}
			sh.Notes = p.notesOf(parts, people)
		}
		for _, t := range parts.tables {
			sh.table(t)
		}
		if all && parts.drawing != "" {
			s.drawing(p, parts.drawing, &sh.SheetSight)
		}
		s.Sheets = append(s.Sheets, sh.SheetSight)
	}
	return s, nil
}

// Sheet finds a sheet by its name, in capitals or not; nil when there is none.
func (s *Sight) Sheet(name string) *SheetSight {
	for i := range s.Sheets {
		if strings.EqualFold(s.Sheets[i].Name, name) {
			return &s.Sheets[i]
		}
	}
	return nil
}

// Look says what a cell format looks like, by its number. One the workbook
// does not have looks like its first.
func (s *Sight) Look(style int) CellLook { return s.look(style).CellLook }

func (s *Sight) look(style int) *sightLook {
	if style < 0 || style >= len(s.looks) {
		style = 0
	}
	return &s.looks[style]
}

// Styles gives the formats of a sheet's cells; nil for a sheet there is not.
func (s *Sight) Styles(sheet string) *Styles {
	if sh := s.Sheet(sheet); sh != nil {
		return sh.cells
	}
	return nil
}

// LookAt is how a cell looks: its format, with what the style of an Excel
// table gives it under that. What conditional formats give goes over it.
func (s *Sight) LookAt(sheet string, row, col int) CellLook {
	sh := s.Sheet(sheet)
	if sh == nil {
		return s.Look(0)
	}
	own := s.look(sh.cells.At(row, col))
	l := own.CellLook
	for i := range sh.tables {
		t := &sh.tables[i]
		if !t.ref.Contains(row, col) {
			continue
		}
		c := t.at(row, col)
		l.Bold = l.Bold || c.bold
		if !own.inked {
			l.Color = s.themed(c.font, t.accent)
		}
		if !own.filled && c.fill != "" {
			l.Fill = s.themed(c.fill, t.accent)
		}
		// A border of the cell's own, or that the one beside has there, stands
		// in for the table's.
		for _, x := range []struct {
			edge     *Edge
			line     line
			row, col int
			facing   func(*sightLook) Edge
		}{
			{&l.Top, c.top, row - 1, col, func(n *sightLook) Edge { return n.Bottom }},
			{&l.Bottom, c.bottom, row + 1, col, func(n *sightLook) Edge { return n.Top }},
			{&l.Left, c.left, row, col - 1, func(n *sightLook) Edge { return n.Right }},
			{&l.Right, c.right, row, col + 1, func(n *sightLook) Edge { return n.Left }},
		} {
			if x.line.style == 0 || x.edge.Style != "" {
				continue
			}
			if x.row > 0 && x.col > 0 && x.facing(s.look(sh.cells.At(x.row, x.col))).Style != "" {
				continue
			}
			*x.edge = Edge{map[int]string{thin: "thin", medium: "medium", thick: "thick", double: "double"}[x.line.style], s.themed(x.line.color, t.accent)}
		}
	}
	return l
}

func (s *Sight) themed(c themed, accent int) string {
	if c == "" {
		return ""
	}
	n, tint := c.theme(accent)
	return s.palette.color(colorRef{Theme: strconv.Itoa(n), Tint: strconv.FormatFloat(tint, 'g', -1, 64)})
}

// sightRule is a conditional format's rule: Excel's first kind, or that of
// 2010 (in the sheet's extension list).
type sightRule struct {
	ID           string   `xml:"id,attr"`
	Type         string   `xml:"type,attr"`
	Operator     string   `xml:"operator,attr"`
	Rank         string   `xml:"rank,attr"`
	Percent      string   `xml:"percent,attr"`
	Bottom       string   `xml:"bottom,attr"`
	AboveAverage string   `xml:"aboveAverage,attr"`
	Text         string   `xml:"text,attr"`
	TimePeriod   string   `xml:"timePeriod,attr"`
	Stop         string   `xml:"stopIfTrue,attr"`
	Priority     int      `xml:"priority,attr"`
	Formulas     []string `xml:"formula"`
	Formulas2010 []string `xml:"f"`
	Scale        *struct {
		Colors []colorRef `xml:"color"`
	} `xml:"colorScale"`
	Bar *struct {
		Color colorRef `xml:"color"`
		Fill  colorRef `xml:"fillColor"`
	} `xml:"dataBar"`
	Icons *struct {
		Set string `xml:"iconSet,attr"`
	} `xml:"iconSet"`
	Rest []string `xml:"extLst>ext>id"` // the 2010 rule that says more of this one
}

type sightValidation struct {
	Type       string  `xml:"type,attr"`
	Operator   string  `xml:"operator,attr"`
	ErrorStyle *string `xml:"errorStyle,attr"`
	Error      *string `xml:"error,attr"`
	Prompt     *string `xml:"prompt,attr"`
	NoArrow    string  `xml:"showDropDown,attr"` // on, it hides the arrow
	Sqref      string  `xml:"sqref,attr"`
	Sqref2010  string  `xml:"sqref"`
	Formula1   struct {
		Text string `xml:",chardata"`
		F    string `xml:"f"`
	} `xml:"formula1"`
	Formula2 struct {
		Text string `xml:",chardata"`
		F    string `xml:"f"`
	} `xml:"formula2"`
}

// sightOutside is a sheet part without its cells.
type sightOutside struct {
	Tab     colorRef `xml:"sheetPr>tabColor"`
	Outline struct {
		Below string `xml:"summaryBelow,attr"`
		Right string `xml:"summaryRight,attr"`
	} `xml:"sheetPr>outlinePr"`
	Views []struct {
		GridLines   string `xml:"showGridLines,attr"`
		Headings    string `xml:"showRowColHeaders,attr"`
		Zeros       string `xml:"showZeros,attr"`
		Formulas    string `xml:"showFormulas,attr"`
		RightToLeft string `xml:"rightToLeft,attr"`
		Zoom        int    `xml:"zoomScale,attr"`
		TopLeft     string `xml:"topLeftCell,attr"`
		Pane        struct {
			State string  `xml:"state,attr"`
			X     float64 `xml:"xSplit,attr"`
			Y     float64 `xml:"ySplit,attr"`
		} `xml:"pane"`
	} `xml:"sheetViews>sheetView"`
	Format struct {
		Base   *int    `xml:"baseColWidth,attr"`
		Width  float64 `xml:"defaultColWidth,attr"`
		Height float64 `xml:"defaultRowHeight,attr"`
	} `xml:"sheetFormatPr"`
	Cols []struct {
		Min       int      `xml:"min,attr"`
		Max       int      `xml:"max,attr"`
		Width     *float64 `xml:"width,attr"`
		Hidden    string   `xml:"hidden,attr"`
		Style     int      `xml:"style,attr"`
		Level     int      `xml:"outlineLevel,attr"`
		Collapsed string   `xml:"collapsed,attr"`
	} `xml:"cols>col"`
	Protection struct {
		Sheet string `xml:"sheet,attr"`
	} `xml:"sheetProtection"`
	Filter struct {
		Ref string `xml:"ref,attr"`
	} `xml:"autoFilter"`
	Merges []struct {
		Ref string `xml:"ref,attr"`
	} `xml:"mergeCells>mergeCell"`
	Links []struct {
		Ref      string `xml:"ref,attr"`
		ID       string `xml:"id,attr"`
		Location string `xml:"location,attr"`
		Display  string `xml:"display,attr"`
		Tooltip  string `xml:"tooltip,attr"`
	} `xml:"hyperlinks>hyperlink"`
	Conds []struct {
		Sqref string      `xml:"sqref,attr"`
		Rules []sightRule `xml:"cfRule"`
	} `xml:"conditionalFormatting"`
	Conds2010 []struct {
		Sqref string      `xml:"sqref"`
		Rules []sightRule `xml:"cfRule"`
	} `xml:"extLst>ext>conditionalFormattings>conditionalFormatting"`
	Valids     []sightValidation `xml:"dataValidations>dataValidation"`
	Valids2010 []sightValidation `xml:"extLst>ext>dataValidations>dataValidation"`
	Sparks     []struct {
		Type  string   `xml:"type,attr"`
		Color colorRef `xml:"colorSeries"`
		Each  []struct {
			F     string `xml:"f"`
			Sqref string `xml:"sqref"`
		} `xml:"sparklines>sparkline"`
	} `xml:"extLst>ext>sparklineGroups>sparklineGroup"`
}

type readSheet struct {
	SheetSight
	links []rawLink
}

// sightPart reads a sheet's part at once.
func (p *pkg) sightPart(name string) *sightPart {
	b, err := p.readSized(name)
	if err != nil {
		return &sightPart{err: err}
	}
	return readSight(b, true, 0, false, true)
}

// sheet makes of a sheet's part what is to be drawn.
func (s *Sight) sheet(part *sightPart) (*readSheet, error) {
	if part.err != nil {
		return nil, part.err
	}
	cells, head, tail := &part.cells, part.head, part.tail
	var x sightOutside
	if err := xml.NewDecoder(io.MultiReader(bytes.NewReader(head), bytes.NewReader(tail))).Decode(&x); err != nil {
		return nil, err
	}
	off := func(v string) bool { return v != "" && !truthy(v) }
	out := &readSheet{}
	sh := &out.SheetSight
	sh.TabColor = s.palette.color(x.Tab)
	sh.GridLines, sh.Headings, sh.Zeros, sh.Zoom = true, true, true, 100
	if len(x.Views) > 0 {
		v := x.Views[0]
		sh.GridLines, sh.Headings, sh.Zeros = !off(v.GridLines), !off(v.Headings), !off(v.Zeros)
		sh.Formulas, sh.RightToLeft = truthy(v.Formulas), truthy(v.RightToLeft)
		if v.Zoom > 0 {
			sh.Zoom = v.Zoom
		}
		if v.Pane.State == "frozen" || v.Pane.State == "frozenSplit" {
			sh.Freeze = Freeze{int(v.Pane.Y), int(v.Pane.X)}
			// The panes start where the window was scrolled to when they froze.
			if r, c, ok := grid.ParseCell(v.TopLeft); ok {
				if sh.Freeze.Rows > 0 {
					sh.Freeze.Rows += r - 1
				}
				if sh.Freeze.Cols > 0 {
					sh.Freeze.Cols += c - 1
				}
			}
		}
	}
	sh.Protected = truthy(x.Protection.Sheet)
	if sh.DefaultWidth = x.Format.Width; sh.DefaultWidth <= 0 {
		base := 8
		if x.Format.Base != nil {
			base = *x.Format.Base
		}
		// Digits of 7 pixels and 5 of margins, made up to a multiple of 8.
		sh.DefaultWidth = float64((base*7+5+7)/8*8) / 7
	}
	if sh.DefaultHeight = x.Format.Height; sh.DefaultHeight <= 0 {
		sh.DefaultHeight = 15
	}
	sh.RestHidden, sh.Rows, sh.Outline = cells.every, cells.sizes, cells.outline
	sh.Outline.Above, sh.Outline.Left = off(x.Outline.Below), off(x.Outline.Right)
	for _, c := range x.Cols {
		if c.Min < 1 || c.Max < c.Min || c.Min > grid.MaxCols {
			continue
		}
		c.Max = min(c.Max, grid.MaxCols)
		z := ColSize{From: c.Min, To: c.Max, Width: sh.DefaultWidth, Hidden: truthy(c.Hidden), Style: c.Style}
		if c.Width != nil {
			z.Width = *c.Width
			z.Hidden = z.Hidden || z.Width == 0
		}
		if n := len(sh.Cols); n > 0 && sh.Cols[n-1].To == z.From-1 && sh.Cols[n-1] == (ColSize{sh.Cols[n-1].From, sh.Cols[n-1].To, z.Width, z.Hidden, z.Style}) {
			sh.Cols[n-1].To = z.To
		} else {
			sh.Cols = append(sh.Cols, z)
		}
		sh.Outline.Cols = grid.AddLevel(sh.Outline.Cols, c.Min, c.Max, c.Level)
		for n := c.Min; n <= c.Max && truthy(c.Collapsed); n++ {
			sh.Outline.FoldedCols = append(sh.Outline.FoldedCols, n)
		}
	}
	sh.cells = &Styles{rows: cells.rows, kinds: cells.kinds, cols: sh.Cols}

	if r, err := grid.ParseRange(x.Filter.Ref); err == nil {
		sh.Filter = r
	}
	for _, m := range x.Merges {
		if r, err := grid.ParseRange(m.Ref); err == nil {
			sh.Merges = append(sh.Merges, r)
		}
	}
	for _, l := range x.Links {
		out.links = append(out.links, rawLink{ref: l.Ref, relID: l.ID, location: l.Location, tooltip: l.Tooltip, display: l.Display})
	}
	told := map[string]bool{}
	for _, c := range x.Conds {
		for _, r := range c.Rules {
			sh.Conditionals = append(sh.Conditionals, s.conditional(c.Sqref, r))
			for _, id := range r.Rest {
				told[id] = true
			}
		}
	}
	for _, c := range x.Conds2010 {
		for _, r := range c.Rules {
			if r.ID == "" || !told[r.ID] {
				sh.Conditionals = append(sh.Conditionals, s.conditional(c.Sqref, r))
			}
		}
	}
	for _, v := range append(x.Valids, x.Valids2010...) {
		f1, f2 := cmp.Or(v.Formula1.F, v.Formula1.Text), cmp.Or(v.Formula2.F, v.Formula2.Text)
		dv := &excelize.DataValidation{Type: v.Type, Operator: v.Operator, Error: v.Error, ErrorStyle: v.ErrorStyle, Prompt: v.Prompt,
			Sqref: cmp.Or(v.Sqref, strings.TrimSpace(v.Sqref2010)), Formula1: escapeXML(f1), Formula2: escapeXML(f2)}
		if dv.Type == "none" {
			dv.Type = ""
		}
		sh.Validations = append(sh.Validations, ValidationSight{Validation: describeValidations([]*excelize.DataValidation{dv})[0],
			Ranges: sqrefRanges(dv.Sqref), Arrow: v.Type == "list" && !truthy(v.NoArrow)})
	}
	for _, g := range x.Sparks {
		kind := map[string]string{"column": "column", "stacked": "winloss"}[g.Type]
		for _, l := range g.Each {
			if r, err := firstRange(l.Sqref); err == nil {
				sh.Sparklines = append(sh.Sparklines, Sparkline{Row: r.R1, Col: r.C1, Kind: cmp.Or(kind, "line"), Data: l.F, Color: s.palette.color(g.Color)})
			}
		}
	}
	return out, nil
}

func (s *Sight) conditional(sqref string, r sightRule) Conditional {
	c := Conditional{Ranges: sqrefRanges(sqref), Priority: r.Priority, Stop: truthy(r.Stop)}
	fs := r.Formulas
	if len(fs) == 0 {
		fs = r.Formulas2010
	}
	digits := func(c colorRef) string { return strings.TrimPrefix(s.palette.color(c), "#") }
	switch {
	case r.Scale != nil:
		var cs []string
		for _, col := range r.Scale.Colors {
			cs = append(cs, cmp.Or(digits(col), "?"))
		}
		c.Rule = "scale " + strings.Join(cs, "-")
	case r.Bar != nil:
		c.Rule = strings.TrimSpace("bars " + cmp.Or(digits(r.Bar.Color), digits(r.Bar.Fill)))
	case r.Icons != nil:
		c.Rule = "icons " + cmp.Or(r.Icons.Set, "3TrafficLights1")
	default:
		if r.Text == "" && len(fs) > 1 && r.Type != "cellIs" { // the text is a cell's
			r.Text = "=" + fs[1]
		}
		c.Rule = describeRule(r.Type, r.Operator, r.Rank, truthy(r.Percent), truthy(r.Bottom), r.AboveAverage, r.Text, r.TimePeriod, fs)
	}
	return c
}

// table adds a table, and its style where it is one Excel comes with.
func (sh *SheetSight) table(t tablePart) {
	var x struct {
		Filter *struct {
			Columns []struct {
				Choice []struct {
					XMLName xml.Name
				} `xml:",any"`
			} `xml:"filterColumn"`
		} `xml:"autoFilter"`
		Columns []struct {
			Name    string `xml:"name,attr"`
			Formula string `xml:"calculatedColumnFormula"`
		} `xml:"tableColumns>tableColumn"`
		Style struct {
			Name    string `xml:"name,attr"`
			First   string `xml:"showFirstColumn,attr"`
			Last    string `xml:"showLastColumn,attr"`
			Rows    string `xml:"showRowStripes,attr"`
			Columns string `xml:"showColumnStripes,attr"`
		} `xml:"tableStyleInfo"`
	}
	if xml.Unmarshal(t.xml, &x) != nil {
		return
	}
	n := grid.NamedTable{Name: t.name, Range: t.ref, Totals: t.totals, Headless: t.headers == 0, Filter: x.Filter != nil && t.headers > 0, Style: x.Style.Name}
	if x.Filter != nil {
		for _, c := range x.Filter.Columns {
			for _, e := range c.Choice {
				n.Choice = n.Choice || e.XMLName.Local != "extLst"
			}
		}
	}
	calculated := false
	for _, c := range x.Columns {
		n.Columns = append(n.Columns, grid.UnescapedText(c.Name))
		n.Calculated = append(n.Calculated, strings.TrimPrefix(c.Formula, "="))
		calculated = calculated || c.Formula != ""
	}
	if !calculated {
		n.Calculated = nil
	}
	sh.Tables = append(sh.Tables, n)
	if n.Style == "" {
		return
	}
	p, accent, ok := patternOf(n.Style)
	first, last := truthy(x.Style.First), truthy(x.Style.Last)
	if !ok || t.headers == 0 || truthy(x.Style.Columns) || (first || last) && p.noEmph {
		sh.PlainTables = append(sh.PlainTables, n.Name)
		return
	}
	sh.tables = append(sh.tables, sightTable{accent: accent,
		tableLaid: tableLaid{pattern: p, ref: t.ref, headers: t.headers, totals: t.totals, stripes: truthy(x.Style.Rows), first: first, last: last}})
}

// drawing reads what lies on a sheet.
func (s *Sight) drawing(p *pkg, part string, sh *SheetSight) {
	dir := path.Dir(part)
	target := map[string]string{}
	if rels, err := p.rels(path.Join(dir, "_rels", path.Base(part)+".rels"), dir); err == nil {
		for _, r := range rels {
			if strings.HasSuffix(r.Type, "/chart") {
				target[r.ID] = r.Target
			}
		}
	}
	r, err := p.open(part)
	if err != nil {
		return
	}
	defer r.Close()
	const pixel = 9525 // English Metric Units
	px := func(v string) int { n, _ := strconv.Atoi(strings.TrimSpace(v)); return n / pixel }
	dec := xml.NewDecoder(r)
	var (
		at     Place
		thing  Drawn
		inside int // elements open within an anchor; 0 outside one
		charts int
	)
	kinds := map[string]string{"pic": "picture", "sp": "shape", "cxnSp": "line", "grpSp": "group", "graphicFrame": "other", "contentPart": "other"}
	for {
		tok, err := dec.Token()
		if err != nil {
			return // what cannot be read is left out, as elsewhere
		}
		switch t := tok.(type) {
		case xml.StartElement:
			name := t.Name.Local
			if inside == 0 {
				if strings.HasSuffix(name, "Anchor") {
					inside, at, thing, charts = 1, Place{}, Drawn{}, 0
				}
				continue
			}
			if inside == 1 && (name == "from" || name == "to") {
				var m struct {
					Col    int    `xml:"col"`
					Row    int    `xml:"row"`
					ColOff string `xml:"colOff"`
					RowOff string `xml:"rowOff"`
				}
				if dec.DecodeElement(&m, &t) != nil {
					return
				}
				if name == "from" {
					at.Row, at.Col, at.X, at.Y = m.Row+1, m.Col+1, px(m.ColOff), px(m.RowOff)
				} else {
					at.ToRow, at.ToCol, at.ToX, at.ToY = m.Row+1, m.Col+1, px(m.ColOff), px(m.RowOff)
				}
				continue
			}
			if name == "Fallback" { // the same again, for older programs
				if dec.Skip() != nil {
					return
				}
				continue
			}
			inside++
			switch {
			case inside == 2 && name == "ext":
				at.Width, at.Height = px(attr(t, "cx")), px(attr(t, "cy"))
			case inside == 2 && name == "pos":
				at.X, at.Y = px(attr(t, "x")), px(attr(t, "y"))
			case kinds[name] != "" && thing.Kind == "":
				thing.Kind = kinds[name]
			case name == "cNvPr" && thing.Name == "" && thing.Kind != "":
				thing.Name, thing.Alt = attr(t, "name"), attr(t, "descr")
				if truthy(attr(t, "hidden")) {
					thing.Kind = "hidden"
				}
			case name == "p" && thing.Text != "":
				thing.Text += "\n"
			case name == "t":
				var text string
				if dec.DecodeElement(&text, &t) != nil {
					return
				}
				inside--
				thing.Text += text
			case name == "chart" && thing.Kind != "hidden":
				if part, ok := target[attr(t, "id")]; ok {
					sh.Charts = append(sh.Charts, s.chart(p, part))
					sh.Charts[len(sh.Charts)-1].Place = at
					charts++
				} else if thing.Kind == "other" {
					thing.Kind = "chart"
				}
			}
		case xml.EndElement:
			if inside == 0 {
				continue
			}
			if inside--; inside == 0 && thing.Kind != "" && thing.Kind != "hidden" && (charts == 0 || thing.Kind == "group") {
				thing.Place = at
				sh.Drawn = append(sh.Drawn, thing)
			}
		}
	}
}

// chart reads a chart part, its colours as they show.
func (s *Sight) chart(p *pkg, part string) ChartSight {
	if b, err := p.read(part); err == nil {
		p.now[strings.ToLower(strings.TrimPrefix(part, "/"))] = s.palette.ownColors(b)
	}
	c := p.chart(part).Shown()
	out := ChartSight{Type: c.Type, Title: c.Title, Legend: c.Legend, ValueFormat: c.ValueFormat,
		Reversed: c.Reversed, CrossesMax: c.CrossesMax, VisibleOnly: c.VisibleOnly}
	color := func(v string) string { return s.palette.color(colorRef{RGB: v}) }
	for _, x := range c.Series {
		y := SeriesSight{Kind: x.Kind, Name: x.Name, Categories: x.Categories, Values: x.Values, Color: color(x.Color)}
		y.fix(x.Fixed)
		for _, v := range x.PointColors {
			y.PointColors = append(y.PointColors, color(v))
		}
		out.Series = append(out.Series, y)
	}
	return out
}
