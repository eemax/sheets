package xlsx

import (
	"bytes"
	"cmp"
	"encoding/xml"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// The conditional formats of a sheet as the file holds them, with the look
// each gives, for working out what they paint (see paint.go).

// A Rule is one rule of a conditional format.
type Rule struct {
	Range    string // the cells, as the file lists them: "A2:F9 H2:H9"
	Says     string // what it does, as sheets cond says it
	Type     string // cellIs, expression, colorScale, dataBar, ...
	Op       string // of a cellIs rule: lessThan, between, ...
	Formulas []string
	Priority int  // the lowest wins
	Stop     bool // the rules after it are not looked at where it holds
	Pivot    bool // a PivotTable's own, laid again when it is refreshed
	Banding  bool // fmt's banded rows

	Rank            int // of top10
	Percent, Bottom bool
	Below, OrEqual  bool // of aboveAverage

	Look  RuleLook
	Scale []Stop // of a colour scale, with their colours
	Bar   *Bar
	Icons *Icons

	cells []grid.Range
	why   string // why it cannot be worked out, for all its cells
}

// A RuleLook is what a rule sets of a cell's look; what is empty or nil it
// leaves as it is.
type RuleLook struct {
	Fill    string // six digits (what a pattern or gradient comes to from afar); "none" where it takes the fill away; "?" where the file does not tell
	Pattern string // the fill's pattern, where it is not solid; "gradient" for one
	Color   string // of the text
	Bold    *bool
	Italic  *bool
	Under   *bool
	Line    string // the underline where Under is set: single, double, ...
	Strike  *bool
	NumFmt  string
	Borders map[string]RuleLine // by side: left, right, top, bottom
}

// A RuleLine is a border a rule draws, as the file names its style.
type RuleLine struct{ Style, Color string }

// A Stop is where a colour of a scale, an end of a bar or an icon begins.
type Stop struct {
	Type  string // min, max, num, percent, percentile, formula, autoMin, autoMax
	Val   string
	Above bool   // it begins above the value, not at it
	Color string // of a scale
}

// A Bar is a data bar's look.
type Bar struct {
	Low, High      Stop
	Color          string
	Negative       string // the colour below zero
	Gradient       bool
	MinLen, MaxLen float64 // shares of the cell's width
	BarOnly        bool    // the value itself is not shown
	axis           bool    // bars below zero go the other way (Excel 2010's)
}

// Icons are an icon set's.
type Icons struct {
	Set      string // 3Arrows, 5Rating, ...
	At       []Stop
	Reverse  bool
	IconOnly bool
}

type xPaintStop struct {
	Type string `xml:"type,attr"`
	Val  string `xml:"val,attr"`
	Gte  string `xml:"gte,attr"`
	F    string `xml:"f"`
}

func (s xPaintStop) stop() Stop {
	v := s.Val
	if v == "" {
		v = s.F
	}
	return Stop{Type: s.Type, Val: strings.TrimSpace(v), Above: s.Gte == "0" || s.Gte == "false"}
}

type xPaintFlag struct {
	Val string `xml:"val,attr"`
}

func (f *xPaintFlag) on() *bool {
	if f == nil {
		return nil
	}
	return ptr(f.Val != "0" && f.Val != "false" && f.Val != "none")
}

type xPaintLine struct {
	Style string    `xml:"style,attr"`
	Color *colorRef `xml:"color"`
}

type xDxf struct {
	B      *xPaintFlag `xml:"font>b"`
	I      *xPaintFlag `xml:"font>i"`
	U      *xPaintFlag `xml:"font>u"`
	Strike *xPaintFlag `xml:"font>strike"`
	Color  *colorRef   `xml:"font>color"`
	NumFmt *struct {
		Code string `xml:"formatCode,attr"`
	} `xml:"numFmt"`
	Fill *struct {
		Pattern *struct {
			Type string    `xml:"patternType,attr"`
			Fg   *colorRef `xml:"fgColor"`
			Bg   *colorRef `xml:"bgColor"`
		} `xml:"patternFill"`
		Gradient *struct {
			Stops []struct {
				Color colorRef `xml:"color"`
			} `xml:"stop"`
		} `xml:"gradientFill"`
	} `xml:"fill"`
	Left   *xPaintLine `xml:"border>left"`
	Right  *xPaintLine `xml:"border>right"`
	Top    *xPaintLine `xml:"border>top"`
	Bottom *xPaintLine `xml:"border>bottom"`
}

// look reads a rule's look; why says what of it cannot be told.
func (d *xDxf) look(colors themeColors) (l RuleLook, why string) {
	l.Bold, l.Italic, l.Under, l.Strike = d.B.on(), d.I.on(), d.U.on(), d.Strike.on()
	if l.Under != nil && *l.Under {
		l.Line = cmp.Or(d.U.Val, "single")
		if l.Line == "1" || l.Line == "true" {
			l.Line = "single"
		}
	}
	if d.Color != nil && *d.Color != (colorRef{}) { // excelize writes <color/> for none
		if l.Color = colors.of(d.Color); l.Color == "" && !truthy(d.Color.Auto) {
			l.Color, why = "?", "the colour of its text is one the file does not give"
		} else if l.Color == "" {
			l.Color = "000000"
		}
	}
	if d.NumFmt != nil {
		l.NumFmt = d.NumFmt.Code
	}
	if d.Fill != nil && d.Fill.Gradient != nil {
		l.Fill, l.Pattern = "FFFFFF", "gradient"
		if at := d.Fill.Gradient.Stops; len(at) > 0 {
			from, to := colors.of(&at[0].Color), colors.of(&at[len(at)-1].Color)
			if l.Fill = strings.TrimPrefix(sightMix(from, to, .5), "#"); l.Fill == "" {
				l.Fill, why = "?", "its fill is a colour the file does not give"
			}
		}
	}
	if d.Fill != nil && d.Fill.Pattern != nil {
		p := d.Fill.Pattern
		// A rule's solid fill has its colour where a cell's has its
		// pattern's background.
		solid := p.Type == "" || p.Type == "solid"
		switch {
		case p.Type == "none":
			l.Fill = "none"
		case p.Bg != nil && !truthy(p.Bg.Auto):
			if l.Fill = colors.of(p.Bg); l.Fill == "" {
				l.Fill, why = "?", "its fill is a colour the file does not give"
			}
		case solid && p.Fg != nil && !truthy(p.Fg.Auto):
			l.Fill, why = "?", "its fill gives a pattern's colour and no background, which programs show differently"
		case !solid:
			l.Fill = "FFFFFF"
		}
		if !solid && p.Type != "none" {
			l.Pattern = p.Type
			fg := "000000"
			if p.Fg != nil && !truthy(p.Fg.Auto) {
				fg = colors.of(p.Fg)
			}
			if share, ok := sightPatterns[p.Type]; ok && l.Fill != "?" {
				if l.Fill = strings.TrimPrefix(sightMix(fg, l.Fill, share), "#"); l.Fill == "" {
					l.Fill, why = "?", "its fill is a colour the file does not give"
				}
			}
		}
	}
	for side, x := range map[string]*xPaintLine{"left": d.Left, "right": d.Right, "top": d.Top, "bottom": d.Bottom} {
		if x == nil || x.Style == "" {
			continue
		}
		if l.Borders == nil {
			l.Borders = map[string]RuleLine{}
		}
		c := colors.of(x.Color)
		if c == "" {
			c = "000000"
		}
		l.Borders[side] = RuleLine{x.Style, c}
	}
	return l, why
}

// xPaintBlock is a conditional format, the main part's or Excel 2010's.
type xPaintBlock struct {
	Pivot string `xml:"pivot,attr"`
	Sqref string `xml:"sqref,attr"`
	Cells string `xml:"sqref"` // Excel 2010's
	Rules []struct {
		ID         string   `xml:"id,attr"`
		Type       string   `xml:"type,attr"`
		Op         string   `xml:"operator,attr"`
		Rank       string   `xml:"rank,attr"`
		Percent    string   `xml:"percent,attr"`
		Bottom     string   `xml:"bottom,attr"`
		Above      string   `xml:"aboveAverage,attr"`
		Equal      string   `xml:"equalAverage,attr"`
		StdDev     string   `xml:"stdDev,attr"`
		Text       string   `xml:"text,attr"`
		TimePeriod string   `xml:"timePeriod,attr"`
		Priority   string   `xml:"priority,attr"`
		Stop       string   `xml:"stopIfTrue,attr"`
		Dxf        string   `xml:"dxfId,attr"`
		Formulas   []string `xml:"formula"`
		F          []string `xml:"f"` // Excel 2010's
		Own        *xDxf    `xml:"dxf"`
		More       string   `xml:"extLst>ext>id"` // its other part, by id
		Scale      *struct {
			At     []xPaintStop `xml:"cfvo"`
			Colors []colorRef   `xml:"color"`
		} `xml:"colorScale"`
		Bar *struct {
			At        []xPaintStop `xml:"cfvo"`
			Color     *colorRef    `xml:"color"`
			Fill      *colorRef    `xml:"fillColor"`
			Negative  *colorRef    `xml:"negativeFillColor"`
			Same      string       `xml:"negativeBarColorSameAsPositive,attr"`
			MinLen    string       `xml:"minLength,attr"`
			MaxLen    string       `xml:"maxLength,attr"`
			ShowValue string       `xml:"showValue,attr"`
			Gradient  string       `xml:"gradient,attr"`
			Direction string       `xml:"direction,attr"`
			Axis      string       `xml:"axisPosition,attr"`
		} `xml:"dataBar"`
		Icons *struct {
			Set       string       `xml:"iconSet,attr"`
			Reverse   string       `xml:"reverse,attr"`
			ShowValue string       `xml:"showValue,attr"`
			Custom    string       `xml:"custom,attr"`
			At        []xPaintStop `xml:"cfvo"`
		} `xml:"iconSet"`
	} `xml:"cfRule"`
}

// SheetRules reads the rules of a sheet's conditional formats from a file, the
// first to win first.
func SheetRules(data []byte, sheet string) ([]Rule, error) {
	p, parts, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	part, ok := sheetPartOf(parts, sheet)
	if !ok {
		return nil, nil // a chart sheet, or none
	}
	b, err := p.read(part)
	if err != nil {
		return nil, err
	}
	return p.rulesIn(b)
}

// rulesOf is SheetRules, with what was read of the sheet already.
func rulesOf(data []byte, part *sightPart) ([]Rule, error) {
	p, _, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	if part.tail == nil {
		return p.rulesIn(part.head)
	}
	return p.rulesIn(part.tail)
}

// sheetPartOf is the part a sheet is in.
func sheetPartOf(parts map[string]string, sheet string) (string, bool) {
	if part, ok := parts[sheet]; ok {
		return part, true
	}
	for name, part := range parts {
		if strings.EqualFold(name, sheet) {
			return part, true
		}
	}
	return "", false
}

// afterCells is what follows the cells of a sheet's part.
func afterCells(b []byte) []byte {
	if i := bytes.LastIndex(b, []byte("sheetData>")); i >= 0 {
		return b[i+len("sheetData>"):]
	}
	return b
}

// rulesIn reads the rules in a sheet's part.
func (p *pkg) rulesIn(part []byte) ([]Rule, error) {
	b := afterCells(part)
	at := bytes.Index(b, []byte("conditionalFormatting"))
	if at < 0 {
		return nil, nil
	}
	b = b[bytes.LastIndexByte(b[:at], '<'):]
	styles, _ := p.read("xl/styles.xml")
	theme, _ := p.read("xl/theme/theme1.xml")
	colors := readThemeColors(theme, styles)
	dxfs := readDxfs(styles)

	var out []Rule
	linked := map[string]int{} // the rules with another part, by its id
	dec := xml.NewDecoder(bytes.NewReader(b))
	for {
		tok, err := dec.Token()
		if err != nil {
			break // the end of the part, whose beginning is not here
		}
		el, ok := tok.(xml.StartElement)
		if !ok || el.Name.Local != "conditionalFormatting" {
			continue
		}
		var x xPaintBlock
		if err := dec.DecodeElement(&x, &el); err != nil {
			return nil, err
		}
		sqref := x.Sqref
		if sqref == "" {
			sqref = strings.TrimSpace(x.Cells)
		}
		for _, r := range x.Rules {
			bar := r.Bar
			if i, ok := linked[strings.ToUpper(r.ID)]; ok && r.ID != "" {
				// Excel 2010's part of a rule read already: how its bars
				// are drawn.
				if bar == nil || out[i].Bar == nil {
					continue
				}
				o := out[i].Bar
				if len(bar.At) == 2 {
					o.Low, o.High = bar.At[0].stop(), bar.At[1].stop()
				}
				if c := colors.of(bar.Fill); c != "" {
					o.Color = c
				}
				o.Negative = "FF0000"
				if truthy(bar.Same) {
					o.Negative = o.Color
				} else if c := colors.of(bar.Negative); c != "" {
					o.Negative = c
				}
				o.Gradient, o.axis = bar.Gradient != "0" && bar.Gradient != "false", true
				o.MinLen, o.MaxLen = share(bar.MinLen, 0.1), share(bar.MaxLen, 0.9)
				if bar.Direction == "rightToLeft" || bar.Axis == "middle" || bar.Axis == "none" {
					out[i].why = "its bars start elsewhere than sheets works out"
				}
				continue
			}
			q := Rule{Range: sqref, Type: r.Type, Op: r.Op, Formulas: append(r.Formulas, r.F...), Stop: truthy(r.Stop), Pivot: truthy(x.Pivot),
				Percent: truthy(r.Percent), Bottom: truthy(r.Bottom), Below: r.Above == "0" || r.Above == "false", OrEqual: truthy(r.Equal),
				cells: sqrefRanges(sqref)}
			q.Says = describeRule(r.Type, r.Op, r.Rank, q.Percent, q.Bottom, r.Above, r.Text, r.TimePeriod, q.Formulas)
			q.Banding = r.Type == "expression" && len(r.Formulas) == 1 && bandFormula.MatchString(r.Formulas[0])
			q.Rank, _ = strconv.Atoi(r.Rank)
			if q.Priority, err = strconv.Atoi(r.Priority); err != nil {
				q.why = "it has no place among the others"
			}
			if r.StdDev != "" && r.StdDev != "0" {
				q.why = "it goes by the standard deviation, which sheets does not work out"
			}
			why := ""
			if r.Own != nil {
				q.Look, why = r.Own.look(colors)
			} else if n, err := strconv.Atoi(r.Dxf); err == nil {
				if n >= 0 && n < len(dxfs) {
					q.Look, why = dxfs[n].look(colors)
				} else {
					why = "its look is not in the file"
				}
			}
			if why != "" {
				q.why = why
			}
			switch {
			case r.Scale != nil:
				q.Says = "scale"
				for i, s := range r.Scale.At {
					s := s.stop()
					if i < len(r.Scale.Colors) {
						s.Color = colors.of(&r.Scale.Colors[i])
					}
					if s.Color == "" {
						q.why = "its colours are ones the file does not give"
					}
					q.Scale = append(q.Scale, s)
				}
				if len(q.Scale) < 2 {
					q.why = "it has no colours"
				}
			case bar != nil:
				q.Says = "bars"
				q.Bar = &Bar{Color: colors.of(bar.Color), Gradient: true, MinLen: share(bar.MinLen, 0.1), MaxLen: share(bar.MaxLen, 0.9),
					BarOnly: bar.ShowValue == "0" || bar.ShowValue == "false"}
				if q.Bar.Color == "" && bar.Fill != nil {
					q.Bar.Color = colors.of(bar.Fill)
				}
				if len(bar.At) == 2 {
					q.Bar.Low, q.Bar.High = bar.At[0].stop(), bar.At[1].stop()
				} else {
					q.why = "it does not say where its bars begin and end"
				}
			case r.Icons != nil:
				q.Says = "icons"
				q.Icons = &Icons{Set: r.Icons.Set, Reverse: truthy(r.Icons.Reverse), IconOnly: r.Icons.ShowValue == "0" || r.Icons.ShowValue == "false"}
				if q.Icons.Set == "" {
					q.Icons.Set = "3TrafficLights1"
				}
				for _, s := range r.Icons.At {
					q.Icons.At = append(q.Icons.At, s.stop())
				}
				if len(q.Icons.At) < 2 {
					q.why = "it has no icons"
				}
				if truthy(r.Icons.Custom) {
					q.why = "its icons are picked from several sets"
				}
			}
			if x.Sqref == "" && (bar != nil || r.Icons != nil || r.Scale != nil) {
				q.why = "it is one of Excel 2010's rules, which sheets does not work out"
			}
			if len(q.cells) == 0 {
				continue
			}
			for i, f := range q.Formulas {
				q.Formulas[i] = formula.FromFile(strings.TrimSpace(f))
			}
			out = append(out, q)
			if r.More != "" {
				linked[strings.ToUpper(strings.TrimSpace(r.More))] = len(out) - 1
			}
		}
	}
	sort.SliceStable(out, func(i, j int) bool { return out[i].Priority < out[j].Priority })
	return out, nil
}

// share reads a bar's length, a percentage of the cell's width.
func share(v string, otherwise float64) float64 {
	if n, err := strconv.ParseFloat(v, 64); err == nil {
		return n / 100
	}
	return otherwise
}

// readDxfs reads the looks conditional formats apply.
func readDxfs(styles []byte) []xDxf {
	i := bytes.Index(styles, []byte("dxfs"))
	if i < 0 {
		return nil
	}
	dec := xml.NewDecoder(bytes.NewReader(styles[bytes.LastIndexByte(styles[:i], '<'):]))
	for {
		tok, err := dec.Token()
		if err != nil {
			return nil
		}
		if el, ok := tok.(xml.StartElement); ok && el.Name.Local == "dxfs" {
			var x struct {
				Dxf []xDxf `xml:"dxf"`
			}
			if dec.DecodeElement(&x, &el) != nil {
				return nil
			}
			return x.Dxf
		}
	}
}
