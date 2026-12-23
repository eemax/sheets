package xlsx

import (
	"fmt"
	"reflect"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// ChartSpec describes a chart to add. References are sheet-qualified
// absolute ranges ('Sales'!$B$2:$B$9); what they hold goes along, to lay the
// chart out by and to show where nothing reads the cells (a preview, a slide).
type ChartSpec struct {
	Sheet           string // sheet the chart is placed on
	Anchor          string // its top-left cell
	Type            string // column, bar, line, area, pie, scatter
	Stacked         bool
	Title, Subtitle string
	Width, Height   uint // pixels
	Categories      string
	CategoryName    string // the cell with the categories' name
	CategoryText    []string
	CategoryData    []float64 // of dates and numbers; nil for text
	CategoryFormat  string    // number format of the category axis (dates, scatter x)
	TimeUnit        string    // days, months or years: the categories are dates, that far apart
	Series          []SeriesSpec
	Points          int // number of categories

	// Focus is what the chart is about, which stands out; the rest is quiet.
	Focus       int // FocusNone, FocusSeries, FocusCategory
	FocusSeries int
	FocusAt     int    // the category's place, now
	FocusValue  string // the category, as a formula has it
	// Against and Rate are series by their number from 1, 0 for none: what
	// the others are held against (a plan), and a percentage of its own scale.
	Against, Rate int

	Symbol  string // the values' unit, as their cells write it
	Before  bool   // the unit stands before the number
	Percent bool
	// Decimals is how many the cells hold (of a percentage, as a fraction).
	Decimals int

	Font      string // the chart's font, as the file names it; "" for the theme's
	Face      string // the font that is
	Accent    string // a colour of the theme, for a workbook with its own; "" for the house's
	AccentHex string // that colour now
	Legend    bool   // set while drawing
}

// What a chart is about.
const (
	FocusNone = iota
	FocusSeries
	FocusCategory
)

// SeriesSpec is one series: its name (a header cell) and values.
type SeriesSpec struct {
	Name, Values string
	Text         string    // the name
	Data         []float64 // the values; NaN where a cell holds no number
}

// Palette is the house chart palette: a categorical order validated for
// colour-vision deficiency and contrast (adjacent pairs), assigned to series
// in order and never cycled. Scatter plots, where every pair can sit side by
// side, use at most the first three.
var Palette = []string{"1F5FA8", "D9762B", "1B8F78", "8A4F9E", "D1A126", "5B9BD5", "B23A48", "6B8E3A"}

// Limits on series and slices.
const (
	MaxSeries        = 8
	MaxScatterSeries = 3
	MaxPieSlices     = 6
)

// AddChart adds a chart in the house style.
func (e *Editor) AddChart(spec ChartSpec) error {
	n := len(spec.Series)
	switch {
	case n == 0:
		return fmt.Errorf("a chart needs at least one series")
	case n > MaxSeries:
		return fmt.Errorf("%d series is too many to tell apart (at most %d); sum the rest into an \"Other\" column first (sheets query can), or make several charts", n, MaxSeries)
	case spec.Type == "scatter" && n > MaxScatterSeries:
		return fmt.Errorf("a scatter plot keeps at most %d series distinguishable; make several charts", MaxScatterSeries)
	case spec.Type == "pie" && n > 1:
		return fmt.Errorf("a pie shows one series; use a stacked column to compare several")
	case spec.Type == "pie" && spec.Points > MaxPieSlices:
		return fmt.Errorf("%d slices are too many for a pie (at most %d); use a bar chart", spec.Points, MaxPieSlices)
	case spec.Type == "area" && !spec.Stacked && n > 1:
		return fmt.Errorf("overlapping areas hide each other; use a line chart for several series, or --stacked for parts of a whole")
	case spec.Type == "line" && spec.Stacked:
		return fmt.Errorf("stacked lines read as separate trends but are not; use a stacked area")
	case spec.Type == "scatter" && spec.Stacked:
		return fmt.Errorf("a scatter plot cannot be stacked")
	case spec.Type == "pie" && spec.Focus == FocusCategory:
		return fmt.Errorf("a pie keeps its colours by place: sorted, another slice would stand out. Use --type bar, where %s stands out whatever moves", spec.CategoryText[spec.FocusAt])
	case spec.Type == "pie" && slices.ContainsFunc(spec.Series[0].Data, func(v float64) bool { return v < 0 }):
		return fmt.Errorf("a pie cannot show values below zero; use a bar chart")
	case spec.Type == "pie" && spec.Stacked:
		return fmt.Errorf("a pie shows one series, and stacks nothing")
	}
	if !slices.Contains([]string{"column", "bar", "line", "area", "pie", "scatter"}, spec.Type) {
		return fmt.Errorf("unknown chart type %q (column, bar, line, area, pie, scatter)", spec.Type)
	}
	if e.wb.Sheet(spec.Sheet) == nil {
		return fmt.Errorf("sheet %q not found", spec.Sheet)
	}
	e.chartFont(&spec)
	xml, names := chartXML(spec, e.nextChartID())

	// excelize puts the chart on its sheet; what is in it is ours.
	ch := &excelize.Chart{
		Type:      excelize.Col,
		Dimension: excelize.ChartDimension{Width: spec.Width, Height: spec.Height},
		Format:    excelize.GraphicOptions{Name: spec.Title, AltText: altText(spec)},
		Series:    []excelize.ChartSeries{{Name: spec.Series[0].Name, Values: spec.Series[0].Values}},
	}
	before := chartParts(e.f)
	counts := map[any]int{}
	anchors := func(v any) int { return reflect.ValueOf(v).Elem().FieldByName("TwoCellAnchor").Len() }
	e.f.Drawings.Range(func(k, v any) bool { counts[k] = anchors(v); return true })
	// excelize names a new chart by how many parts there are, and would write
	// over one where the numbers have gaps (a chart deleted): parts that stand
	// in for the missing ones, while it counts, lead it past the last.
	var stand []string
	for n := e.countCharts() + 1; before[fmt.Sprintf("xl/charts/chart%d.xml", n)]; n++ {
		k := fmt.Sprintf("xl/charts/chart-%d", n)
		e.f.Pkg.Store(k, []byte{})
		stand = append(stand, k)
	}
	defer func() {
		for _, k := range stand {
			e.f.Pkg.Delete(k)
		}
	}()
	if err := e.f.AddChart(spec.Sheet, spec.Anchor, ch); err != nil {
		return err
	}
	for part := range chartParts(e.f) {
		if !before[part] {
			e.f.Pkg.Store(part, []byte(xml))
		}
	}
	e.f.Drawings.Range(func(k, v any) bool {
		if n, had := counts[k]; anchors(v) > n && (had || anchors(v) > 0) {
			e.keepSize(k.(string), spec.Width, spec.Height)
			return false
		}
		return true
	})
	home, _, _ := chartArea(spec.Series[0].Values)
	for _, n := range names {
		if err := e.f.SetDefinedName(&excelize.DefinedName{Name: n.Name, RefersTo: n.Formula, Scope: home}); err != nil {
			return fmt.Errorf("naming %s: %w", n.Name, err)
		}
	}
	return nil
}

var chartNameID = regexp.MustCompile(`^` + regexp.QuoteMeta(recordPrefix) + `chart(\d+)\.`)

// nextChartID is a number no chart's hidden names have yet.
func (e *Editor) nextChartID() int {
	id := 1
	for _, n := range e.f.GetDefinedName() {
		if g := chartNameID.FindStringSubmatch(n.Name); g != nil {
			if v, err := strconv.Atoi(g[1]); err == nil {
				id = max(id, v+1)
			}
		}
	}
	return id
}

// altText says what a chart is to someone who cannot see it, without numbers
// that would grow old.
func altText(s ChartSpec) string {
	var names []string
	for _, sr := range s.Series {
		names = append(names, sr.Text)
	}
	t := s.Title + ". " + strings.ToUpper(s.Type[:1]) + s.Type[1:] + " chart of " + strings.Join(names, ", ")
	return t + "."
}

// officeAccents are the first accent colours of the themes Excel comes with.
var officeAccents = []string{"4472C4", "5B9BD5", "4F81BD", "156082", "0F9ED5"}

// chartFont gives a chart the font of the table it draws, by the theme's name
// for it where that is what it is, and the colour of a workbook's own theme.
func (e *Editor) chartFont(spec *ChartSpec) {
	minor, accent := "", ""
	if t := e.f.Theme; t != nil {
		if l := t.ThemeElements.FontScheme.MinorFont.Latin; l != nil {
			minor = l.Typeface
		}
		if c := t.ThemeElements.ClrScheme.Accent1.SrgbClr; c != nil && c.Val != nil {
			accent = strings.ToUpper(*c.Val)
		}
	}
	sheet, r, ok := chartArea(spec.Series[0].Values)
	face := ""
	if ok {
		if id, err := e.f.GetCellStyle(sheet, grid.CellName(r.R1, r.C1)); err == nil {
			if s, err := e.f.GetStyle(id); err == nil && s.Font != nil {
				face = s.Font.Family
			}
		}
	}
	if face == "" {
		face, _ = e.f.GetDefaultFont()
	}
	spec.Face, spec.Font = face, face
	if face == "" || strings.EqualFold(face, minor) {
		spec.Face, spec.Font = minor, "+mn-lt"
	}
	if accent != "" && !slices.Contains(officeAccents, accent) && darker(accent) == accent {
		spec.Accent, spec.AccentHex = `<a:schemeClr val="accent1"/>`, accent
	}
}

// countCharts counts the chart parts as excelize does.
func (e *Editor) countCharts() int {
	n := 0
	e.f.Pkg.Range(func(k, _ any) bool {
		if strings.Contains(k.(string), "xl/charts/chart") {
			n++
		}
		return true
	})
	return n
}

// chartParts lists the chart parts in the package.
func chartParts(f *excelize.File) map[string]bool {
	out := map[string]bool{}
	f.Pkg.Range(func(k, _ any) bool {
		if name, ok := k.(string); ok && strings.HasPrefix(name, "xl/charts/chart") && strings.HasSuffix(name, ".xml") {
			out[name] = true
		}
		return true
	})
	return out
}

// ChartRef renders an absolute, sheet-qualified range for chart series.
func ChartRef(sheet string, r grid.Range) string {
	abs := func(row, col int) string { return "$" + grid.ColName(col) + "$" + strconv.Itoa(row) }
	ref := grid.QuoteSheet(sheet) + "!" + abs(r.R1, r.C1)
	if r.R1 != r.R2 || r.C1 != r.C2 {
		ref += ":" + abs(r.R2, r.C2)
	}
	return ref
}

// keepSize anchors the last chart put on a sheet by its corner and size.
// excelize ties it to two cells, worked out from column widths that are not
// every Excel's: the chart comes out wider than it was laid out for, and is
// stretched when rows go in behind it.
func (e *Editor) keepSize(part string, width, height uint) {
	at, ok := e.f.Drawings.Load(part)
	if !ok {
		return
	}
	d := reflect.ValueOf(at).Elem()
	two, one := d.FieldByName("TwoCellAnchor"), d.FieldByName("OneCellAnchor")
	n := two.Len()
	if n == 0 {
		return
	}
	a := two.Index(n - 1).Elem()
	const emuPerPixel = 9525
	ext := reflect.New(a.FieldByName("Ext").Type().Elem())
	ext.Elem().FieldByName("Cx").SetInt(int64(width) * emuPerPixel)
	ext.Elem().FieldByName("Cy").SetInt(int64(height) * emuPerPixel)
	a.FieldByName("Ext").Set(ext)
	a.FieldByName("To").SetZero()
	a.FieldByName("EditAs").SetString("")
	one.Set(reflect.Append(one, two.Index(n-1)))
	two.SetLen(n - 1)
}
