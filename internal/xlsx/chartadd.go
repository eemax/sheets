package xlsx

import (
	"encoding/xml"
	"fmt"
	"math"
	"reflect"

	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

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

// refused says why a chart would mislead, and the way out.
func (spec *ChartSpec) refused() error {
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
	case spec.Type == "pie" && slices.ContainsFunc(spec.Series[0].Data, func(v float64) bool { return v < 0 }):
		return fmt.Errorf("a pie cannot show values below zero; use a bar chart")
	case spec.Type == "pie" && spec.Stacked:
		return fmt.Errorf("a pie shows one series, and stacks nothing")
	case !slices.Contains([]string{"column", "bar", "line", "area", "pie", "scatter"}, spec.Type):
		return fmt.Errorf("unknown chart type %q (column, bar, line, area, pie, scatter)", spec.Type)
	}
	if err := spec.oneUnit(); err != nil {
		return err
	}
	if spec.Width > 0 && !spec.roomLeft() {
		return noRoom(fmt.Sprintf("%dx%d leaves no room for the plot beside its words: make it larger with --size, or its title and names shorter", spec.Width, spec.Height))
	}
	return nil
}

// unitsApart is that refusal.
type unitsApart string

func (e unitsApart) Error() string { return string(e) }

// noRoom refuses a size.
type noRoom string

func (e noRoom) Error() string { return string(e) }

// oneUnit refuses columns that count different things, or the same in
// different scales, on one axis.
func (spec *ChartSpec) oneUnit() error {
	if spec.Rate > 0 || len(spec.units) < 2 {
		return nil
	}
	for i, u := range spec.units[1:] {
		if lead := spec.units[0]; u.apart(lead) {
			return unitsApart(fmt.Sprintf("%s (%s) and %s (%s) have different units; one axis cannot show both honestly, so chart them separately", spec.Series[0].Text, lead.words(), spec.Series[i+1].Text, u.words()))
		}
	}
	return nil
}

// AddChart adds a chart in the house style.
func (e *Editor) AddChart(spec ChartSpec) error {
	return e.addChart(spec, &ChartRun{})
}

// ChartRun numbers consecutive additions on one editor. Nothing else can
// add a part or a name while it runs, so the drawings need reading only once.
type ChartRun struct {
	next, count int
}

// Add is AddChart for a run of chart additions alone.
func (r *ChartRun) Add(editor any, spec ChartSpec) error {
	switch ed := editor.(type) {
	case *Auto:
		return ed.on(nil, func(e *Editor) error { return e.addChart(spec, r) })
	case *Editor:
		return ed.addChart(spec, r)
	default:
		return fmt.Errorf("adding a chart needs a workbook")
	}
}

func (e *Editor) addChart(spec ChartSpec, run *ChartRun) error {
	if err := spec.fill(e.wb); err != nil {
		return err
	}
	if err := spec.refused(); err != nil {
		return err
	}
	if e.wb.Sheet(spec.Sheet) == nil {
		return fmt.Errorf("sheet %q not found", spec.Sheet)
	}
	if len(e.wb.Sheet(spec.Sheet).Pivots) > 0 {
		if row, col, ok := grid.ParseCell(spec.Anchor); ok {
			if err := e.checkPivot(spec.Sheet, e.Spans(spec.Sheet, row, col, int(spec.Width), int(spec.Height))); err != nil {
				return err
			}
		}
	}
	e.chartFont(&spec)
	if run.next == 0 {
		run.next, run.count = e.nextChartID(), chartParts(e.f.beside())
	}
	id := run.next
	part, focus := chartXML(spec, id)

	// excelize puts the chart on its sheet; what is in it is ours.
	ch := &excelize.Chart{
		Type:      excelize.Col,
		Dimension: excelize.ChartDimension{Width: spec.Width, Height: spec.Height},
		Format:    excelize.GraphicOptions{Name: houseName(id, spec.FocusGiven), AltText: altText(spec)},
		Series:    []excelize.ChartSeries{{Name: spec.Series[0].Name, Values: spec.Series[0].Values}},
	}
	counts := map[any]int{}
	anchors := func(v any) int { return reflect.ValueOf(v).Elem().FieldByName("TwoCellAnchor").Len() }
	e.f.beside().Drawings.Range(func(k, v any) bool { counts[k] = anchors(v); return true })
	// excelize names a new chart by how many parts there are, and would write
	// over one where the numbers have gaps (a chart deleted): parts that stand
	// in for the missing ones, while it counts, lead it past the last.
	var stand []string
	var name string
	for n := run.count + 1; ; n++ {
		name = fmt.Sprintf("xl/charts/chart%d.xml", n)
		if _, exists := e.f.beside().Pkg.Load(name); !exists {
			break
		}
		k := fmt.Sprintf("xl/charts/chart-%d", n)
		e.f.beside().Pkg.Store(k, []byte{})
		stand = append(stand, k)
	}
	defer func() {
		for _, k := range stand {
			e.f.beside().Pkg.Delete(k)
		}
	}()
	if err := e.f.beside().AddChart(spec.Sheet, spec.Anchor, ch); err != nil {
		return err
	}
	if _, ok := e.f.beside().Pkg.Load(name); !ok {
		return fmt.Errorf("adding chart: missing part %s", name)
	}
	e.f.beside().Pkg.Store(name, []byte(part))
	e.patches.chartFrom[name] = len(e.patches.rangeRewrites)
	run.next++
	run.count++
	e.f.beside().Drawings.Range(func(k, v any) bool {
		if n, had := counts[k]; anchors(v) > n && (had || anchors(v) > 0) {
			e.keepSize(k.(string), spec.Width, spec.Height)
			return false
		}
		return true
	})
	if e.focused == nil {
		e.focused = map[int]addedFocus{}
	}
	focused := addedFocus{value: spec.FocusValue, after: len(trailOf(e.went))} // "" where it is not a category
	focused.cell, _ = cellAt(spec.Categories, spec.FocusAt)
	e.focused[id] = focused
	if focus.cover != "" {
		home, _, _ := chartArea(spec.Series[0].Values)
		for name, to := range map[string]string{focusName(id): focus.cover, followName(id): focus.follow} {
			if err := e.f.beside().SetDefinedName(&excelize.DefinedName{Name: name, RefersTo: to, Scope: home}); err != nil {
				return fmt.Errorf("naming what stands out: %w", err)
			}
		}
	}
	return nil
}

// nextChartID is a number no chart of the house has yet.
func (e *Editor) nextChartID() int {
	id := 1
	past := func(b []byte) {
		for _, g := range houseMark.FindAllSubmatch(b, -1) {
			v, _ := strconv.Atoi(string(g[1]))
			id = max(id, v+1)
		}
	}
	e.f.beside().Pkg.Range(func(k, v any) bool {
		if b, ok := v.([]byte); ok && strings.HasPrefix(k.(string), "xl/drawings/drawing") {
			past(b)
		}
		return true
	})
	e.f.beside().Drawings.Range(func(_, v any) bool {
		if b, err := xml.Marshal(v); err == nil {
			past(b)
		}
		return true
	})
	for _, n := range e.f.GetDefinedName() {
		if g := chartNameID.FindStringSubmatch(n.Name); g != nil {
			v, _ := strconv.Atoi(g[1])
			id = max(id, v+1)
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
	t := s.head + ". " + strings.ToUpper(s.Type[:1]) + s.Type[1:] + " chart of " + strings.Join(names, ", ")
	return t + "."
}

// chartFont gives a chart the font of the table it draws, and the colour of a
// workbook's own theme.
func (e *Editor) chartFont(spec *ChartSpec) {
	minor, accent := "", ""
	if t := e.f.beside().Theme; t != nil {
		if l := t.ThemeElements.FontScheme.MinorFont.Latin; l != nil {
			minor = l.Typeface
		}
		if c := t.ThemeElements.ClrScheme.Accent1.SrgbClr; c != nil && c.Val != nil {
			accent = *c.Val
		}
	}
	sheet, r, ok := chartArea(spec.Series[0].Values)
	face := ""
	if ok {
		if id, err := e.f.GetCellStyle(sheet, grid.CellName(r.R1, r.C1)); err == nil {
			if s, err := CellStyle(e.f.beside(), id); err == nil && s.Font != nil {
				face = s.Font.Family
			}
		}
	}
	if face == "" {
		face, _ = e.f.beside().GetDefaultFont()
	}
	spec.dress(face, minor, accent)
}

// chartParts counts the chart parts as excelize does.
func chartParts(f *excelize.File) int {
	n := 0
	f.Pkg.Range(func(k, _ any) bool {
		if strings.Contains(k.(string), "xl/charts/chart") {
			n++
		}
		return true
	})
	return n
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

// Spans gives the cells that a drawing of so many pixels lies on, its corner in a cell.
func (e *Editor) Spans(sheet string, row, col, width, height int) grid.Range {
	s, out := e.wb.Sheet(sheet), grid.Range{R1: row, C1: col, R2: row, C2: col}
	if s == nil {
		return out
	}
	for x := 0.0; ; out.C2++ {
		if !s.ColHidden(out.C2) {
			w, err := e.f.GetColWidth(sheet, grid.ColName(out.C2))
			if err != nil {
				w = 9.140625 // the usual one
			}
			x += math.Floor(w*7 + 0.5)
		}
		if x >= float64(width) || out.C2 == grid.MaxCols {
			break
		}
	}
	for y := 0.0; ; out.R2++ {
		if !s.RowHidden(out.R2) {
			h, err := e.f.GetRowHeight(sheet, out.R2)
			if err != nil {
				h = 15
			}
			y += h * 96 / 72
		}
		if y >= float64(height) || out.R2 == grid.MaxRows {
			break
		}
	}
	return out
}

// keepSize anchors the last chart put on a sheet by its corner and size.
// excelize ties it to two cells, worked out from column widths that are not
// every Excel's: the chart comes out wider than it was laid out for, and is
// stretched when rows go in behind it.
func (e *Editor) keepSize(part string, width, height uint) {
	at, ok := e.f.beside().Drawings.Load(part)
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
