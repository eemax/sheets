package xlsx

import (
	"cmp"
	"fmt"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"unicode"
)

// Writing a chart in the house style: the chart part itself, not through
// excelize's chart API, which cannot say most of what makes a chart read well
// (a label at a line's end, one bar that stands out, a plan behind its
// outcome). It is drawn from the spec alone, so that the same data gives the
// same chart: an edit draws it again (charthouse.go).
//
// The series are the table's own columns, and what stands on them Excel's own
// labels: a name at a line's end is the label of its last point, the bar that
// stands out a point with a colour of its own. The one thing added is a cover
// for that bar (or slice), over hidden names (_sheets.chart3.focus and .follow): see
// cover. No chart uses markers but a scatter plot: Excel for Mac puts them out
// of place when it prints or saves a PDF.

// Ink. Text and quiet marks are the theme's text colour, more or less of it,
// so that they turn light where a chart is pasted on a dark slide.
const (
	inkStrong = `<a:schemeClr val="tx1"><a:lumMod val="85000"/><a:lumOff val="15000"/></a:schemeClr>`
	inkSoft   = `<a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr>`
	quietBar  = `<a:schemeClr val="tx1"><a:lumMod val="25000"/><a:lumOff val="75000"/></a:schemeClr>`
	quietDeep = `<a:schemeClr val="tx1"><a:lumMod val="40000"/><a:lumOff val="60000"/></a:schemeClr>`
	quietLine = `<a:schemeClr val="tx1"><a:alpha val="34000"/></a:schemeClr>`
	planBar   = `<a:schemeClr val="tx1"><a:alpha val="13000"/></a:schemeClr>`
	gridInk   = `<a:schemeClr val="tx1"><a:alpha val="12000"/></a:schemeClr>`
	axisInk   = `<a:schemeClr val="tx1"><a:alpha val="45000"/></a:schemeClr>`
	paper     = `<a:schemeClr val="bg1"/>`
)

// Negative is the colour of a bar below zero, where bars have one colour.
const Negative = "B4472F"

// Type sizes, in hundredths of a point.
const (
	sizeTitle, sizeSub, sizeText = 1400, 1050, 1000
)

func pt(size int) float64 { return float64(size) / 100 }

// textWidth is about how wide text is set, in pixels: near enough to leave
// room for it.
func textWidth(s string, size int, bold bool, font string) float64 {
	em := 0.0
	for _, r := range s {
		switch {
		case strings.ContainsRune("ijl.,:;'|! ", r):
			em += 0.25
		case strings.ContainsRune("frt()[]-/", r):
			em += 0.33
		case strings.ContainsRune("mwMW%@", r):
			em += 0.82
		case unicode.IsUpper(r):
			em += 0.6
		case r > 0x2E80:
			em++
		default:
			em += 0.51
		}
	}
	wide := 1.0
	switch f := strings.ToLower(font); {
	case strings.Contains(f, "verdana"):
		wide = 1.22
	case strings.Contains(f, "arial"), strings.Contains(f, "helvetica"), strings.Contains(f, "aptos"), strings.Contains(f, "segoe"), strings.Contains(f, "georgia"):
		wide = 1.13
	case f == "" || strings.Contains(f, "calibri"), strings.Contains(f, "times"), strings.Contains(f, "narrow"), strings.Contains(f, "garamond"):
	default:
		wide = 1.08 // not known: room to spare
	}
	if bold {
		wide *= 1.05
	}
	return em * pt(size) * 96 / 72 * wide
}

// wrap breaks text into lines of at most width pixels.
func wrap(s string, size int, bold bool, font string, width float64) []string {
	var out []string
	line := ""
	for _, w := range strings.Fields(s) {
		if line != "" && textWidth(line+" "+w, size, bold, font) > width {
			out, line = append(out, line), ""
		}
		line = strings.TrimSpace(line + " " + w)
	}
	return append(out, line)
}

func rgb(hex string) string { return `<a:srgbClr val="` + hex + `"/>` }

func solid(color string) string { return `<a:solidFill>` + color + `</a:solidFill>` }

const unlined = `<a:ln><a:noFill/></a:ln>`

// draw is one chart being written.
type draw struct {
	spec   ChartSpec // its points as Excel counts them (seen, inOrder)
	cells  ChartSpec // those that are shown, as the cells have them
	whole  ChartSpec // with those out of sight
	id     int       // of the chart, and so its hidden names
	focus  focusNames
	n      int // series written so far
	accent string
	face   string // the font, as the file names it

	w, h                     float64
	top, left, right, bottom float64 // the plot's margins
	unit, lo, hi             float64 // the value axis
	axisFormat               string
	low                      bool // numbers stand under the bars
	keyTop                   float64
	fixLo, fixHi             float64    // the value axis' ends, where they are set
	fromZero                 string     // the end of the value axis that is said to be zero, where Excel would not have it
	hidden                   []int      // legend entries to leave out
	names                    []labelBox // the figures and names of a pie or of two bands, as they stand
}

func (d *draw) color(i int) string {
	if i == 0 {
		return d.accent
	}
	return rgb(Palette[i%len(Palette)])
}

// inkFor is a series' colour for text: dark enough to read on white.
func (d *draw) inkFor(i int) string {
	if i == 0 {
		return d.accent
	}
	return rgb(darker(Palette[i%len(Palette)]))
}

func darker(hex string) string {
	v, _ := strconv.ParseUint(hex, 16, 32)
	c := [3]float64{float64(v >> 16), float64(v >> 8 & 255), float64(v & 255)}
	lum := func() float64 {
		l := 0.0
		for i, k := range []float64{0.2126, 0.7152, 0.0722} {
			x := c[i] / 255
			if x <= 0.03928 {
				x /= 12.92
			} else {
				x = math.Pow((x+0.055)/1.055, 2.4)
			}
			l += k * x
		}
		return l
	}
	for 1.05/(lum()+0.05) < 4.6 {
		for i := range c {
			c[i] *= 0.96
		}
	}
	return fmt.Sprintf("%02X%02X%02X", int(c[0]), int(c[1]), int(c[2]))
}

func (d *draw) run(size int, bold bool, ink string) string {
	b := "0"
	if bold {
		b = "1"
	}
	f := esc(d.face)
	return ` sz="` + strconv.Itoa(size) + `" b="` + b + `">` + solid(ink) + `<a:latin typeface="` + f + `"/>`
}

func (d *draw) text(size int, bold bool, ink, body string) string {
	if body == "" {
		body = `<a:bodyPr/>`
	}
	return `<c:txPr>` + body + `<a:lstStyle/><a:p><a:pPr><a:defRPr` + d.run(size, bold, ink) + `</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`
}

// label is what a series writes at its points, or at one of them.
type label struct {
	pos         string // outEnd, ctr, t, r, …; "" where the kind of chart has none
	format      string
	bold        bool
	ink         string
	value, name bool
	boxed       bool    // on the paper's colour, over what is under it
	inset       float64 // pixels between the point and the text
	at          int     // the point, for a label of one
	dx, dy      float64 // pixels it is moved by
}

func (d *draw) labelBody(l label) string {
	fill := `<a:noFill/>`
	if l.boxed {
		fill = solid(paper)
	}
	body := `<a:bodyPr wrap="none" lIns="` + emu(max(l.inset, 3)) + `" tIns="0" rIns="` + emu(3) + `" bIns="0" anchor="ctr"><a:spAutoFit/></a:bodyPr>`
	if l.pos != "r" {
		body = `<a:bodyPr wrap="none" lIns="19050" tIns="19050" rIns="19050" bIns="19050" anchor="ctr"><a:spAutoFit/></a:bodyPr>`
	}
	in := `<c:numFmt formatCode="` + esc(l.format) + `" sourceLinked="0"/><c:spPr>` + fill + unlined + `</c:spPr>` + d.text(sizeText, l.bold, l.ink, body)
	if l.pos != "" {
		in += `<c:dLblPos val="` + l.pos + `"/>`
	}
	return in + shows(l.value, l.name) + `<c:separator>  </c:separator>`
}

func shows(value, name bool) string {
	flag := map[bool]string{true: `"1"`, false: `"0"`}
	return `<c:showLegendKey val="0"/><c:showVal val=` + flag[value] + `/><c:showCatName val="0"/><c:showSerName val=` + flag[name] + `/><c:showPercent val="0"/><c:showBubbleSize val="0"/>`
}

// labels writes a label at every point.
func (d *draw) labels(l label) string { return `<c:dLbls>` + d.labelBody(l) + `</c:dLbls>` }

// loud is the label of what stands out, in every kind of chart: bold, in its
// colour. The others are plain, and grey.
func (d *draw) loud(l label) label {
	l.bold, l.ink = true, d.inkFor(0)
	return l
}

// labelsBut writes a label at every point, and that of what stands out.
func (d *draw) labelsBut(l label, at int) string {
	one := d.loud(l)
	return `<c:dLbls><c:dLbl><c:idx val="` + strconv.Itoa(at) + `"/>` + d.labelBody(one) + `</c:dLbl>` + d.labelBody(l) + `</c:dLbls>`
}

// labelsAt writes labels at some points, and none at the others.
func (d *draw) labelsAt(ls ...label) string {
	slices.SortFunc(ls, func(a, b label) int { return a.at - b.at })
	var b strings.Builder
	for _, l := range ls {
		if l.at < 0 {
			continue
		}
		b.WriteString(`<c:dLbl><c:idx val="` + strconv.Itoa(l.at) + `"/>`)
		b.WriteString(d.layout(l.dx, l.dy))
		b.WriteString(d.labelBody(l) + `</c:dLbl>`)
	}
	if b.Len() == 0 {
		return ""
	}
	return `<c:dLbls>` + b.String() + shows(false, false) + `</c:dLbls>`
}

// layout moves a label from where Excel would put it.
func (d *draw) layout(dx, dy float64) string {
	if math.Abs(dx) < 1 && math.Abs(dy) < 1 {
		return ""
	}
	return `<c:layout><c:manualLayout><c:x val="` + frac(dx/d.w) + `"/><c:y val="` + frac(dy/d.h) + `"/></c:manualLayout></c:layout>`
}

func emu(px float64) string    { return strconv.Itoa(int(math.Round(px * 9525))) }
func frac(v float64) string    { return strconv.FormatFloat(math.Round(v*1e5)/1e5, 'f', -1, 64) }
func numText(v float64) string { return strconv.FormatFloat(v, 'g', -1, 64) }
func isNum(v float64) bool     { return !math.IsNaN(v) && !math.IsInf(v, 0) }

// mark is one series to write.
type mark struct {
	of     int    // the series of the spec whose name and categories it has
	ref    string // its values, when they are not the series' own
	nth    int    // of those
	values []float64
	shape  string // spPr's inside
	labels string
	bar    bool
	invert string // colour below zero
	marker string
	smooth bool
	x      bool // xVal and yVal
	edge   bool // a line over the area of the same series
	points string
	bare   bool // its categories are not the chart's
}

func (d *draw) ser(m mark) string {
	s := d.spec.Series[m.of]
	// idx is the series' place among the columns, order in the drawing: what
	// stands out is drawn last, over the rest.
	idx := m.of
	if m.ref != "" || m.edge {
		idx = len(d.spec.Series) + m.of
	}
	var b strings.Builder
	b.WriteString(`<c:ser><c:idx val="` + strconv.Itoa(idx+m.nth) + `"/><c:order val="` + strconv.Itoa(d.n) + `"/>`)
	d.n++
	switch {
	case s.Name != "":
		b.WriteString(`<c:tx><c:strRef><c:f>` + esc(s.Name) + `</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>` + esc(s.Text) + `</c:v></c:pt></c:strCache></c:strRef></c:tx>`)
	case s.Text != "": // typed, not of a cell
		b.WriteString(`<c:tx><c:v>` + esc(s.Text) + `</c:v></c:tx>`)
	}
	b.WriteString(`<c:spPr>` + m.shape + `</c:spPr>`)
	switch {
	case m.bar && m.invert != "":
		b.WriteString(`<c:invertIfNegative val="1"/>`)
	case m.bar:
		b.WriteString(`<c:invertIfNegative val="0"/>`)
	case m.marker != "":
		b.WriteString(m.marker)
	}
	b.WriteString(m.points + m.labels)
	cat, val := "cat", "val"
	if m.x {
		cat, val = "xVal", "yVal"
	}
	if !m.bare {
		b.WriteString(`<c:` + cat + `>` + d.categories() + `</c:` + cat + `>`)
	}
	ref, values := s.Values, d.cells.Series[m.of].Data
	if m.ref != "" {
		ref, values = m.ref, m.values
	}
	b.WriteString(`<c:` + val + `><c:numRef><c:f>` + esc(ref) + `</c:f>` + numCache(values, "General") + `</c:numRef></c:` + val + `>`)
	if m.smooth {
		b.WriteString(`<c:smooth val="0"/>`)
	}
	if m.invert != "" {
		b.WriteString(`<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:invertSolidFillFmt><c14:spPr>` + solid(rgb(m.invert)) + `</c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst>`)
	}
	b.WriteString(`</c:ser>`)
	return b.String()
}

func numCache(values []float64, format string) string {
	var b strings.Builder
	b.WriteString(`<c:numCache><c:formatCode>` + esc(format) + `</c:formatCode><c:ptCount val="` + strconv.Itoa(len(values)) + `"/>`)
	for i, v := range values {
		if isNum(v) {
			b.WriteString(`<c:pt idx="` + strconv.Itoa(i) + `"><c:v>` + numText(v) + `</c:v></c:pt>`)
		}
	}
	return b.String() + `</c:numCache>`
}

// logicalFormat names categories that are logical values. A chart of Excel's own
// takes TRUE and FALSE for 1 and 0, and writes that under the bars.
const logicalFormat = `"TRUE";;"FALSE"`

func (d *draw) categories() string {
	if d.cells.CategoryData != nil {
		return `<c:numRef><c:f>` + esc(d.cells.Categories) + `</c:f>` + numCache(d.cells.CategoryData, d.cells.CategoryFormat) + `</c:numRef>`
	}
	var b strings.Builder
	if d.cells.logical { // numbers to Excel's charts, named by the axis (logicalFormat)
		is := make([]float64, len(d.cells.CategoryText))
		for i, t := range d.cells.CategoryText {
			if is[i] = math.NaN(); t != "" {
				is[i] = map[bool]float64{true: 1}[t == "TRUE"]
			}
		}
		return `<c:numRef><c:f>` + esc(d.cells.Categories) + `</c:f>` + numCache(is, "General") + `</c:numRef>`
	}
	b.WriteString(`<c:strRef><c:f>` + esc(d.cells.Categories) + `</c:f><c:strCache><c:ptCount val="` + strconv.Itoa(len(d.cells.CategoryText)) + `"/>`)
	for i, t := range d.cells.CategoryText {
		if t != "" {
			b.WriteString(`<c:pt idx="` + strconv.Itoa(i) + `"><c:v>` + esc(t) + `</c:v></c:pt>`)
		}
	}
	return b.String() + `</c:strCache></c:strRef>`
}

func lastOf(v []float64) int {
	for i := len(v) - 1; i >= 0; i-- {
		if isNum(v[i]) {
			return i
		}
	}
	return -1
}

// chartXML writes a chart whose spec is filled, and the formulas of the hidden
// names it needs, if any.
func chartXML(spec ChartSpec, id int) (part string, focus focusNames) {
	d, title, plot := drawn(spec, id)
	d.keepPlot()
	legend := d.legend()
	in := `<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="` + frac(d.left/d.w) + `"/><c:y val="` + frac(d.top/d.h) +
		`"/><c:w val="` + frac((d.w-d.left-d.right)/d.w) + `"/><c:h val="` + frac((d.h-d.top-d.bottom)/d.h) + `"/></c:manualLayout></c:layout>`
	days := ""
	if spec.date1904 {
		days = `<c:date1904 val="1"/>`
	}
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" +
		`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` + days + `<c:roundedCorners val="0"/><c:chart>` +
		title + `<c:autoTitleDeleted val="0"/><c:plotArea>` + in + plot + `<c:spPr><a:noFill/>` + unlined + `</c:spPr></c:plotArea>` + legend +
		`<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr>` + solid(paper) + unlined + `</c:spPr>` + d.text(sizeText, false, inkSoft, "") + `</c:chartSpace>`, d.focus
}

// The least a plot can be read in, in pixels.
const leastWide, leastHigh = 60, 34

// roomLeft tells whether the words and numbers of a chart leave its plot any.
func (s *ChartSpec) roomLeft() bool {
	d, _, _ := drawn(*s, 0)
	return d.w-d.left-d.right >= leastWide && d.h-d.top-d.bottom >= leastHigh
}

// Alike is how many series beside the one that stands out share a grey with
// another and are told apart by nothing but the legend: 0 where they are few, or
// each has its name beside it.
func (s *ChartSpec) Alike() int {
	if s.Focus != FocusSeries || s.Rate > 0 || !slices.Contains([]string{"column", "bar", "area"}, s.Type) {
		return 0
	}
	greys := 3
	if s.Stacked {
		greys = len(quietShades)
	}
	if d, _, _ := drawn(*s, 0); d.spec.Legend && len(s.Series)-1 > greys {
		return len(s.Series) - 1
	}
	return 0
}

// keepPlot has a chart that got longer names since it was given its size keep
// some of a plot: what stands beside it gives way.
func (d *draw) keepPlot() {
	give := func(a, b *float64, whole, least float64) {
		if over := *a + *b + least - whole; over > 0 {
			k := max((whole-least)/(*a+*b), 0)
			*a, *b = *a*k, *b*k
		}
	}
	d.left, d.right, d.top, d.bottom = max(d.left, 0), max(d.right, 0), max(d.top, 0), max(d.bottom, 0)
	give(&d.left, &d.right, d.w, min(leastWide, d.w/2))
	give(&d.top, &d.bottom, d.h, min(leastHigh, d.h/2))
	d.keyTop = min(d.keyTop, d.h/2)
}

// drawn lays a chart out, and writes its title and its plot.
func drawn(spec ChartSpec, id int) (d *draw, title, plot string) {
	d = &draw{spec: spec.seen().inOrder(), cells: spec.seen(), whole: spec, id: id, w: float64(spec.Width), h: float64(spec.Height), accent: rgb(Palette[0]), face: spec.Font}
	if spec.Accent != "" {
		d.accent = spec.Accent
	}
	if d.face == "" {
		d.face = "+mn-lt"
	}
	title = d.title()
	d.left, d.right, d.bottom = 16, 16, 28
	switch spec.Type {
	case "line":
		plot = d.lines()
	case "area":
		plot = d.areas()
	case "pie":
		plot = d.pie()
	case "scatter":
		plot = d.scatter()
	default:
		plot = d.bars()
	}
	return d, title, plot
}

func (d *draw) title() string {
	wide := d.w - 40
	var b strings.Builder
	line := func(t string, size int, bold bool, ink string) {
		b.WriteString(`<a:p><a:pPr algn="l"><a:defRPr` + d.run(size, bold, ink) + `</a:defRPr></a:pPr><a:r><a:rPr lang="en-US"` + d.run(size, bold, ink) + `</a:rPr><a:t>` + esc(t) + `</a:t></a:r></a:p>`)
		d.top += pt(size) * 96 / 72 * 1.22
	}
	d.top = 14
	// Excel folds a title at some four fifths of the chart, and centres what
	// it folds in its own way: the lines are folded here.
	for _, t := range wrap(d.spec.head, sizeTitle, true, d.spec.Face, wide*0.8) {
		line(t, sizeTitle, true, inkStrong)
	}
	if d.spec.sub != "" {
		d.top += 1
		for _, t := range wrap(d.spec.sub, sizeSub, false, d.spec.Face, wide*0.8) {
			line(t, sizeSub, false, inkSoft)
		}
	}
	d.top += 14
	return `<c:title><c:tx><c:rich><a:bodyPr rot="0" anchor="t"/><a:lstStyle/>` + b.String() + `</c:rich></c:tx><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="` + frac(8/d.w) + `"/><c:y val="` + frac(6/d.h) + `"/></c:manualLayout></c:layout><c:overlay val="1"/></c:title>`
}

// cover is a second series over the bars or slices, in the grey of the rest:
// nothing as long as the one with the colour is the one the chart is about, and
// over all of them where someone has filtered or sorted the rows in Excel, or typed
// another name. Excel leaves a colour at its place, and it would say the wrong thing.
//
// The other series over it gives the colour back to the one the chart is about,
// where it is now (focusNames): after a filter or a sort in Excel too.
func (d *draw) cover(ref string, nth int, values []float64, shape, points, labels string) string {
	d.focus = focusFormulas(&d.whole)
	return d.ser(mark{of: 0, ref: ref, nth: nth, values: values, bar: d.spec.Type != "pie", bare: true, shape: shape, points: points, labels: labels})
}

// key makes room for a legend, on a line of its own under the title.
func (d *draw) key() {
	d.spec.Legend, d.keyTop = true, d.top-10
	d.top += 18 * float64(d.keyRows())
}

// keyWide is how wide the legend is on one line.
func (d *draw) keyWide() (all, most float64) {
	for _, s := range d.spec.Series {
		w := textWidth(s.Text, sizeText, false, d.spec.Face) + 32
		if d.spec.Rate > 0 || d.spec.Type == "line" {
			w += 24 // a line's key is longer
		}
		all, most = all+w, max(most, w)
	}
	return all, most
}

// keyRows is how many lines it takes: Excel leaves out what it has no room for.
func (d *draw) keyRows() int {
	all, most := d.keyWide()
	n := len(d.spec.Series)
	switch {
	case all <= d.w*0.95:
		return 1
	case most > d.w*0.45:
		return n
	}
	return min(int(math.Ceil(all/(d.w*0.8))), n)
}

func (d *draw) legend() string {
	if !d.spec.Legend {
		return ""
	}
	wide, _ := d.keyWide()
	var b strings.Builder
	b.WriteString(`<c:legend><c:legendPos val="t"/>`)
	for _, i := range d.hidden {
		b.WriteString(`<c:legendEntry><c:idx val="` + strconv.Itoa(i) + `"/><c:delete val="1"/></c:legendEntry>`)
	}
	b.WriteString(`<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="` + frac(6/d.w) + `"/><c:y val="` + frac((d.keyTop)/d.h) + `"/><c:w val="` + frac(min(wide/d.w, 0.95)) + `"/><c:h val="` + frac((2+18*float64(d.keyRows()))/d.h) + `"/></c:manualLayout></c:layout><c:overlay val="1"/>` + d.text(sizeText, false, inkSoft, "") + `</c:legend>`)
	return b.String()
}

// axis says how the axes look, given their ids.
type axis struct {
	cat, val            string
	grid, labels        bool // on the value axis
	deleted             bool // the value axis: its group is then on the other's scale
	catDeleted          bool
	horizontal, reverse bool
	date                bool
	far                 bool // the value axis stands at the far side
	mid                 bool // the first and last points are on the plot's edges
	fixed               bool // the grid's step is given
	rotated             bool
	least               bool // the value axis stands at the first category
	zero                bool // the category axis is a line at zero, unnamed
}

func (d *draw) axes(a axis) string {
	bool01 := map[bool]string{true: "1", false: "0"}
	catPos, valPos := "b", "l"
	if a.horizontal {
		catPos, valPos = "l", "b"
	}
	if a.far {
		valPos = "r"
	}
	orient := "minMax"
	if a.reverse {
		orient = "maxMin"
	}
	kind, format := "catAx", "General"
	linked := "1"
	a.date = d.spec.byDate
	if a.date {
		kind = "dateAx"
	}
	if d.spec.CategoryData != nil {
		format, linked = d.spec.CategoryFormat, "0"
	} else if d.spec.logical {
		format, linked = logicalFormat, "0"
	}
	line := `<a:ln w="9525">` + solid(axisInk) + `</a:ln>`
	skip := ""
	if d.spec.CategoryData != nil && !a.date {
		like := "Mar 26"
		if d.spec.TimeUnit == "" { // times of a day
			like = strings.NewReplacer("d", "28", "mmm", "Mar", "hh", "00", "mm", "00").Replace(d.spec.CategoryFormat)
		}
		if wide, band := textWidth(like, sizeText, false, d.spec.Face), (d.w-d.left-d.right)/float64(max(d.spec.Points, 1)); wide+4 > band && !a.horizontal {
			skip = `<c:tickLblSkip val="` + strconv.Itoa(int(math.Ceil((wide+4)/band))) + `"/>`
		}
	}
	offset := "100"
	if d.low {
		offset = "700"
	}
	body := `<a:bodyPr rot="0" vert="horz"/>`
	if a.rotated {
		body = `<a:bodyPr rot="-2700000" vert="horz"/>`
	}
	catPlace := "low"
	if a.zero {
		catPlace = "none"
	}
	var b strings.Builder
	b.WriteString(`<c:` + kind + `><c:axId val="` + a.cat + `"/><c:scaling><c:orientation val="` + orient + `"/></c:scaling><c:delete val="` + bool01[a.catDeleted] + `"/><c:axPos val="` + catPos +
		`"/><c:numFmt formatCode="` + esc(format) + `" sourceLinked="` + linked + `"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="` + catPlace + `"/><c:spPr>` + line + `</c:spPr>` +
		d.text(sizeText, false, inkSoft, body) + `<c:crossAx val="` + a.val + `"/><c:crosses val="autoZero"/>`)
	if a.date {
		b.WriteString(`<c:auto val="1"/><c:lblOffset val="100"/><c:baseTimeUnit val="` + d.spec.TimeUnit + `"/>` + d.dateStep())
	} else {
		b.WriteString(`<c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="` + offset + `"/>` + skip + `<c:noMultiLvlLbl val="1"/>`)
	}
	ends := d.fromZero
	if d.fixHi > d.fixLo {
		ends = `<c:max val="` + numText(d.fixHi) + `"/><c:min val="` + numText(d.fixLo) + `"/>`
	}
	b.WriteString(`</c:` + kind + `><c:valAx><c:axId val="` + a.val + `"/><c:scaling><c:orientation val="minMax"/>` + ends + `</c:scaling><c:delete val="` + bool01[a.deleted] + `"/><c:axPos val="` + valPos + `"/>`)
	if a.grid {
		b.WriteString(`<c:majorGridlines><c:spPr><a:ln w="9525">` + solid(gridInk) + `</a:ln></c:spPr></c:majorGridlines>`)
	}
	place := "none"
	if a.labels {
		place = "nextTo"
	}
	crosses, between := "autoZero", "between"
	if a.far || a.reverse && a.labels { // under bars that run from the top
		crosses = "max"
	}
	if a.least {
		crosses = "min"
	}
	if a.mid {
		between = "midCat"
	}
	b.WriteString(`<c:numFmt formatCode="` + esc(d.axisFormat) + `" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="` + place + `"/><c:spPr>` + unlined + `</c:spPr>` +
		d.text(sizeText, false, inkSoft, "") + `<c:crossAx val="` + a.cat + `"/><c:crosses val="` + crosses + `"/><c:crossBetween val="` + between + `"/>`)
	if a.fixed {
		b.WriteString(`<c:majorUnit val="` + numText(d.unit) + `"/>`)
	}
	return b.String() + `</c:valAx>`
}

// scale sets the value axis: a step that gives about four gridlines, not the
// ten Excel draws, and the range Excel then chooses.
// Bars and areas stand on zero (zero): what they cover is what is read off them. Excel
// starts them higher where all values lie within a sixth of the highest, so there the file
// says it, and only there: an axis with an end that is set shows nothing beyond it, and
// the cells may come to hold a loss.
func (d *draw) scale(lo, hi float64, zero bool) {
	if d.fromZero = ""; zero {
		d.standOnZero(lo, hi)
	}
	lo, hi = reachShown(lo, hi, zero)
	if hi == lo { // a flat line stands over zero, on a scale of its size
		if lo, hi = min(lo, 0), max(hi, 0); hi == lo {
			hi = 1
		}
	}
	span := hi - lo
	// No finer than the numbers beside it can tell apart.
	d.unit = max(niceStep(span/4), niceStep(max(math.Abs(lo), math.Abs(hi))/1000), d.leastStep(zero))
	d.lo, d.hi = lo, hi
	if hi > 0 {
		d.hi = math.Ceil((hi+span*0.05)/d.unit) * d.unit
	}
	if lo != 0 {
		d.lo = math.Floor((lo-span*0.05)/d.unit) * d.unit
	}
	d.axisFormat = d.spec.money(d.unit)
}

// standOnZero says in the file that the axis starts at zero, where Excel would start it
// elsewhere for ends of bars that reach from lo to hi.
func (d *draw) standOnZero(lo, hi float64) {
	least, most := d.reach(d.wholeData())
	switch {
	case lo > 0 && least >= 0 && hi-lo <= hi/6:
		d.fromZero = `<c:min val="0"/>`
	case hi < 0 && most <= 0 && hi-lo <= -lo/6:
		d.fromZero = `<c:max val="0"/>`
	}
}

// reachShown is what of the numbers an axis shows for those from lo to hi: zero too, where
// it has to or they are not all far from it.
func reachShown(lo, hi float64, zero bool) (float64, float64) {
	if zero || lo > 0 && (hi-lo) > hi/6 || lo <= 0 && hi >= 0 {
		return min(lo, 0), max(hi, 0)
	}
	return lo, hi
}

// leastStep is the least step of an axis under which some rows are hidden: the step
// is written in the file, and Excel would draw thousands of lines at it once the
// large ones are shown again.
func (d *draw) leastStep(zero bool) float64 {
	if d.whole.hidden == nil {
		return 0
	}
	lo, hi := d.reach(d.wholeData())
	if lo, hi = reachShown(lo, hi, zero); hi == lo {
		return 0
	}
	return niceStep((hi - lo) / 20)
}

// step sets the axis' step to about one in n of its reach, and the end Excel
// then gives it.
func (d *draw) step(n float64) {
	lo, hi := d.reach(d.data())
	lo, hi = min(lo, 0), max(hi, 0)
	if hi == lo {
		return
	}
	d.unit = max(niceStep((hi-lo)/n), d.leastStep(true))
	d.hi = math.Ceil((hi+(hi-lo)*0.05)/d.unit) * d.unit
	if lo < 0 {
		d.lo = math.Floor((lo-(hi-lo)*0.05)/d.unit) * d.unit
	}
}

func niceStep(v float64) float64 {
	p := math.Pow(10, math.Floor(math.Log10(v)))
	for _, k := range []float64{1, 2, 2.5, 5, 10} {
		if v <= k*p*1.001 {
			return k * p
		}
	}
	return 10 * p
}

// money is the number format of values in steps of unit, with the decimals
// the step needs, counted in what the chart says they are (see fill).
func (s ChartSpec) money(unit float64) string {
	div, by := s.div, map[float64]string{1e3: ",", 1e6: ",,", 1e9: ",,,"}[s.div]
	if s.percent {
		div, by = 0.01, ""
	}
	dec := 0
	for u := unit / max(div, 0.01); dec < 12 && math.Abs(u-math.Round(u)) > 1e-6*min(u, 1); dec++ {
		u *= 10
	}
	f := "#,##0"
	if dec > 0 {
		f += "." + strings.Repeat("0", dec)
	}
	f += by
	if s.percent {
		return f + "%;-" + f + "%;0%"
	}
	quoted := func(t string) string {
		if t == "" {
			return ""
		}
		return `"` + t + `"`
	}
	f = quoted(s.pre) + f + quoted(s.post)
	return f + ";-" + f + ";0"
}

// valueFormat is the format of the numbers written at the marks: three
// figures of the largest.
func (d *draw) valueFormat(peak float64) string {
	step := 1.0
	if peak > 0 {
		step = math.Pow(10, math.Floor(math.Log10(peak))-2)
	}
	if d.spec.percent {
		if peak >= 0.01 {
			step = max(step, 0.001)
		} else { // rates of a few in ten thousand: two figures of the largest
			step *= 10
		}
		if peak >= 0.1 && d.spec.decimals <= 2 {
			step = 0.01
		}
	} else if d.spec.div == 1 {
		step = max(step, math.Pow(10, -float64(d.spec.decimals))) // no more than the cells hold
	}
	// Nor zeros at the end of every figure.
	unit := d.spec.div
	if d.spec.percent {
		unit = 0.01
	}
	all := d.spec.Series
	if d.spec.Rate > 0 {
		all = all[:1]
		if d.spec.percent {
			all = d.spec.Series[1:]
		}
	}
	whole := func(step float64) bool {
		for _, s := range all {
			for _, v := range s.Data {
				if k := v / step; isNum(v) && math.Abs(k-math.Round(k)) > 1e-6*max(1, math.Abs(k)) {
					return false
				}
			}
		}
		return true
	}
	for step < unit && whole(step*10) {
		step *= 10
	}
	return d.spec.money(step)
}

func (d *draw) reach(all [][]float64) (lo, hi float64) {
	first := true
	for _, s := range all {
		for _, v := range s {
			if !isNum(v) {
				continue
			}
			if first {
				lo, hi, first = v, v, false
			}
			lo, hi = min(lo, v), max(hi, v)
		}
	}
	return
}

// wholeData are the numbers of all points, those out of sight too.
func (d *draw) wholeData() (all [][]float64) {
	for _, s := range d.whole.Series {
		all = append(all, s.Data)
	}
	return
}

func (d *draw) data() (all [][]float64) {
	for _, s := range d.spec.Series {
		all = append(all, s.Data)
	}
	return
}

const smoothNone = `<c:marker><c:symbol val="none"/></c:marker>`

func stroke(color string, px float64) string {
	return `<a:ln w="` + emu(px) + `" cap="rnd">` + solid(color) + `<a:round/></a:ln>`
}

// spread moves labels, each at a height, up and down until none lies on
// another, and says by how much.
func (d *draw) spread(ls []label, height func(i int) float64) {
	const line = 15.0
	var order []int
	for i, l := range ls {
		if l.at >= 0 {
			order = append(order, i)
		}
	}
	slices.SortStableFunc(order, func(a, b int) int { return cmp.Compare(height(a), height(b)) })
	want := make([]float64, len(order))
	for k, i := range order {
		want[k] = height(i)
	}
	low := d.h - d.bottom - 6 // the last stays over the axis' own words
	for range 80 {
		for k := 1; k < len(want); k++ {
			if gap := want[k] - want[k-1]; gap < line {
				want[k-1] -= (line - gap) / 2
				want[k] += (line - gap) / 2
			}
		}
		if n := len(want); n > 0 && want[n-1] > low {
			want[n-1] = low
		}
	}
	for k, i := range order {
		ls[i].dy = want[k] - height(i)
	}
}

// yOf is how far down the chart a value stands.
func (d *draw) yOf(v float64) float64 {
	return d.top + (d.h-d.top-d.bottom)*(d.hi-v)/(d.hi-d.lo)
}

// labelWide is how wide the label of a series is.
func (d *draw) labelWide(i int, l label) float64 {
	t := ""
	if l.name {
		t = d.spec.Series[i].Text
	}
	if l.value && l.at >= 0 {
		if t != "" {
			t += "  "
		}
		t += FormatNumber(d.spec.Series[i].Data[l.at], l.format)
	}
	return textWidth(t, sizeText, l.bold, d.spec.Face)
}

func (d *draw) peak() float64 {
	lo, hi := d.reach(d.data())
	return max(math.Abs(lo), math.Abs(hi))
}

// valueRoom is the room the value axis' labels need.
func (d *draw) valueRoom() float64 {
	wide := 0.0
	for v := d.lo; v <= d.hi+d.unit/2; v += d.unit {
		wide = max(wide, textWidth(FormatNumber(v, d.axisFormat), sizeText, false, d.spec.Face))
	}
	return wide + 26
}

// quiet tells whether a series is there for comparison only.
func (d *draw) quiet(i int) bool {
	return d.spec.Focus == FocusSeries && i != d.spec.FocusSeries || d.spec.Against == i+1
}

func (d *draw) lead() int {
	if d.spec.Focus == FocusSeries {
		return d.spec.FocusSeries
	}
	return -1
}

func (d *draw) lines() string {
	s := d.spec
	lo, hi := d.reach(d.data())
	d.scale(lo, hi, false)
	vf := d.valueFormat(d.peak())
	var order []int // the quiet ones first, under the rest
	for i := range s.Series {
		if d.quiet(i) {
			order = append(order, i)
		}
	}
	for i := range s.Series {
		if !d.quiet(i) {
			order = append(order, i)
		}
	}
	paints, paint := map[int]int{}, 0
	for i := range s.Series {
		if !d.quiet(i) {
			paints[i] = paint
			paint++
		}
	}
	ends := make([]label, len(s.Series))
	wide, beside := 0.0, len(s.Series) > 1
	for _, sr := range s.Series {
		if beside && textWidth(sr.Text, sizeText, true, s.Face) > d.w*0.4 { // no room beside the plot
			d.key()
			beside = false
		}
	}
	for i, sr := range s.Series {
		loud := !d.quiet(i)
		l := label{pos: "r", at: lastOf(sr.Data), name: beside, format: vf, ink: inkSoft, inset: 6,
			value: loud && len(s.Series) <= 4 || paint == 1 && loud, bold: loud && paint == 1}
		if loud {
			l.ink = d.inkFor(paints[i])
		}
		ends[i] = l
		wide = max(wide, d.labelWide(i, l)+l.inset)
	}
	d.left = d.valueRoom()
	d.right = max(wide+22-d.halfBand(), 16)
	d.spread(ends, func(i int) float64 { return d.yOf(s.Series[i].Data[ends[i].at]) })
	var b strings.Builder
	for _, i := range order {
		shape := stroke(d.color(paints[i]), 2.5)
		if d.quiet(i) {
			shape = stroke(quietLine, 1.75)
			if s.Against == i+1 {
				shape = `<a:ln w="` + emu(1.75) + `" cap="flat">` + solid(axisInk) + `<a:prstDash val="sysDash"/><a:round/></a:ln>`
			}
		}
		ls := []label{ends[i]}
		if s.Focus == FocusCategory && !d.quiet(i) {
			at := s.FocusAt
			if at != ends[i].at {
				ls[0].bold, ls[0].ink = false, inkSoft
			}
			if at < 0 || at == ends[i].at { // out of sight, or at the end: it is known when that is so no more
				at = asidePoint + d.whole.FocusAt
			}
			ls = append(ls, d.loud(label{pos: "t", at: at, format: vf, value: true}))
		}
		b.WriteString(d.ser(mark{of: i, shape: shape, marker: smoothNone, smooth: true, labels: d.labelsAt(ls...)}))
	}
	return `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>` + b.String() + `<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>` +
		d.axes(axis{cat: "1", val: "2", grid: true, labels: true, fixed: true})
}

// halfBand is about how far the last point stands from the plot's edge.
func (d *draw) halfBand() float64 {
	return min((d.w-d.left-120)/float64(max(d.spec.Points, 1))/2, 30)
}

func (d *draw) areas() string {
	s := d.spec
	if s.Stacked {
		return d.stack("area")
	}
	lo, hi := d.reach(d.data())
	d.scale(lo, hi, true)
	vf := d.valueFormat(d.peak())
	end := label{pos: "r", at: lastOf(s.Series[0].Data), value: true, bold: true, ink: d.inkFor(0), format: vf, inset: 6}
	d.left = d.valueRoom()
	d.right = d.labelWide(0, end) + end.inset + 20
	wash := strings.Replace(d.accent, "/>", `><a:alpha val="14000"/></a:srgbClr>`, 1)
	if strings.Contains(d.accent, "schemeClr") {
		wash = strings.Replace(d.accent, "/>", `><a:alpha val="14000"/></a:schemeClr>`, 1)
	}
	return `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>` + d.ser(mark{of: 0, shape: solid(wash) + unlined}) + `<c:axId val="1"/><c:axId val="2"/></c:areaChart>` +
		`<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>` + d.ser(mark{of: 0, edge: true, shape: stroke(d.accent, 2.5), marker: smoothNone, smooth: true, labels: d.labelsAt(end)}) +
		`<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>` + d.axes(axis{cat: "1", val: "2", grid: true, labels: true, fixed: true, mid: true})
}

// shades are the parts of a whole: one hue, from dark to light.
func (d *draw) shades(n int) []string {
	if n > 6 {
		var out []string
		for i := range n {
			out = append(out, d.color(i))
		}
		return out
	}
	hex := Palette[0]
	if d.spec.AccentHex != "" {
		hex = d.spec.AccentHex
	}
	steps := []float64{-0.26, 0, 0.26, 0.5, 0.7, 0.85}
	if n <= 3 {
		steps = []float64{0, 0.43, 0.74}
	}
	var out []string
	for _, k := range steps[:n] {
		if k == 0 {
			out = append(out, d.accent)
		} else {
			out = append(out, rgb(mixed(hex, k)))
		}
	}
	return out
}

// even are colours for series of which none stands out: each its own, all as
// strong, and calmer than one that would.
func (d *draw) even(n int) (out []string) {
	for i := range n {
		hex := Palette[i%len(Palette)]
		if i == 0 && d.spec.AccentHex != "" {
			hex = d.spec.AccentHex
		}
		out = append(out, rgb(mixed(hex, 0.28)))
	}
	return out
}

// mixed is a colour with a part of white in it, or of black where the part is
// negative.
func mixed(hex string, part float64) string {
	v, _ := strconv.ParseUint(hex, 16, 32)
	to := 255.0
	if part < 0 {
		to, part = 0, -part
	}
	c := func(shift uint) int {
		x := float64(v >> shift & 255)
		return int(math.Round(x + (to-x)*part))
	}
	return fmt.Sprintf("%02X%02X%02X", c(16), c(8), c(0))
}

func (d *draw) barGroup(sers, group, dir string, gap, overlap int, cat, val string) string {
	return `<c:barChart><c:barDir val="` + dir + `"/><c:grouping val="` + group + `"/><c:varyColors val="0"/>` + sers + `<c:gapWidth val="` + strconv.Itoa(gap) + `"/><c:overlap val="` + strconv.Itoa(overlap) +
		`"/><c:axId val="` + cat + `"/><c:axId val="` + val + `"/></c:barChart>`
}

// catRoom is the room categories need beside (bars) or under (columns) the
// plot, and whether they have to stand aslant.
func (d *draw) catRoom(horizontal bool) (room float64, aslant bool) {
	s := d.spec
	wide, word, lines := 0.0, 0.0, 1
	band := (d.w - d.left - d.right) / float64(max(s.Points, 1))
	for _, t := range s.CategoryText {
		wide = max(wide, textWidth(t, sizeText, false, s.Face))
		for _, w := range strings.Fields(t) {
			word = max(word, textWidth(w, sizeText, false, s.Face))
		}
		lines = max(lines, len(wrap(t, sizeText, false, s.Face, band-6)))
	}
	if horizontal {
		return min(wide, d.w*0.4) + 26, false
	}
	switch {
	case s.CategoryData != nil || wide <= band-4:
		return 28, false
	case word <= band-4 && lines <= 3:
		return 14 + 15*float64(lines), false
	}
	return min(wide*0.72, d.h*0.3) + 22, true
}

// gap is the room between bars, as a part of a bar, for bars of a good width.
func (d *draw) gap(horizontal bool, bars float64, most float64) int {
	plot := d.w - d.left - d.right
	if horizontal {
		plot = d.h - d.top - d.bottom
	}
	band := plot / float64(max(d.spec.Points, 1))
	thick := min(band/1.45, most*bars)
	return int(min(max((band/thick-1)*bars*100, 38), 500))
}

func (d *draw) bars() string {
	s := d.spec
	if s.Stacked {
		return d.stack(s.Type)
	}
	if s.Rate > 0 {
		return d.rate()
	}
	horizontal := s.Type == "bar"
	dir := "col"
	most := 64.0
	if horizontal {
		dir, most = "bar", 26
		d.bottom = 14
	}
	lo, hi := d.reach(d.data())
	d.scale(lo, hi, true)
	vf := d.valueFormat(d.peak())
	if len(s.Series) > 1 {
		d.key()
	}
	valueWide := d.widest(vf, []float64{lo, hi}, true)
	// Every bar says its value where there is room for the numbers and they
	// are few enough to read as a chart; else an axis does.
	slot := (d.w - 90) / float64(max(s.Points, 1))
	bars := float64(len(s.Series))
	if s.Against > 0 {
		bars--
	}
	said := valueWide+6 <= slot/max(bars, 1) && bars*float64(s.Points) <= 12
	if horizontal {
		said = bars <= 2
	}
	aslant := false
	if horizontal {
		d.left, _ = d.catRoom(true)
		d.step(10)
		if lo < 0 {
			d.left += valueWide // the numbers of bars that go left
		}
		// The longest bar ends short of the plot's edge: its number needs only
		// the room that is left over.
		over := (d.hi - max(hi, 0)) / (d.hi - d.lo)
		d.right = max((valueWide+10-over*(d.w-d.left-18))/(1-over)+18, 18)
		if !said {
			d.right, d.bottom = 24, 28
		}
	} else {
		if !said {
			d.left = d.valueRoom()
		}
		d.bottom, aslant = d.catRoom(false)
		if said {
			d.top += 14
			if lo < 0 {
				d.low = true
				d.bottom += 18
			}
		}
	}
	single := len(s.Series) == 1
	colors := []string{d.accent}
	if s.Focus == FocusNone && s.Against == 0 && !single {
		// None of them is what the chart is about: calmer than what is.
		colors = d.even(len(s.Series))
	}
	var plan, main strings.Builder
	paint, quiet := 0, 0
	greys := []string{quietBar}
	if len(s.Series) > 2 && s.Focus == FocusSeries { // told apart in the legend
		greys = []string{quietDeep, quietShades[1]}
		if len(s.Series) > 3 {
			greys = []string{quietDeep, quietBar, quietShades[1]}
		}
	}
	order := make([]int, len(s.Series))
	for i := range order {
		order[i] = i
	}
	if s.Against > 0 { // drawn first, and so behind
		order = append([]int{s.Against - 1}, slices.DeleteFunc(order, func(i int) bool { return i == s.Against-1 })...)
	}
	for _, i := range order {
		if s.Against == i+1 {
			plan.WriteString(d.ser(mark{of: i, bar: true, shape: solid(planBar) + unlined}))
			continue
		}
		m := mark{of: i, bar: true, shape: solid(colors[paint%len(colors)]) + unlined}
		l := label{pos: "outEnd", format: vf, ink: inkSoft, value: true}
		switch {
		case s.Focus == FocusCategory:
			m.shape = solid(quietBar) + unlined
			if s.FocusAt < 0 {
				break
			}
			m.points = `<c:dPt><c:idx val="` + strconv.Itoa(s.FocusAt) + `"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr>` + solid(d.accent) + unlined + `</c:spPr></c:dPt>`
		case d.quiet(i):
			m.shape = solid(greys[quiet%len(greys)]) + unlined
			quiet++
		case single:
			m.invert = Negative
			paint++
		default:
			paint++
			if d.lead() == i {
				l = d.loud(l)
			}
		}
		if said || d.lead() == i && valueWide+6 <= slot/max(bars, 1)*1.4 {
			m.labels = d.labels(l)
			if s.Focus == FocusCategory && s.FocusAt >= 0 {
				m.labels = d.labelsBut(l, s.FocusAt)
			}
		}
		main.WriteString(d.ser(m))
	}
	if s.Focus == FocusCategory {
		d.hidden = append(d.hidden, d.n, d.n+1)
		over, bold := "", ""
		if said { // a plain figure over the bold one, and a bold one where the colour is
			hidden, _, _ := cutLast(vf, ";")
			l := label{pos: "outEnd", at: s.FocusAt, format: hidden + ";", ink: inkSoft, value: true, boxed: true}
			over, bold = d.labelsAt(l), d.labels(d.loud(l))
		}
		none := make([]float64, s.Points)
		main.WriteString(d.cover(s.focusRef(d.id), 0, none, solid(quietBar)+unlined, "", over))
		main.WriteString(d.cover(s.followRef(d.id), 1, none, solid(d.accent)+unlined, "", bold))
	}
	a := axis{cat: "1", val: "2", deleted: said, grid: !said, labels: !said, horizontal: horizontal, reverse: horizontal, fixed: true, rotated: aslant}
	if s.Against > 0 {
		wide := d.gap(horizontal, 1, most)
		thin := int((float64(100+wide)/0.56 - 100))
		overlap := 0
		if s.Focus == FocusCategory {
			overlap = 100
		}
		b := axis{cat: "3", val: "4", deleted: true, catDeleted: true, horizontal: horizontal, reverse: horizontal, far: true}
		return d.barGroup(plan.String(), "clustered", dir, wide, 0, "1", "2") + d.barGroup(main.String(), "clustered", dir, min(thin, 500), overlap, "3", "4") + d.axes(a) + d.axes(b)
	}
	overlap := 0
	if s.Focus == FocusCategory {
		overlap = 100
		bars = 1
	} else if bars > 1 {
		overlap = -6
	}
	return d.barGroup(main.String(), "clustered", dir, d.gap(horizontal, bars, most), overlap, "1", "2") + d.axes(a)
}

// stack draws parts of a whole on each other, each named beside the last of
// its own.
func (d *draw) stack(kind string) string {
	s := d.spec
	n := len(s.Series)
	horizontal, area := kind == "bar", kind == "area"
	sum := make([]float64, s.Points)
	below := make([]float64, n) // of each part, at the last point
	last := s.Points - 1
	whole := true // no part below zero
	lo, hi := 0.0, 0.0
	var ends []float64
	for k := range sum {
		neg, pos := 0.0, 0.0
		for i, sr := range s.Series {
			if k == last {
				below[i] = pos
			}
			if v := sr.Data[k]; isNum(v) {
				neg, pos = neg+min(v, 0), pos+max(v, 0)
				if ends = append(ends, pos); v < 0 {
					ends[len(ends)-1] = neg
				}
				whole = whole && v >= 0
			}
		}
		lo, hi = min(lo, neg), max(hi, pos)
	}
	d.scale(lo, hi, true)
	d.standOnZero(d.reach([][]float64{ends})) // Excel looks at where each part ends
	vf := d.valueFormat(d.peak())
	shades := d.shades(n)
	if s.Focus == FocusSeries {
		quiet := 0
		for i := range shades {
			if i != s.FocusSeries { // neighbours differ
				shades[i] = quietShades[quiet%2]
				quiet++
			}
		}
		shades[s.FocusSeries] = d.accent
	} else {
		shades = d.even(n) // none of them is what the chart is about
	}
	d.left = d.valueRoom()
	names := make([]label, n)
	wide := 0.0
	for i := range names {
		lead := d.lead() == i
		names[i] = label{pos: "ctr", at: last, name: true, value: lead, ink: inkSoft, format: vf}
		if area {
			names[i].pos = ""
		}
		if lead {
			names[i] = d.loud(names[i])
		}
		wide = max(wide, d.labelWide(i, names[i]))
	}
	// Named at the side where every part there is thick enough for its name.
	side := whole && !horizontal && wide < d.w*0.3
	for i := range s.Series {
		if v := s.Series[i].Data[last]; !isNum(v) || v/(d.hi-d.lo)*(d.h-d.top-60) < 12 {
			side = false
		}
	}
	if !side {
		d.key()
	}
	aslant := false
	gap := 0
	if horizontal {
		d.left, _ = d.catRoom(true)
		d.right, d.bottom = 24, 28
		gap = d.gap(true, 1, 26)
	} else {
		if side {
			d.right = wide + 26
		}
		d.bottom, aslant = d.catRoom(false)
		gap = d.gap(false, 1, 64)
	}
	if side {
		off := 0.0 // from the middle of a column to its side
		if !area {
			off = (d.w - d.left - d.right) / float64(s.Points) / (1 + float64(gap)/100) / 2
			d.right -= min((d.w-d.left-d.right)/float64(s.Points)/2-off, 12)
		}
		for i := range names {
			names[i].dx = off + 9 + d.labelWide(i, names[i])/2
		}
		d.spread(names, func(i int) float64 { return d.yOf(below[i] + s.Series[i].Data[last]/2) })
	}
	line := `<a:ln w="` + emu(1.25) + `">` + solid(paper) + `</a:ln>`
	var b strings.Builder
	for i := range s.Series {
		m := mark{of: i, bar: !area, shape: solid(shades[i]) + line}
		if side {
			m.labels = d.labelsAt(names[i])
		}
		b.WriteString(d.ser(m))
	}
	a := axis{cat: "1", val: "2", grid: true, labels: true, fixed: true, horizontal: horizontal, reverse: horizontal, mid: area, rotated: aslant}
	if area {
		return `<c:areaChart><c:grouping val="stacked"/><c:varyColors val="0"/>` + b.String() + `<c:axId val="1"/><c:axId val="2"/></c:areaChart>` + d.axes(a)
	}
	dir := "col"
	if horizontal {
		dir = "bar"
	}
	return d.barGroup(b.String(), "stacked", dir, gap, 100, "1", "2") + d.axes(a)
}

var quietShades = []string{quietBar, `<a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr>`}

// telling are the points of a course worth a figure: where it began, where it
// is now, and where it turned. All of them, where they are few. Two closer
// than apart leave the later one.
func telling(v []float64, apart int) []int {
	var all []int
	for i, x := range v {
		if isNum(x) {
			all = append(all, i)
		}
	}
	if len(all) <= 6 && apart <= 1 {
		return all
	}
	if len(all) < 2 {
		return all
	}
	first, last := all[0], all[len(all)-1]
	lo, hi := first, first
	for _, i := range all {
		if v[i] < v[lo] {
			lo = i
		}
		if v[i] > v[hi] {
			hi = i
		}
	}
	out := []int{last}
	near := func(i int) bool {
		return slices.ContainsFunc(out, func(o int) bool { return max(o-i, i-o) < apart })
	}
	span := v[hi] - v[lo]
	turns := []int{lo, hi}
	if v[hi]-max(v[first], v[last]) > min(v[first], v[last])-v[lo] {
		turns = []int{hi, lo}
	}
	for k, i := range turns {
		ends := []float64{min(v[first], v[last]) - v[i], v[i] - max(v[first], v[last])}
		if i != first && i != last && max(ends[0], ends[1]) > span*[]float64{0.05, 0.25}[k] && !near(i) {
			out = append(out, i)
		}
	}
	if !near(first) {
		out = append(out, first)
	}
	slices.Sort(out)
	return out
}

// rate draws a measure as columns and its percentage as a line in a band of
// its own above them. Neither shows an axis: the figures that tell the course
// are written, both of the same months. The two scales are set so that the
// bands keep apart; an edit sets them anew.
func (d *draw) rate() string {
	s := d.spec
	col, pct := s.Series[0], s.Series[1]
	if s.Subtitle != "" {
		d.key()
	}
	d.bottom, _ = d.catRoom(false)
	// The ends of the bands are written in the file: they hold what is out of sight too.
	lo, hi := d.reach([][]float64{d.whole.Series[0].Data})
	plo, phi := d.reach([][]float64{d.whole.Series[1].Data})
	vf := d.valueFormat(max(math.Abs(lo), math.Abs(hi)))
	ps := *d
	ps.spec.percent, ps.spec.decimals = true, s.rateDecimals
	pf := ps.valueFormat(max(math.Abs(plo), math.Abs(phi)))
	below := plo < 0 // its zero is shown
	if below {
		d.left += textWidth("0%", sizeText, false, s.Face) + 6
	}
	slot := (d.w - d.left - d.right) / float64(max(s.Points, 1))
	lead := 1 // the percentage stands out, unless the other is asked for
	if s.Focus == FocusSeries {
		lead = s.FocusSeries
	}
	apart := int(math.Ceil((max(d.widest(vf, col.Data, true), d.widest(pf, pct.Data, true)) + 6) / slot))
	at := telling(s.Series[lead].Data, apart)
	shapes := []string{solid(quietBar), stroke(d.accent, 2.5)}
	if lead == 0 {
		shapes = []string{solid(d.accent), stroke(axisInk, 2)}
	}
	lo = min(lo, 0) * 1.2
	hi = max(hi, 0)
	if hi == lo {
		hi = 1
	}
	band := 0.17
	if below {
		plo, phi, band = min(plo, 0), max(phi, 0), 0.21
	}
	each := max(phi-plo, 0.25*math.Abs(phi), 0.001) / band // of the scale, from the bottom to the top
	pstep := niceStep(each * band / 2)
	pLo, pHi := math.Floor((phi-0.9*each)/pstep)*pstep, phi+0.1*each
	trough := func(k int) bool {
		v := pct.Data
		return k > 0 && k < len(v)-1 && v[k] < v[k-1] && v[k] < v[k+1]
	}
	// The bars have the lower part, less of it where a figure under the line
	// would stand on one over a bar.
	high, share := d.h-d.top-d.bottom, 0.6
	lineAt := func(k int) float64 { return d.top + (pHi-pct.Data[k])/(pHi-pLo)*high }
	barAt := func(k int) float64 { return d.top + (1-share*(max(col.Data[k], 0)-lo)/(hi-lo))*high }
	// On a chart so low that one under the line would hang below the plot, it is
	// left out.
	lined := slices.DeleteFunc(slices.Clone(at), func(k int) bool {
		return !isNum(pct.Data[k]) || trough(k) && lineAt(k)+27 > d.h-d.bottom+4
	})
	// figures are the labels as they stand in Excel, those of the line first.
	figures := func(bars []int) (out []labelBox) {
		for _, k := range lined {
			b := labelBox{at: k, x: d.left + (float64(k)+0.5)*slot, y: lineAt(k) - 16, w: textWidth(FormatNumber(pct.Data[k], pf), sizeText, lead == 1, s.Face) + 4, h: 16, loud: true}
			if trough(k) {
				b.y += 35
			}
			out = append(out, b)
		}
		for _, k := range bars {
			if isNum(col.Data[k]) {
				out = append(out, labelBox{at: k, x: d.left + (float64(k)+0.5)*slot, y: barAt(k) - 13, w: textWidth(FormatNumber(col.Data[k], vf), sizeText, lead == 0, s.Face) + 4, h: 16})
			}
		}
		return out
	}
	// free tells whether a bar's figure stands clear of the line, and of its
	// figures; and theirs of the bars.
	free := func(b labelBox) bool {
		for i, v := range pct.Data {
			if x := d.left + (float64(i)+0.5)*slot; isNum(v) && math.Abs(x-b.x) < b.w/2+slot/2 && lineAt(i)+3 > b.y-b.h/2 {
				return false
			}
		}
		for _, o := range figures(nil) {
			if x, y := b.over(o); x > 0 && y > 0 {
				return false
			}
		}
		return true
	}
	clear := func() bool {
		for _, b := range figures(at) {
			if !b.loud && !free(b) {
				return false
			}
			for k := range col.Data {
				if x := d.left + (float64(k)+0.5)*slot; b.loud && isNum(col.Data[k]) && math.Abs(x-b.x) < b.w/2+slot*0.4 && barAt(k) < b.y+b.h/2 {
					return false
				}
			}
		}
		return true
	}
	for share > 0.3 && !clear() {
		share -= 0.02
	}
	// On a chart too low for both, the bars leave out the figures in the way.
	figured := slices.DeleteFunc(slices.Clone(at), func(k int) bool {
		for _, b := range figures([]int{k}) {
			if !b.loud && !free(b) {
				return true
			}
		}
		return false
	})
	d.names = figures(figured)
	said := [2]string{}
	for i, f := range []string{vf, pf} {
		var ls []label
		for _, k := range at {
			if !isNum(s.Series[i].Data[k]) || !slices.Contains([][]int{figured, lined}[i], k) {
				continue
			}
			l := label{pos: []string{"outEnd", "t"}[i], at: k, format: f, value: true, ink: inkSoft}
			if i == 1 && trough(k) {
				l.pos = "b" // under a trough, not in it
			}
			if i == lead {
				l = d.loud(l)
			}
			ls = append(ls, l)
		}
		said[i] = d.labelsAt(ls...)
	}
	d.axisFormat, d.unit = vf, niceStep((hi-lo)/4)
	d.fixLo, d.fixHi = lo, lo+(hi-lo)/share
	bars := d.barGroup(d.ser(mark{of: 0, bar: true, shape: shapes[0] + unlined, labels: said[0]}), "clustered", "col", d.gap(false, 1, 64), 0, "1", "2") // its axes come after both groups
	axes := d.axes(axis{cat: "1", val: "2"})
	line := `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>` + d.ser(mark{of: 1, shape: shapes[1], marker: smoothNone, smooth: true, labels: said[1]}) +
		`<c:marker val="1"/><c:axId val="3"/><c:axId val="4"/></c:lineChart>`
	d.unit, d.fixLo, d.fixHi, d.axisFormat = pstep, pLo, pHi, `;;0%`
	return bars + line + axes + d.axes(axis{cat: "3", val: "4", catDeleted: !below, zero: true, labels: below, fixed: true, far: !below, least: below})
}

func (d *draw) pie() string {
	s := d.spec
	d.bottom = 42
	d.top += 20
	names := 0.0 // beside it
	for _, t := range s.CategoryText {
		names = max(names, min(textWidth(t, sizeText, true, s.Face)+16, d.w*0.3))
	}
	size := max(min(d.h-d.top-d.bottom, d.w-2*names), 0)
	d.bottom = d.h - d.top - size
	d.left = (d.w - size) / 2
	d.right = d.left
	focused := s.Focus == FocusCategory
	slice := func(i int, c string) string {
		return `<c:dPt><c:idx val="` + strconv.Itoa(i) + `"/><c:bubble3D val="0"/><c:spPr>` + solid(c) + `<a:ln w="` + emu(1.75) + `">` + solid(paper) + `</a:ln></c:spPr></c:dPt>`
	}
	var pts strings.Builder
	for i, c := range d.shades(max(s.Points, 1)) {
		if focused {
			c = d.quietSlice(i)
			if i == s.FocusAt {
				c = d.accent
			}
		}
		pts.WriteString(slice(i, c))
	}
	body := func(l label) string {
		return `<c:numFmt formatCode="0%" sourceLinked="0"/><c:spPr><a:noFill/>` + unlined + `</c:spPr>` + d.text(sizeText, l.bold, l.ink, "") +
			`<c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:separator>` + "\n" + `</c:separator>`
	}
	d.names = d.sliceNames(size / 2)
	named := func(loud bool) string {
		b := `<c:dLbls>`
		for _, n := range d.names {
			l := label{ink: inkSoft}
			if n.loud && loud {
				l = d.loud(l)
			}
			if n.loud || n.moved() {
				b += `<c:dLbl><c:idx val="` + strconv.Itoa(n.at) + `"/>` + d.layout(n.x-n.x0, n.y-n.y0) + body(l) + `</c:dLbl>`
			}
		}
		return b + body(label{ink: inkSoft}) + `<c:showLeaderLines val="0"/></c:dLbls>`
	}
	labels := named(true)
	const end = `<c:firstSliceAng val="0"/></c:pieChart>`
	pie := `<c:pieChart><c:varyColors val="1"/>` + d.ser(mark{of: 0, shape: solid(quietBar), points: pts.String(), labels: labels}) + end
	if !focused {
		return pie
	}
	over := func(ser string) string { return `<c:pieChart><c:varyColors val="0"/>` + ser + end }
	edge := `<a:ln w="` + emu(1.75) + `">` + solid(paper) + `</a:ln>`
	if !focusFormulas(&d.whole).sure {
		return pie + over(d.cover(s.focusRef(d.id), 0, []float64{0}, solid(quietBar)+edge, "", "")) +
			over(d.cover(s.followRef(d.id), 1, []float64{0}, `<a:noFill/>`+unlined, "", ""))
	}
	// The same pie in grey, and the slice that stands out: their names lie over
	// those under them.
	boxed := func(labels string) string {
		return strings.ReplaceAll(labels, `<c:spPr><a:noFill/>`, `<c:spPr>`+solid(paper))
	}
	labelled := func(ser, cats string) string {
		return strings.Replace(ser, `<c:val>`, `<c:cat>`+cats+`</c:cat><c:val>`, 1)
	}
	var quiet strings.Builder
	for i := range s.Points {
		quiet.WriteString(slice(i, d.quietSlice(i)))
	}
	cover := labelled(d.cover(s.focusRef(d.id), 0, s.Series[0].Data, solid(quietBar)+edge, quiet.String(), boxed(named(false))), d.categories())
	parts := []float64{0}
	if s.FocusAt >= 0 {
		parts = make([]float64, 3)
		for i, v := range s.Series[0].Data {
			if isNum(v) {
				parts[1+cmp.Compare(i, s.FocusAt)] += v
			}
		}
	}
	at := ""
	for _, n := range d.names {
		if n.loud {
			at = d.layout(n.x-n.x0, n.y-n.y0)
		}
	}
	one := `<c:dLbls><c:dLbl><c:idx val="1"/>` + at + boxed(body(d.loud(label{}))) + `</c:dLbl>` + shows(false, false) + `</c:dLbls>`
	follow := labelled(d.cover(s.followRef(d.id), 1, parts, `<a:noFill/>`+unlined, slice(1, d.accent), one),
		`<c:strLit><c:ptCount val="3"/><c:pt idx="1"><c:v>`+esc(d.whole.CategoryText[d.whole.FocusAt])+`</c:v></c:pt></c:strLit>`)
	return pie + over(cover) + over(follow)
}

// quietSlice is the grey of a slice that does not stand out: another than its
// neighbours'.
func (d *draw) quietSlice(i int) string {
	if i == d.spec.Points-1 && i%2 == 0 && i > 0 { // next to the first
		return quietDeep
	}
	return quietShades[i%2]
}

// labelBox is a label where it stands: its middle, where Excel would put it (x0,
// y0), and its size, in pixels.
type labelBox struct {
	at           int
	x, y, x0, y0 float64
	w, h         float64
	loud         bool
}

func (b labelBox) moved() bool { return math.Abs(b.x-b.x0) >= 1 || math.Abs(b.y-b.y0) >= 1 }

// over is how far two boxes lie on each other, across and down; not at all
// where either is 0 or less.
func (b labelBox) over(o labelBox) (x, y float64) {
	return (b.w+o.w)/2 - math.Abs(b.x-o.x), (b.h+o.h)/2 - math.Abs(b.y-o.y)
}

// BesideSlice is how far from the edge of a pie, in the middle of a slice at
// an angle, Excel puts the middle of a label as wide and high as this:
// measured on its own pictures, within some pixels.
func BesideSlice(w, h, angle float64) (x, y float64) {
	cos, sin := math.Cos(angle), math.Sin(angle)
	return math.Copysign((w/2+9)*min(1, 2.5*math.Abs(cos)), cos), math.Copysign((h/2+6.5)*min(1, 1.2*math.Abs(sin)), sin)
}

// sliceNames are the names round a pie of radius r, moved along it where two
// neighbours would stand on each other.
func (d *draw) sliceNames(r float64) []labelBox {
	s := d.spec
	sum := 0.0
	for _, v := range s.Series[0].Data {
		if isNum(v) {
			sum += v
		}
	}
	if sum <= 0 {
		return nil
	}
	cx, cy := d.w/2, d.top+r
	stand := func(b *labelBox, angle float64) (x, y float64) {
		x, y = BesideSlice(b.w, b.h, angle)
		return min(max(cx+r*math.Cos(angle)+x, b.w/2+1), d.w-b.w/2-1), min(cy+r*math.Sin(angle)+y, d.h-b.h/2-1)
	}
	var bs []labelBox
	var angles []float64
	turn := -math.Pi / 2
	for i, v := range s.Series[0].Data {
		if !isNum(v) || v == 0 {
			continue
		}
		b := labelBox{at: i, loud: s.Focus == FocusCategory && i == s.FocusAt, h: 33}
		b.w = math.Max(textWidth(s.CategoryText[i], sizeText, b.loud, s.Face), textWidth("100%", sizeText, b.loud, s.Face)) + 6
		mid := turn + math.Pi*v/sum
		turn += 2 * math.Pi * v / sum
		b.x0, b.y0 = stand(&b, mid)
		b.x, b.y = b.x0, b.y0
		bs, angles = append(bs, b), append(angles, mid)
	}
	const step = 0.01
	for range 2000 {
		still := true
		for i := range bs {
			k := (i + 1) % len(bs)
			if x, y := bs[i].over(bs[k]); k != i && x > 0 && y > 0 {
				still = false
				angles[i] -= step
				angles[k] += step
			}
		}
		if still {
			break
		}
		for i := range bs {
			bs[i].x, bs[i].y = stand(&bs[i], angles[i])
		}
	}
	return bs
}

func (d *draw) scatter() string {
	s := d.spec
	lo, hi := d.reach(d.data())
	d.scale(lo, hi, false)
	d.left = d.valueRoom() + 18
	d.bottom = 48
	if len(s.Series) > 1 {
		d.key()
	}
	var b strings.Builder
	paint := 0
	for i := range s.Series {
		color := quietLine
		if !d.quiet(i) {
			color = d.color(paint)
			paint++
		}
		b.WriteString(d.ser(mark{of: i, x: true, shape: unlined, smooth: true, marker: `<c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr>` + solid(color) + unlined + `</c:spPr></c:marker>`}))
	}
	ax := func(id, cross, pos, format string, unit float64, grid bool, title string) string {
		g := ""
		if grid {
			g = `<c:majorGridlines><c:spPr><a:ln w="9525">` + solid(gridInk) + `</a:ln></c:spPr></c:majorGridlines>`
		}
		every := "" // the step its numbers are written for: Excel's own would repeat them
		if unit > 0 {
			every = `<c:majorUnit val="` + numText(unit) + `"/>`
		}
		t := ""
		if title != "" {
			t = `<c:title><c:tx>` + title + `</c:tx><c:overlay val="0"/>` + d.text(sizeText, false, inkSoft, "") + `</c:title>`
		}
		return `<c:valAx><c:axId val="` + id + `"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="` + pos + `"/>` + g + t + `<c:numFmt formatCode="` + esc(format) + `" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:spPr><a:ln w="9525">` + solid(map[bool]string{true: gridInk, false: axisInk}[grid]) + `</a:ln></c:spPr>` +
			d.text(sizeText, false, inkSoft, "") + `<c:crossAx val="` + cross + `"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/>` + every + `</c:valAx>`
	}
	called := func(ref, text string) string {
		switch {
		case ref != "":
			return `<c:strRef><c:f>` + esc(ref) + `</c:f></c:strRef>`
		case text != "":
			return `<c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr` + d.run(sizeText, false, inkSoft) + `</a:defRPr></a:pPr><a:r><a:rPr lang="en-US"` + d.run(sizeText, false, inkSoft) + `</a:rPr><a:t>` + esc(text) + `</a:t></a:r></a:p></c:rich>`
		}
		return ""
	}
	xlo, xhi := d.reach([][]float64{s.CategoryData})
	xstep := 0.0
	if x := *d; s.xStep && s.CategoryFormat == yearFormat {
		xstep = yearStep(xhi - xlo)
	} else if s.xStep {
		// Its own numbers say what the least step is, not those of the other axis.
		x.whole.Series = []SeriesSpec{{Data: d.whole.CategoryData}}
		x.scale(xlo, xhi, false)
		xstep = x.unit
	}
	return `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>` + b.String() + `<c:axId val="1"/><c:axId val="2"/></c:scatterChart>` +
		ax("1", "2", "b", s.CategoryFormat, xstep, false, called(s.CategoryName, "")) + ax("2", "1", "l", d.axisFormat, d.unit, true, called(s.Series[0].Name, s.Series[0].Text))
}

// yearStep is how far apart years are written along an axis: whole ones, for a
// tick at 2022.5 would read 2023. None (0) for a single year: Excel starts that
// axis at zero, with a whole step of its own.
func yearStep(span float64) float64 {
	if span <= 0 {
		return 0
	}
	for _, step := range []float64{1, 2, 5, 10, 20} {
		if span <= 6*step {
			return step
		}
	}
	return 50
}

var numFormat = regexp.MustCompile(`^(?:"([^"]*)")?#,##0(?:\.(0+))?(,*)(%?)(?:"([^"]*)")?$`)

// FormatNumber shows a number in one of the formats made here, for measuring.
func FormatNumber(v float64, format string) string {
	f, _, _ := strings.Cut(format, ";")
	g := numFormat.FindStringSubmatch(f)
	if g == nil {
		return strconv.FormatFloat(v, 'f', -1, 64)
	}
	v /= math.Pow(1000, float64(len(g[3])))
	if g[4] != "" {
		v *= 100
	}
	t := strconv.FormatFloat(math.Abs(v), 'f', len(g[2]), 64)
	whole, rest, _ := strings.Cut(t, ".")
	for i := len(whole) - 3; i > 0; i -= 3 {
		whole = whole[:i] + "," + whole[i:]
	}
	if rest != "" {
		whole += "." + rest
	}
	t = g[1] + whole + g[4] + g[5]
	if v < 0 {
		t = "-" + t
	}
	return t
}

func esc(s string) string { return string(xmlEscape(s)) }

// dateStep is how far apart the dates written under a line are, where all of
// them would stand too close: days, weeks, months or years, never a number of
// days nobody counts in. Left to it, Excel writes daily dates over each other.
func (d *draw) dateStep() string {
	type step struct {
		n    float64
		unit string
		days float64 // each
	}
	const month, year = 30.44, 365.25
	months := []step{{1, "months", month}, {3, "months", month}, {6, "months", month}, {12, "months", month}, {24, "months", month}, {60, "months", month}, {120, "months", month}}
	steps, wide := months, textWidth("Mar 26", sizeText, false, d.spec.Face)
	switch d.spec.TimeUnit {
	case "years":
		steps = []step{{1, "years", year}, {2, "years", year}, {5, "years", year}, {10, "years", year}, {20, "years", year}, {50, "years", year}}
	case "days":
		steps = append([]step{{1, "days", 1}, {2, "days", 1}, {7, "days", 1}, {14, "days", 1}}, months...)
		wide = textWidth("28 Mar", sizeText, false, d.spec.Face)
	}
	first, last := math.Inf(1), math.Inf(-1)
	for _, v := range d.spec.CategoryData {
		if isNum(v) {
			first, last = min(first, v), max(last, v)
		}
	}
	for _, s := range steps {
		if (d.w-d.left-d.right)/((last-first)/s.days+1)*s.n >= wide+12 {
			return `<c:majorUnit val="` + numText(s.n) + `"/><c:majorTimeUnit val="` + s.unit + `"/>`
		}
	}
	return ""
}

func cutLast(s, sep string) (before, after string, ok bool) {
	i := strings.LastIndex(s, sep)
	if i < 0 {
		return s, "", false
	}
	return s[:i], s[i+len(sep):], true
}

func (d *draw) widest(format string, values []float64, bold bool) float64 {
	wide := 0.0
	for _, v := range values {
		if isNum(v) {
			wide = max(wide, textWidth(FormatNumber(v, format), sizeText, bold, d.spec.Face))
		}
	}
	return wide
}
