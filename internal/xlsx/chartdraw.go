package xlsx

import (
	"fmt"
	"math"
	"slices"
	"strconv"
	"strings"
	"unicode"
)

// Writing a chart in the house style: the chart part itself, not through
// excelize's chart API, which cannot say most of what makes a chart read well
// (a label at a line's end, one bar that stands out, a plan behind its
// outcome). Everything a chart says of the data is read from the cells by
// Excel: what stands out, and where a line ends, are series over hidden names
// (_sheets.chart3.focus) whose formulas find the place anew whenever the data
// changes. No chart uses markers but a scatter plot: Excel for Mac draws them
// out of place when it prints or saves a PDF.

// helper is a series a chart draws for its looks, over a hidden name.
type helper struct{ Name, Formula string }

// Ink. Text and quiet marks are the theme's text colour, more or less of it,
// so that they turn light where a chart is pasted on a dark slide.
const (
	inkStrong = `<a:schemeClr val="tx1"><a:lumMod val="85000"/><a:lumOff val="15000"/></a:schemeClr>`
	inkSoft   = `<a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr>`
	quietBar  = `<a:schemeClr val="tx1"><a:lumMod val="25000"/><a:lumOff val="75000"/></a:schemeClr>`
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
	spec    ChartSpec
	id      int // of its hidden names
	helpers []helper
	n       int // series written so far
	accent  string
	face    string // the font, as the file names it

	w, h                     float64
	top, left, right, bottom float64 // the plot's margins
	unit, lo, hi             float64 // the value axis
	axisFormat               string
	low                      bool // numbers stand under the bars
	keyTop                   float64
	hidden                   []int // legend entries to leave out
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

// label is what a series writes at its points.
type label struct {
	pos         string // outEnd, inBase, ctr, t, r, …; "" where the kind of chart has none
	format      string
	bold        bool
	ink         string
	value, name bool
	boxed       bool    // on the paper's colour, over what is under it
	inset       float64 // pixels between the point and the text
	at          int     // the point moved by dy pixels, for now
	dy          float64
}

func (d *draw) labels(l label) string {
	flag := func(b bool) string {
		if b {
			return `"1"`
		}
		return `"0"`
	}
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
	in += `<c:showLegendKey val="0"/><c:showVal val=` + flag(l.value) + `/><c:showCatName val="0"/><c:showSerName val=` + flag(l.name) + `/><c:showPercent val="0"/><c:showBubbleSize val="0"/><c:separator>  </c:separator>`
	one := ""
	if math.Abs(l.dy) >= 1 {
		one = `<c:dLbl><c:idx val="` + strconv.Itoa(l.at) + `"/><c:layout><c:manualLayout><c:x val="0"/><c:y val="` + frac(l.dy/d.h) + `"/></c:manualLayout></c:layout>` + in + `</c:dLbl>`
	}
	return `<c:dLbls>` + one + in + `</c:dLbls>`
}

func emu(px float64) string    { return strconv.Itoa(int(math.Round(px * 9525))) }
func frac(v float64) string    { return strconv.FormatFloat(math.Round(v*1e5)/1e5, 'f', -1, 64) }
func numText(v float64) string { return strconv.FormatFloat(v, 'g', -1, 64) }
func isNum(v float64) bool     { return !math.IsNaN(v) && !math.IsInf(v, 0) }

// mark is one series to write.
type mark struct {
	of     int    // the series of the spec whose name and categories it has
	name   string // its name, when it is no series of the spec
	ref    string // its values, when they are not the series' own
	values []float64
	shape  string // spPr's inside
	labels string
	bar    bool
	invert string // colour below zero
	marker string
	smooth bool
	x      bool // xVal and yVal
	points string
}

func (d *draw) ser(m mark) string {
	s := d.spec.Series[m.of]
	i := strconv.Itoa(d.n)
	d.n++
	var b strings.Builder
	b.WriteString(`<c:ser><c:idx val="` + i + `"/><c:order val="` + i + `"/><c:tx>`)
	if m.name != "" {
		b.WriteString(`<c:v>` + esc(m.name) + `</c:v>`)
	} else {
		b.WriteString(`<c:strRef><c:f>` + esc(s.Name) + `</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>` + esc(s.Text) + `</c:v></c:pt></c:strCache></c:strRef>`)
	}
	b.WriteString(`</c:tx><c:spPr>` + m.shape + `</c:spPr>`)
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
	b.WriteString(`<c:` + cat + `>` + d.categories() + `</c:` + cat + `>`)
	ref, values := s.Values, s.Data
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

func (d *draw) categories() string {
	if d.spec.CategoryData != nil {
		return `<c:numRef><c:f>` + esc(d.spec.Categories) + `</c:f>` + numCache(d.spec.CategoryData, d.spec.CategoryFormat) + `</c:numRef>`
	}
	var b strings.Builder
	b.WriteString(`<c:strRef><c:f>` + esc(d.spec.Categories) + `</c:f><c:strCache><c:ptCount val="` + strconv.Itoa(len(d.spec.CategoryText)) + `"/>`)
	for i, t := range d.spec.CategoryText {
		if t != "" {
			b.WriteString(`<c:pt idx="` + strconv.Itoa(i) + `"><c:v>` + esc(t) + `</c:v></c:pt>`)
		}
	}
	return b.String() + `</c:strCache></c:strRef>`
}

// help makes a hidden name of this chart, and gives the reference to it.
func (d *draw) help(role, f string) string {
	name := fmt.Sprintf(recordPrefix+"chart%d.%s", d.id, role)
	d.helpers = append(d.helpers, helper{name, f})
	sheet, _, _ := strings.Cut(d.spec.Series[0].Values, "!$")
	return sheet + "!" + name
}

func lastOf(v []float64) int {
	for i := len(v) - 1; i >= 0; i-- {
		if isNum(v[i]) {
			return i
		}
	}
	return -1
}

func only(v []float64, at int) []float64 {
	out := make([]float64, len(v))
	for i := range out {
		out[i] = math.NaN()
	}
	if at >= 0 {
		out[at] = v[at]
	}
	return out
}

const lastRow = `ROW(%[1]s)=MAX(IF(ISNUMBER(%[1]s),ROW(%[1]s)))`

func chartXML(spec ChartSpec, id int) (string, []helper) {
	d := &draw{spec: spec, id: id, w: float64(spec.Width), h: float64(spec.Height), accent: rgb(Palette[0]), face: spec.Font}
	if spec.Accent != "" {
		d.accent = spec.Accent
	}
	if d.face == "" {
		d.face = "+mn-lt"
	}
	title := d.title()
	d.left, d.right, d.bottom = 16, 16, 28
	var plot string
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
	legend := d.legend()
	in := `<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="` + frac(d.left/d.w) + `"/><c:y val="` + frac(d.top/d.h) +
		`"/><c:w val="` + frac((d.w-d.left-d.right)/d.w) + `"/><c:h val="` + frac((d.h-d.top-d.bottom)/d.h) + `"/></c:manualLayout></c:layout>`
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" +
		`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>` +
		title + `<c:autoTitleDeleted val="0"/><c:plotArea>` + in + plot + `<c:spPr><a:noFill/>` + unlined + `</c:spPr></c:plotArea>` + legend +
		`<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr>` + solid(paper) + unlined + `</c:spPr>` + d.text(sizeText, false, inkSoft, "") + `</c:chartSpace>`, d.helpers
}

func (d *draw) title() string {
	wide := d.w - 40
	var b strings.Builder
	line := func(t string, size int, bold bool, ink string) {
		b.WriteString(`<a:p><a:pPr algn="l"><a:defRPr` + d.run(size, bold, ink) + `</a:defRPr></a:pPr><a:r><a:rPr lang="en-US"` + d.run(size, bold, ink) + `</a:rPr><a:t>` + esc(t) + `</a:t></a:r></a:p>`)
		d.top += pt(size) * 96 / 72 * 1.22
	}
	if s := d.spec; s.Rate > 0 && s.Subtitle == "" {
		m := s.Series[2-s.Rate].Text
		if s.Symbol != "" && !s.Before {
			m += ", " + s.Symbol
		}
		d.spec.Subtitle, d.spec.Symbol = m+" · "+s.Series[s.Rate-1].Text+", %", ""
	} else if s.Rate > 0 {
		d.spec.Legend = true
	}
	if u := d.spec.Symbol; u != "" && !d.spec.Before && !strings.Contains(d.spec.Title+" "+d.spec.Subtitle, u) {
		d.spec.Subtitle = strings.TrimPrefix(d.spec.Subtitle+", "+u, ", ")
	}
	d.top = 14
	// Excel folds a title at some four fifths of the chart, and centres what
	// it folds in its own way: the lines are folded here.
	for _, t := range wrap(d.spec.Title, sizeTitle, true, d.spec.Face, wide*0.8) {
		line(t, sizeTitle, true, inkStrong)
	}
	if d.spec.Subtitle != "" {
		d.top += 1
		for _, t := range wrap(d.spec.Subtitle, sizeSub, false, d.spec.Face, wide*0.8) {
			line(t, sizeSub, false, inkSoft)
		}
	}
	d.top += 14
	return `<c:title><c:tx><c:rich><a:bodyPr rot="0" anchor="t"/><a:lstStyle/>` + b.String() + `</c:rich></c:tx><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="` + frac(8/d.w) + `"/><c:y val="` + frac(6/d.h) + `"/></c:manualLayout></c:layout><c:overlay val="1"/></c:title>`
}

// key makes room for a legend, on a line of its own under the title.
func (d *draw) key() { d.spec.Legend, d.keyTop = true, d.top-10; d.top += 18 }

func (d *draw) legend() string {
	if !d.spec.Legend {
		return ""
	}
	wide := 0.0
	for _, s := range d.spec.Series {
		wide += textWidth(s.Text, sizeText, false, d.spec.Face) + 32
		if d.spec.Rate > 0 {
			wide += 24 // a line's key is longer
		}
	}
	var b strings.Builder
	b.WriteString(`<c:legend><c:legendPos val="t"/>`)
	for _, i := range d.hidden {
		b.WriteString(`<c:legendEntry><c:idx val="` + strconv.Itoa(i) + `"/><c:delete val="1"/></c:legendEntry>`)
	}
	b.WriteString(`<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="` + frac(6/d.w) + `"/><c:y val="` + frac((d.keyTop)/d.h) + `"/><c:w val="` + frac(min(wide/d.w, 0.95)) + `"/><c:h val="` + frac(20/d.h) + `"/></c:manualLayout></c:layout><c:overlay val="1"/>` + d.text(sizeText, false, inkSoft, "") + `</c:legend>`)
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
	if a.date {
		kind = "dateAx"
	}
	if d.spec.CategoryData != nil {
		format, linked = d.spec.CategoryFormat, "0"
	}
	line := `<a:ln w="9525">` + solid(axisInk) + `</a:ln>`
	skip := ""
	if d.spec.CategoryData != nil && !a.date {
		if wide, band := textWidth("Mar 26", sizeText, false, d.spec.Face), (d.w-d.left-d.right)/float64(max(d.spec.Points, 1)); wide+4 > band && !a.horizontal {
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
	var b strings.Builder
	b.WriteString(`<c:` + kind + `><c:axId val="` + a.cat + `"/><c:scaling><c:orientation val="` + orient + `"/></c:scaling><c:delete val="` + bool01[a.catDeleted] + `"/><c:axPos val="` + catPos +
		`"/><c:numFmt formatCode="` + esc(format) + `" sourceLinked="` + linked + `"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:spPr>` + line + `</c:spPr>` +
		d.text(sizeText, false, inkSoft, body) + `<c:crossAx val="` + a.val + `"/><c:crosses val="autoZero"/>`)
	if a.date {
		b.WriteString(`<c:auto val="1"/><c:lblOffset val="100"/><c:baseTimeUnit val="` + d.spec.TimeUnit + `"/>` + d.dateStep())
	} else {
		b.WriteString(`<c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="` + offset + `"/>` + skip + `<c:noMultiLvlLbl val="1"/>`)
	}
	b.WriteString(`</c:` + kind + `><c:valAx><c:axId val="` + a.val + `"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="` + bool01[a.deleted] + `"/><c:axPos val="` + valPos + `"/>`)
	if a.grid {
		b.WriteString(`<c:majorGridlines><c:spPr><a:ln w="9525">` + solid(gridInk) + `</a:ln></c:spPr></c:majorGridlines>`)
	}
	place := "none"
	if a.labels {
		place = "nextTo"
	}
	crosses, between := "autoZero", "between"
	if a.far {
		crosses = "max"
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
func (d *draw) scale(lo, hi float64, zero bool) {
	if zero || lo > 0 && (hi-lo) > hi/6 || lo <= 0 && hi >= 0 {
		lo, hi = min(lo, 0), max(hi, 0)
	}
	if hi == lo {
		hi = lo + 1
	}
	span := hi - lo
	d.unit = niceStep(span / 4)
	d.lo, d.hi = lo, hi
	if hi > 0 {
		d.hi = math.Ceil((hi+span*0.05)/d.unit) * d.unit
	}
	if lo != 0 {
		d.lo = math.Floor((lo-span*0.05)/d.unit) * d.unit
	}
	d.axisFormat = d.spec.Money(d.unit, max(math.Abs(lo), math.Abs(hi)))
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

// Money is the number format for values in steps of unit, up to peak: scaled
// to thousands or millions, with the decimals the step needs. A unit written
// before the number stands on each; one after it (kr) is said once, under the
// title.
func (s ChartSpec) Money(unit, peak float64) string {
	div, tail := 1.0, ""
	if s.Percent {
		div = 0.01
	} else if peak >= 1e6 {
		div, tail = 1e6, `,,"M"`
	} else if peak >= 1e4 {
		div, tail = 1e3, `,"K"`
	}
	dec := 0
	for u := unit / div; dec < 3 && math.Abs(u-math.Round(u)) > 1e-6; dec++ {
		u *= 10
	}
	f := "#,##0"
	if dec > 0 {
		f += "." + strings.Repeat("0", dec)
	}
	f += tail
	if s.Percent {
		f += "%"
	}
	if s.Before {
		f = `"` + s.Symbol + `"` + f
	}
	return f + ";-" + f + ";0"
}

// valueFormat is the format of the numbers written at the marks: three
// figures of the largest.
func (d *draw) valueFormat(peak float64) string {
	step := 1.0
	if peak > 0 {
		step = math.Pow(10, math.Floor(math.Log10(peak))-2)
	}
	if d.spec.Percent {
		step = max(step, 0.001)
		if peak >= 0.1 && d.spec.Decimals <= 2 {
			step = 0.01
		}
	} else if peak < 1e4 {
		step = max(step, math.Pow(10, -float64(d.spec.Decimals))) // no more than the cells hold
	}
	return d.spec.Money(step, peak)
}

// written is about how a number shows in a format this file made.
func (d *draw) written(v, peak float64) string {
	return FormatNumber(v, d.valueFormat(peak))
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

// end is the label at a line's end.
type end struct {
	series int
	ref    string
	values []float64 // where it stands
	at     int
	name   bool
	value  bool
	bold   bool
	ink    string
	format string
	inset  float64
}

// ends writes the names (and last values) of lines where they end, moved
// apart where two would lie on each other.
func (d *draw) ends(list []end) string {
	const line = 15.0
	plot := d.h - d.top - d.bottom
	type spot struct {
		i    int
		y, w float64
	}
	var spots []spot
	for i, e := range list {
		if e.at >= 0 {
			spots = append(spots, spot{i, d.top + plot*(d.hi-e.values[e.at])/(d.hi-d.lo), 0})
		}
	}
	slices.SortFunc(spots, func(a, b spot) int {
		if a.y != b.y {
			return map[bool]int{true: -1, false: 1}[a.y < b.y]
		}
		return a.i - b.i
	})
	want := make([]float64, len(spots))
	for i, s := range spots {
		want[i] = s.y
	}
	for range 60 {
		for i := 1; i < len(want); i++ {
			if gap := want[i] - want[i-1]; gap < line {
				want[i-1] -= (line - gap) / 2
				want[i] += (line - gap) / 2
			}
		}
	}
	moved := map[int]float64{}
	for i, s := range spots {
		moved[s.i] = want[i] - s.y
	}
	var b strings.Builder
	for i, e := range list {
		b.WriteString(d.ser(mark{of: e.series, ref: e.ref, values: only(e.values, e.at), shape: unlined, marker: smoothNone, smooth: true,
			labels: d.labels(label{pos: "r", format: e.format, bold: e.bold, ink: e.ink, name: e.name, value: e.value, inset: e.inset, at: e.at, dy: moved[i]})}))
	}
	return b.String()
}

// endRoom is the room the labels at the right need.
func (d *draw) endRoom(list []end, peak float64) float64 {
	wide := 0.0
	for _, e := range list {
		t := ""
		if e.name {
			t = d.spec.Series[e.series].Text + "  "
		}
		if e.value && e.at >= 0 {
			t += d.written(e.values[e.at], peak)
		}
		wide = max(wide, textWidth(t, sizeText, e.bold, d.spec.Face)+e.inset)
	}
	return wide + 12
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
	peak := d.peak()
	vf := d.valueFormat(peak)
	order := make([]int, 0, len(s.Series))
	for i := range s.Series {
		if d.quiet(i) {
			order = append(order, i)
		}
	}
	for i := len(s.Series) - 1; i >= 0; i-- {
		if !d.quiet(i) {
			order = append(order, i)
		}
	}
	var list []end
	var b strings.Builder
	paint := 0
	paints := map[int]int{}
	for i := range s.Series {
		if !d.quiet(i) {
			paints[i] = paint
			paint++
		}
	}
	for _, i := range order {
		sr := s.Series[i]
		shape, ink, bold := stroke(d.color(paints[i]), 2.5), d.inkFor(paints[i]), true
		if d.quiet(i) {
			shape, ink, bold = stroke(quietLine, 1.75), inkSoft, false
			if s.Against == i+1 {
				shape = `<a:ln w="` + emu(1.75) + `" cap="flat">` + solid(axisInk) + `<a:prstDash val="sysDash"/><a:round/></a:ln>`
			}
		}
		b.WriteString(d.ser(mark{of: i, shape: shape, marker: smoothNone, smooth: true}))
		list = append(list, end{series: i, values: sr.Data, at: lastOf(sr.Data), name: len(s.Series) > 1, value: !d.quiet(i) || len(s.Series) <= 4, bold: bold, ink: ink, format: vf, inset: 6})
	}
	for k := range list {
		v := s.Series[list[k].series].Values
		list[k].ref = d.help(fmt.Sprintf("end%d", list[k].series+1), fmt.Sprintf(`IF(`+lastRow+`,%[1]s,NA())`, v))
	}
	d.left = d.valueRoom()
	d.right = d.endRoom(list, peak) - d.halfBand()
	out := b.String() + d.ends(list)
	if s.Focus == FocusCategory {
		at := s.FocusAt
		out += d.ser(mark{of: 0, ref: d.help("focus", fmt.Sprintf(`IF(%s=%s,%s,NA())`, s.Categories, s.FocusValue, s.Series[0].Values)), values: only(s.Series[0].Data, at), shape: unlined, marker: smoothNone, smooth: true,
			labels: d.labels(label{pos: "t", format: vf, bold: true, ink: inkStrong, value: true})})
	}
	return `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>` + out + `<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>` +
		d.axes(axis{cat: "1", val: "2", grid: true, labels: true, date: s.TimeUnit != "", fixed: true})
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
	peak := d.peak()
	list := []end{{series: 0, values: s.Series[0].Data, at: lastOf(s.Series[0].Data), value: true, bold: true, ink: d.inkFor(0), format: d.valueFormat(peak), inset: 6}}
	list[0].ref = d.help("end1", fmt.Sprintf(`IF(`+lastRow+`,%[1]s,NA())`, s.Series[0].Values))
	d.left = d.valueRoom()
	d.right = d.endRoom(list, peak)
	wash := strings.Replace(d.accent, "/>", `><a:alpha val="14000"/></a:srgbClr>`, 1)
	if strings.Contains(d.accent, "schemeClr") {
		wash = strings.Replace(d.accent, "/>", `><a:alpha val="14000"/></a:schemeClr>`, 1)
	}
	return `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>` + d.ser(mark{of: 0, shape: solid(wash) + unlined}) + `<c:axId val="1"/><c:axId val="2"/></c:areaChart>` +
		`<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>` + d.ser(mark{of: 0, shape: stroke(d.accent, 2.5), marker: smoothNone, smooth: true}) + d.ends(list) +
		`<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>` + d.axes(axis{cat: "1", val: "2", grid: true, labels: true, date: s.TimeUnit != "", fixed: true, mid: true})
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
	case s.TimeUnit != "" || wide <= band-4:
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
	peak := d.peak()
	vf := d.valueFormat(peak)
	if len(s.Series) > 1 {
		d.key()
	}
	valueWide := max(textWidth(d.written(hi, peak), sizeText, true, s.Face), textWidth(d.written(lo, peak), sizeText, true, s.Face))
	// Every bar says its value where there is room for the numbers; where
	// there is none, an axis does.
	slot := (d.w - 90) / float64(max(s.Points, 1))
	bars := float64(len(s.Series))
	if s.Against > 0 {
		bars--
	}
	said := valueWide+6 <= slot/max(bars, 1) && bars <= 3
	if horizontal {
		said = bars <= 2
	}
	aslant := false
	if horizontal {
		d.left, _ = d.catRoom(true)
		d.right = valueWide + 14
		if lo < 0 {
			d.left += valueWide // the numbers of bars that go left
		}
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
	if s.Focus == FocusNone && s.Against == 0 && len(s.Series) <= 3 {
		colors = d.shades(3)
		if len(s.Series) == 2 {
			colors[1] = d.shades(6)[3]
		}
	} else {
		for i := 1; i < len(s.Series); i++ {
			colors = append(colors, d.color(i))
		}
	}
	var plan, main strings.Builder
	paint := 0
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
		l := label{pos: "outEnd", format: vf, ink: inkStrong, value: true, bold: s.Against > 0}
		switch {
		case s.Focus == FocusCategory || d.quiet(i):
			m.shape = solid(quietBar) + unlined
			l.ink = inkSoft
		case single:
			m.invert = Negative
			paint++
		default:
			paint++
			l.bold = d.lead() == i
		}
		if said {
			m.labels = d.labels(l)
		}
		main.WriteString(d.ser(m))
	}
	if s.Focus == FocusCategory {
		for i := range s.Series {
			if s.Against == i+1 || len(s.Series) > 1 && s.Against == 0 {
				continue
			}
			at := make([]float64, len(s.Series[i].Data))
			at[s.FocusAt] = s.Series[i].Data[s.FocusAt]
			d.hidden = append(d.hidden, d.n)
			l := d.labels(label{pos: "outEnd", format: hideZero(vf), ink: inkStrong, value: true, bold: true, boxed: true})
			if s.Against > 0 || !said {
				l = "" // the number under it stands: a box would cover the plan
			}
			main.WriteString(d.ser(mark{of: i, bar: true, ref: d.help("focus", fmt.Sprintf(`IF(%s=%s,%s,0)`, s.Categories, s.FocusValue, s.Series[i].Values)), values: at,
				shape: solid(d.accent) + unlined, labels: l}))
		}
	}
	a := axis{cat: "1", val: "2", deleted: said, grid: !said, labels: !said, horizontal: horizontal, reverse: horizontal, fixed: !said, rotated: aslant}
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

// hideZero is a format that writes nothing for zero.
func hideZero(f string) string { return strings.TrimSuffix(f, "0") + ";" }

// stack draws parts of a whole on each other, named at the side of the last,
// with the whole written over each.
func (d *draw) stack(kind string) string {
	s := d.spec
	n := len(s.Series)
	horizontal := kind == "bar"
	area := kind == "area"
	sum := make([]float64, s.Points)
	below := make([][]float64, n)
	whole := true // no part below zero
	for i, sr := range s.Series {
		below[i] = slices.Clone(sum)
		for k, v := range sr.Data {
			if isNum(v) {
				sum[k] += v
				whole = whole && v >= 0
			}
		}
	}
	_, hi := d.reach([][]float64{sum})
	lo := 0.0
	if !whole {
		for k := range sum {
			neg, pos := 0.0, 0.0
			for _, sr := range s.Series {
				if v := sr.Data[k]; isNum(v) {
					neg, pos = neg+min(v, 0), pos+max(v, 0)
				}
			}
			lo, hi = min(lo, neg), max(hi, pos)
		}
	}
	d.scale(lo, hi, true)
	peak := max(hi, -lo)
	vf := d.valueFormat(peak)
	shades := d.shades(n)
	if d.spec.Focus == FocusSeries {
		for i := range shades {
			k := []int{32, 18}[i%2]
			shades[i] = `<a:schemeClr val="tx1"><a:lumMod val="` + strconv.Itoa(k*1000) + `"/><a:lumOff val="` + strconv.Itoa((100-k)*1000) + `"/></a:schemeClr>`
		}
		shades[s.FocusSeries] = d.accent
	}
	last := s.Points - 1
	totals := !area && whole && textWidth(d.written(hi, peak), sizeText, true, s.Face)+6 <= (d.w-140)/float64(max(s.Points, 1))
	if horizontal {
		totals = whole
	}
	// Named at the side where every part there is thick enough for its name.
	plot := d.h - d.top - 60
	side := whole && !horizontal
	for i := range s.Series {
		v := s.Series[i].Data[last]
		if !isNum(v) || v/(d.hi-d.lo)*plot < 14 {
			side = false
		}
	}
	if !side {
		d.key()
	}
	d.bottom, _ = d.catRoom(false)
	var list []end
	names := 0.0
	for _, sr := range s.Series {
		names = max(names, textWidth(sr.Text, sizeText, true, s.Face))
	}
	if !totals {
		d.left = d.valueRoom()
	} else if !horizontal {
		d.top += 10
	}
	band := 0.0
	aslant := false
	if horizontal {
		d.left, _ = d.catRoom(true)
		d.right = textWidth(d.written(hi, peak), sizeText, true, s.Face) + 16
		d.bottom = 14
	} else if side {
		d.right = names + 14
		if !area {
			band = (d.w - d.left - d.right) / float64(s.Points)
		}
	}
	if !horizontal {
		d.bottom, aslant = d.catRoom(false)
	}
	gap := d.gap(horizontal, 1, map[bool]float64{true: 26, false: 64}[horizontal])
	var b strings.Builder
	line := `<a:ln w="` + emu(1.25) + `">` + solid(paper) + `</a:ln>`
	for i := range s.Series {
		b.WriteString(d.ser(mark{of: i, bar: !area, shape: solid(shades[i]) + line}))
	}
	if side {
		for i, sr := range s.Series {
			mid := make([]float64, s.Points)
			for k := range mid {
				mid[k] = below[i][k] + sr.Data[k]/2
			}
			sums := sr.Values + "/2"
			for _, o := range s.Series[:i] {
				sums += "+" + o.Values
			}
			ink, bold := inkSoft, false
			if s.Focus == FocusSeries && i == s.FocusSeries {
				ink, bold = d.inkFor(0), true
			}
			thick := band / (1 + float64(gap)/100) / 2
			list = append(list, end{series: i, values: mid, at: last, name: true, bold: bold, ink: ink, format: vf, inset: thick + 7,
				ref: d.help(fmt.Sprintf("side%d", i+1), fmt.Sprintf(`IF(ROW(%[1]s)=MAX(ROW(%[1]s)),%s,NA())`, sr.Values, sums))})
		}
		d.right += 4
	}
	lines := d.ends(list)
	a := axis{cat: "1", val: "2", deleted: totals, grid: !totals, labels: !totals, fixed: !totals, horizontal: horizontal, reverse: horizontal, date: area && s.TimeUnit != "", mid: area, rotated: aslant}
	if totals && !horizontal {
		sums := ""
		for i, sr := range s.Series {
			if i > 0 {
				sums += "+"
			}
			sums += sr.Values
		}
		lines += d.ser(mark{of: 0, name: "Total", ref: d.help("total", sums), values: sum, shape: unlined, marker: smoothNone, smooth: true,
			labels: d.labels(label{pos: "t", format: vf, bold: true, ink: inkStrong, value: true})})
	}
	for i := n; i < d.n; i++ {
		d.hidden = append(d.hidden, i)
	}
	var out string
	switch {
	case area:
		out = `<c:areaChart><c:grouping val="stacked"/><c:varyColors val="0"/>` + b.String() + `<c:axId val="1"/><c:axId val="2"/></c:areaChart>`
	default:
		dir := "col"
		if horizontal {
			dir = "bar"
			a.deleted, a.grid, a.labels, a.fixed = false, true, true, true
			d.bottom, d.right = 28, 24
		}
		out = d.barGroup(b.String(), "stacked", dir, gap, 100, "1", "2")
	}
	if lines != "" {
		out += `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>` + lines + `<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>`
	}
	return out + d.axes(a)
}

// rate draws a measure as columns and its percentage as a line in a band of
// its own above them. Each has its own scale and neither shows an axis: every
// value is written. Two unseen series keep the bands apart, whatever the data
// becomes: one asks for room over the columns, one for room under the line.
func (d *draw) rate() string {
	s := d.spec
	m, r := 0, s.Rate-1
	if r == 0 {
		m = 1
	}
	col, pct := s.Series[m], s.Series[r]
	if s.Legend {
		d.key()
	}
	d.bottom, _ = d.catRoom(false)
	lo, hi := d.reach([][]float64{col.Data})
	plo, phi := d.reach([][]float64{pct.Data})
	peak := max(math.Abs(lo), math.Abs(hi))
	vf := d.valueFormat(peak)
	ps := *d
	ps.spec.Percent, ps.spec.Symbol = true, ""
	pf := ps.valueFormat(max(math.Abs(plo), math.Abs(phi)))
	// Where the columns stand close, their numbers have fewer figures, and
	// where not even those fit, only the percentages are written.
	slot := (d.w-d.left-d.right)/float64(max(s.Points, 1)) - 5
	vf = d.shorter(vf, col.Data, slot, false)
	pf = d.shorter(pf, pct.Data, slot, true)
	said := d.widest(vf, col.Data, false) <= slot
	d.axisFormat = vf
	fill := func(v float64) []float64 {
		out := make([]float64, s.Points)
		for i := range out {
			out[i] = v
		}
		return out
	}
	span := max(phi-plo, 0.4*math.Abs(phi))
	quiet, strong := solid(quietBar), d.accent
	colLabels := ""
	if said {
		colLabels = d.labels(label{pos: "outEnd", format: vf, ink: inkSoft, value: true})
	}
	bars := d.barGroup(d.ser(mark{of: m, bar: true, shape: quiet + unlined, labels: colLabels}), "clustered", "col", d.gap(false, 1, 64), 0, "1", "2")
	first := d.n
	room := `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>` + d.ser(mark{of: m, name: "(room for " + pct.Text + ")", ref: d.help("above", fmt.Sprintf(`IF(ROW(%[1]s)>0,MAX(%[1]s,0)*1.5)`, col.Values)), values: fill(max(hi, 0) * 1.5), shape: unlined, marker: smoothNone, smooth: true}) +
		`<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>`
	line := `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>` + d.ser(mark{of: r, shape: stroke(strong, 2.5), marker: smoothNone, smooth: true, labels: d.labels(label{pos: "t", format: pf, bold: true, ink: strong, value: true})}) +
		d.ser(mark{of: r, name: "(room for " + col.Text + ")", ref: d.help("below", fmt.Sprintf(`IF(ROW(%[1]s)>0,MAX(%[1]s)-3.6*MAX(MAX(%[1]s)-MIN(%[1]s),0.4*ABS(MAX(%[1]s))))`, pct.Values)), values: fill(phi - 3.6*span), shape: unlined, marker: smoothNone, smooth: true}) +
		`<c:marker val="1"/><c:axId val="3"/><c:axId val="4"/></c:lineChart>`
	d.hidden = append(d.hidden, first, first+2)
	return bars + room + line + d.axes(axis{cat: "1", val: "2"}) + d.axes(axis{cat: "3", val: "4", catDeleted: true, far: true})
}

func (d *draw) pie() string {
	s := d.spec
	d.bottom = 34
	d.top += 20
	size := d.h - d.top - d.bottom
	d.left = (d.w - size) / 2
	d.right = d.left
	var pts strings.Builder
	for i, c := range d.shades(max(s.Points, 1)) {
		pts.WriteString(`<c:dPt><c:idx val="` + strconv.Itoa(i) + `"/><c:bubble3D val="0"/><c:spPr>` + solid(c) + `<a:ln w="` + emu(1.75) + `">` + solid(paper) + `</a:ln></c:spPr></c:dPt>`)
	}
	labels := `<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/><c:spPr><a:noFill/>` + unlined + `</c:spPr>` + d.text(sizeText, false, inkStrong, "") +
		`<c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:separator>` + "\n" + `</c:separator><c:showLeaderLines val="0"/></c:dLbls>`
	return `<c:pieChart><c:varyColors val="1"/>` + d.ser(mark{of: 0, shape: solid(d.accent), points: pts.String(), labels: labels}) + `<c:firstSliceAng val="0"/></c:pieChart>`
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
	ax := func(id, cross, pos, format string, grid bool, title string) string {
		g := ""
		if grid {
			g = `<c:majorGridlines><c:spPr><a:ln w="9525">` + solid(gridInk) + `</a:ln></c:spPr></c:majorGridlines>`
		}
		t := `<c:title><c:tx><c:strRef><c:f>` + esc(title) + `</c:f></c:strRef></c:tx><c:overlay val="0"/>` + d.text(sizeText, false, inkSoft, "") + `</c:title>`
		return `<c:valAx><c:axId val="` + id + `"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="` + pos + `"/>` + g + t + `<c:numFmt formatCode="` + esc(format) + `" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:spPr><a:ln w="9525">` + solid(map[bool]string{true: gridInk, false: axisInk}[grid]) + `</a:ln></c:spPr>` +
			d.text(sizeText, false, inkSoft, "") + `<c:crossAx val="` + cross + `"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`
	}
	return `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>` + b.String() + `<c:axId val="1"/><c:axId val="2"/></c:scatterChart>` +
		ax("1", "2", "b", s.CategoryFormat, false, s.CategoryName) + ax("2", "1", "l", d.axisFormat, true, s.Series[0].Name)
}

// FormatNumber shows a number in one of the formats made here, for measuring.
func FormatNumber(v float64, format string) string {
	div := 1.0
	f, _, _ := strings.Cut(format, ";")
	switch {
	case strings.Contains(f, `,,"M"`):
		div = 1e6
	case strings.Contains(f, `,"K"`):
		div = 1e3
	case strings.HasSuffix(f, "%"):
		div = 0.01
	}
	dec := 0
	if i := strings.LastIndexByte(f, '.'); i >= 0 {
		dec = strings.Count(f[i:], "0")
	}
	t := strconv.FormatFloat(math.Abs(v)/div, 'f', dec, 64)
	whole, rest, _ := strings.Cut(t, ".")
	for i := len(whole) - 3; i > 0; i -= 3 {
		whole = whole[:i] + "," + whole[i:]
	}
	if rest != "" {
		whole += "." + rest
	}
	if v < 0 {
		whole = "-" + whole
	}
	q := strings.Split(f, `"`)
	for i := 1; i < len(q); i += 2 {
		if i == 1 && strings.HasPrefix(f, `"`) {
			whole = q[i] + whole
		} else {
			whole += q[i]
		}
	}
	if strings.HasSuffix(f, "%") {
		whole += "%"
	}
	return whole
}

func esc(s string) string { return string(xmlEscape(s)) }

// dateStep is how many months or years apart the dates written under a line
// are, where all of them would stand too close; days are left to Excel.
func (d *draw) dateStep() string {
	if d.spec.TimeUnit == "days" {
		return ""
	}
	wide := textWidth("Mar 26", sizeText, false, d.spec.Face)
	first, last := math.Inf(1), math.Inf(-1)
	for _, v := range d.spec.CategoryData {
		if isNum(v) {
			first, last = min(first, v), max(last, v)
		}
	}
	span := (last-first)/30.44 + 1
	if d.spec.TimeUnit == "years" {
		span = (last-first)/365.25 + 1
	}
	for _, step := range []float64{1, 3, 6, 12, 24, 60, 120} {
		if (d.w-d.left-d.right)/span*step >= wide+12 {
			return `<c:majorUnit val="` + numText(step) + `"/><c:majorTimeUnit val="` + d.spec.TimeUnit + `"/>`
		}
	}
	return ""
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

// shorter takes decimals off a format until its numbers are no wider than
// room.
func (d *draw) shorter(format string, values []float64, room float64, bold bool) string {
	for d.widest(format, values, bold) > room {
		var cut string
		switch {
		case strings.Contains(format, ".00"):
			cut = strings.ReplaceAll(format, ".00", ".0")
		case strings.Contains(format, ".0"):
			cut = strings.ReplaceAll(format, ".0", "")
		default:
			return format
		}
		format = cut
	}
	return format
}
