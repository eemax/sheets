package render

import (
	"fmt"
	"image/color"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
)

// datum is what a chart plots of one cell.
type datum struct {
	num  float64 // NaN for none
	text string
	code string // the cell's number format
	lost bool   // an error: a line runs on past it
	word bool   // text, which stands at zero
}

type plotSeries struct {
	idx, order int
	name       string
	named      bool // by the file: else it is Series1
	cats       []datum
	vals       []datum
	xs         []datum // of a scatter plot
	sizes      []datum // of bubbles
	shape      shape
	marker     marker
	points     map[int]shape
	burst      map[int]float64 // slices drawn out of a pie
	labels     map[int]*tag
	label      *tag // of the points without one of their own
	invert     bool
	below      paint // the colour below zero
	smooth     bool
	focus      bool // drawn over another series, by sheets: not data of its own
}

func (s *plotSeries) at(i int) float64 {
	if i < len(s.vals) {
		return s.vals[i].num
	}
	return math.NaN()
}

type marker struct {
	symbol string // "none", or a kind
	size   float64
	shape  shape
}

// tag is a data label.
type tag struct {
	gone                          bool
	value, series, category, part bool
	code                          string
	linked                        bool // the format is the cell's
	pos, sep                      string
	look                          words
	fill                          paint
	inset                         [4]float64 // left, top, right, bottom
	dx, dy                        float64    // parts of the chart's size
	text                          []string   // typed, instead of what it shows
}

type plotAxis struct {
	id, cross          string
	kind               string // catAx, dateAx, valAx, serAx
	deleted            bool
	reversed           bool
	min, max, major    float64 // NaN where Excel chooses
	log                float64
	code               string
	linked             bool
	place              string // of its labels
	major1             string // tick marks
	line               outline
	grid               *outline
	look               words
	title              *caption
	crosses            string
	crossesAt          float64
	mid                bool // points stand on the ends of the other axis
	auto               bool
	skip               int
	offset             float64
	baseUnit, stepUnit string
	per                float64 // display units
}

type caption struct {
	lines   [][]run // paragraphs
	left    bool
	overlay bool
	layout  *layout
	turn    float64
	turned  bool
}

type run struct {
	text string
	look words
}

type layout struct {
	x, y, w, h     float64 // NaN where not written
	fromEdge       bool
	inner, hasSize bool
}

type plotGroup struct {
	kind         string // bar, line, area, pie, scatter, bubble, …
	horizontal   bool
	stacked, pct bool
	gap, overlap float64
	vary         bool
	markers      bool
	series       []*plotSeries
	cat, val     *plotAxis
	second       bool
	start, hole  float64
}

type legend struct {
	pos     string
	layout  *layout
	overlay bool
	look    words
	hidden  map[int]bool
}

// drawing is a chart as its part describes it, with the values of its cells.
type drawing struct {
	title   *caption
	frame   shape
	round   bool
	plot    shape
	inner   *layout
	groups  []*plotGroup
	axes    []*plotAxis
	legend  *legend
	base    words
	blanks  string
	left    []string // what is not drawn as Excel does
	d1904   bool
	visible bool
	accents func(int) color.NRGBA // Excel's own colours, one after another
}

var (
	tintedInk = color.NRGBA{0x86, 0x86, 0x86, 255} // the lines of Excel's first style
	black     = color.NRGBA{0, 0, 0, 255}
)

func (b *chartBook) read(sh *sheet, part string) (*drawing, error) {
	data, err := b.files.Part(part)
	if err != nil {
		return nil, err
	}
	root := parsePart(data)
	chart := root.kid("chart")
	area := chart.kid("plotArea")
	if area == nil {
		return nil, fmt.Errorf("no chart in %s", part)
	}
	r := &chartReader{b: b, sh: sh, strict: b.strict}
	d := &drawing{d1904: sh.wb.Date1904, round: root.flag(b.strict, "roundedCorners"), visible: chart.flag(b.strict, "plotVisOnly")}
	r.d = d
	d.accents = b.accent
	ink := black
	if c, ok := b.theme["dk1"]; ok {
		ink = c
	}
	d.base = b.textOf(root.kid("txPr"), words{size: 10, ink: ink})
	paper := b.theme["lt1"]
	d.frame = b.shapeOf(root.kid("spPr"), shape{fill: paint{c: paper}, line: outline{paint: paint{c: tintedInk}, w: 1}})
	d.plot = b.shapeOf(area.kid("spPr"), shape{fill: paint{none: true}, line: outline{paint: paint{none: true}, w: 1}})
	d.inner = layoutOf(area)
	// Left out (XlsxWriter does), it is a gap in Excel, whatever the format's
	// own default says (testdata/blanks).
	d.blanks = "gap"
	if k := chart.kid("dispBlanksAs"); k != nil {
		if d.blanks = k.attr["val"]; d.blanks == "" {
			d.blanks = "zero"
		}
	}
	for _, a := range area.all() {
		if strings.HasSuffix(a.name, "Ax") {
			d.axes = append(d.axes, r.axis(a))
		}
	}
	for _, g := range area.all() {
		if strings.HasSuffix(g.name, "Chart") {
			d.groups = append(d.groups, r.group(g))
		}
	}
	if len(root.deep("gradFill")) > 0 {
		r.miss("its gradients (each drawn in one colour)")
	}
	if root.kid("userShapes") != nil {
		r.miss("the shapes laid on it")
	}
	if area.kid("dTable") != nil {
		r.miss("the table of its data under it")
	}
	// The first group's axes are the primary ones.
	if len(d.groups) > 0 {
		first := d.groups[0]
		for _, g := range d.groups[1:] {
			g.second = g.val != nil && g.val != first.val
			// Without a scale of its own to show, a group stands on the other's.
			if g.second && g.val.deleted && g.horizontal == first.horizontal && first.val != nil {
				g.val, g.second = first.val, false
			}
			if g.cat != nil && g.cat != first.cat && g.cat.deleted && first.cat != nil && g.horizontal == first.horizontal {
				if g.val == first.val {
					g.cat = first.cat
				}
			}
		}
	}
	if c := chart.kid("title"); c != nil {
		d.title = r.caption(c, words{size: d.base.size * 1.8, bold: true, ink: d.base.ink}, d.autoTitle())
	} else if !chart.flag(b.strict, "autoTitleDeleted") && len(d.shown()) == 1 && d.shown()[0].named {
		d.title = &caption{lines: [][]run{{{d.shown()[0].name, words{size: d.base.size * 1.8, bold: true, ink: d.base.ink}}}}}
	}
	if l := chart.kid("legend"); l != nil {
		d.legend = &legend{pos: "r", layout: layoutOf(l), overlay: l.flag(false, "overlay"), look: b.textOf(l.kid("txPr"), d.base), hidden: map[int]bool{}}
		if v := l.val("legendPos"); v != "" {
			d.legend.pos = v
		}
		for _, e := range l.named("legendEntry") {
			if i, ok := e.num("idx"); ok && e.flag(false, "delete") {
				d.legend.hidden[int(i)] = true
			}
		}
	}
	return d, nil
}

func (d *drawing) shown() (out []*plotSeries) {
	for _, g := range d.groups {
		for _, s := range g.series {
			if !s.focus {
				out = append(out, s)
			}
		}
	}
	return out
}

func (d *drawing) autoTitle() string {
	if ss := d.shown(); len(ss) == 1 && ss[0].named {
		return ss[0].name
	}
	return "Chart Title"
}

// chartReader reads one chart part.
type chartReader struct {
	b      *chartBook
	sh     *sheet
	d      *drawing
	strict bool
}

func (r *chartReader) miss(what string) {
	if !slices.Contains(r.d.left, what) {
		r.d.left = append(r.d.left, what)
	}
}

func layoutOf(n *node) *layout {
	m := n.kid("layout", "manualLayout")
	if m == nil {
		return nil
	}
	l := &layout{x: m.numOr(math.NaN(), "x"), y: m.numOr(math.NaN(), "y"), w: m.numOr(math.NaN(), "w"), h: m.numOr(math.NaN(), "h"),
		fromEdge: m.val("xMode") == "edge" || m.val("yMode") == "edge", inner: m.val("layoutTarget") == "inner"}
	if m.val("wMode") == "edge" {
		l.w -= l.x
	}
	if m.val("hMode") == "edge" {
		l.h -= l.y
	}
	l.hasSize = l.w > 0 && l.h > 0 && !math.IsNaN(l.x) && !math.IsNaN(l.y)
	return l
}

func (r *chartReader) caption(n *node, look words, auto string) *caption {
	c := &caption{overlay: n.flag(r.strict, "overlay"), layout: layoutOf(n)}
	look = r.b.textOf(n.kid("txPr"), look)
	if rich := n.kid("tx", "rich"); rich != nil {
		look = turnOf(rich.kid("bodyPr"), look)
		for i, p := range rich.named("p") {
			if i == 0 {
				c.left = p.kid("pPr").attrOr("algn") == "l"
			}
			c.lines = append(c.lines, r.runs(p, look))
		}
	} else {
		text := auto
		if tx := n.kid("tx"); tx != nil {
			if v := r.data(tx, false); len(v) > 0 {
				var parts []string
				for _, d := range v {
					parts = append(parts, d.text)
				}
				text = strings.Join(parts, " ")
			}
		}
		if text == "" {
			return nil
		}
		c.lines = [][]run{{{text, look}}}
	}
	c.turn, c.turned = look.turn, look.turned
	return c
}

func (r *chartReader) runs(p *node, look words) (out []run) {
	look = r.b.wordsOf(p.kid("pPr", "defRPr"), look)
	for _, k := range p.all() {
		switch k.name {
		case "r", "fld":
			out = append(out, run{k.kid("t").textOr(), r.b.wordsOf(k.kid("rPr"), look)})
		}
	}
	return out
}

func (n *node) textOr() string {
	if n == nil {
		return ""
	}
	return n.text
}

func (r *chartReader) axis(n *node) *plotAxis {
	a := &plotAxis{id: n.val("axId"), cross: n.val("crossAx"), kind: n.name, deleted: n.flag(r.strict, "delete"), reversed: n.val("scaling", "orientation") == "maxMin",
		min: n.numOr(math.NaN(), "scaling", "min"), max: n.numOr(math.NaN(), "scaling", "max"), major: n.numOr(math.NaN(), "majorUnit"), log: n.numOr(0, "scaling", "logBase"),
		code: n.kid("numFmt").attrOr("formatCode"), linked: true, place: n.val("tickLblPos"), major1: n.val("majorTickMark"),
		crosses: n.val("crosses"), crossesAt: n.numOr(math.NaN(), "crossesAt"), mid: n.val("crossBetween") == "midCat", auto: n.flag(r.strict, "auto"),
		skip: int(n.numOr(0, "tickLblSkip")), offset: n.numOr(100, "lblOffset"), baseUnit: n.val("baseTimeUnit"), stepUnit: n.val("majorTimeUnit"), per: 1}
	if f := n.kid("numFmt"); f != nil {
		v := f.attr["sourceLinked"]
		a.linked = v == "1" || v == "true"
	}
	if a.place == "" {
		a.place = "nextTo"
	}
	if a.major1 == "" {
		a.major1 = "out"
		if r.strict {
			a.major1 = "cross"
		}
	}
	a.look = r.b.textOf(n.kid("txPr"), r.d.base)
	a.line = r.b.shapeOf(n.kid("spPr"), shape{line: outline{paint: paint{c: tintedInk}, w: 1}}).line
	if g := n.kid("majorGridlines"); g != nil {
		c := r.b.theme["dk1"]
		if !r.strict {
			c = tintedInk
		}
		l := r.b.shapeOf(g.kid("spPr"), shape{line: outline{paint: paint{c: c}, w: 1}}).line
		a.grid = &l
	}
	if n.kid("minorGridlines") != nil {
		r.miss("its minor gridlines")
	}
	if t := n.kid("title"); t != nil {
		look := r.d.base
		look.bold = true
		a.title = r.caption(t, look, "Axis Title")
	}
	if u := n.kid("dispUnits"); u != nil {
		a.per = map[string]float64{"hundreds": 1e2, "thousands": 1e3, "tenThousands": 1e4, "hundredThousands": 1e5, "millions": 1e6, "tenMillions": 1e7,
			"hundredMillions": 1e8, "billions": 1e9, "trillions": 1e12}[u.val("builtInUnit")]
		if v, ok := u.num("custUnit"); ok && v > 0 {
			a.per = v
		}
		if a.per == 0 {
			a.per = 1
		}
		if u.kid("dispUnitsLbl") != nil {
			r.miss("the words that say its axis is in " + u.val("builtInUnit"))
		}
	}
	return a
}

// chartNames are the kinds of charts, as they are said.
var chartNames = map[string]string{"stock": "a stock chart", "radar": "a radar chart", "surface": "a surface chart"}

func (r *chartReader) group(n *node) *plotGroup {
	kind := strings.TrimSuffix(strings.TrimSuffix(n.name, "Chart"), "3D")
	if strings.HasSuffix(n.name, "3DChart") {
		r.miss("its third dimension (drawn flat)")
	}
	g := &plotGroup{kind: kind, horizontal: n.val("barDir") == "bar", gap: n.numOr(150, "gapWidth"), overlap: n.numOr(0, "overlap"), vary: n.flag(r.strict, "varyColors"),
		markers: n.flag(r.strict, "marker"), start: n.numOr(0, "firstSliceAng")}
	switch n.val("grouping") {
	case "stacked":
		g.stacked = true
	case "percentStacked":
		g.stacked, g.pct = true, true
	}
	switch kind {
	case "ofPie":
		g.kind = "pie"
		r.miss("the second plot of a pie split in two (drawn as one pie)")
	case "doughnut":
		g.kind, g.hole = "pie", n.numOr(10, "holeSize")/100
	case "bubble":
		if v := n.numOr(100, "bubbleScale"); v != 100 {
			r.miss("the scale of its bubbles")
		}
	case "line", "area":
		for _, name := range []string{"dropLines", "hiLowLines"} { // LibreOffice writes some that are not to be seen
			if l := n.kid(name); l != nil && !r.b.paint(l.kid("spPr", "ln")).none {
				r.miss("its drop lines or high-low lines")
			}
		}
		if n.kid("upDownBars") != nil {
			r.miss("its up and down bars")
		}
	case "bar":
		if g.stacked && n.kid("serLines") != nil {
			r.miss("the lines that join its series")
		}
		g.gap, g.overlap = clampTo(g.gap, 0, 500), clampTo(g.overlap, -100, 100)
	}
	for _, id := range n.named("axId") {
		for _, a := range r.d.axes {
			if a.id != id.attr["val"] || a.id == "" {
				continue
			}
			if a.kind == "valAx" && !(kind == "scatter" || kind == "bubble") || a.kind == "valAx" && g.cat != nil {
				g.val = a
			} else if a.kind != "serAx" && g.cat == nil {
				g.cat = a
			}
		}
	}
	groupLabels := n.kid("dLbls")
	for _, s := range n.named("ser") {
		g.series = append(g.series, r.series(s, g, groupLabels))
	}
	slices.SortStableFunc(g.series, func(a, b *plotSeries) int { return a.order - b.order })
	return g
}

var shades = []func(color.NRGBA) color.NRGBA{
	func(c color.NRGBA) color.NRGBA { return c },
	func(c color.NRGBA) color.NRGBA { return lum(c, 0.6, 0) },
	func(c color.NRGBA) color.NRGBA { return lum(c, 0.8, 0.2) },
	func(c color.NRGBA) color.NRGBA { return lum(c, 0.8, 0) },
	func(c color.NRGBA) color.NRGBA { return lum(c, 0.6, 0.4) },
}

func lum(c color.NRGBA, mod, off float64) color.NRGBA {
	h, s, l := toHSL(float64(c.R)/255, float64(c.G)/255, float64(c.B)/255)
	r, g, b := fromHSL(h, s, math.Min(1, l*mod+off))
	return color.NRGBA{toByte(r), toByte(g), toByte(b), c.A}
}

// accent is the colour Excel gives a series, or a point, of itself.
func (b *chartBook) accent(i int) color.NRGBA {
	i = max(i, 0)
	return shades[i/6%len(shades)](b.theme["accent"+strconv.Itoa(i%6+1)])
}

var autoMarkers = []string{"diamond", "square", "triangle", "x", "star", "circle", "plus", "dot", "dash"}

func (r *chartReader) series(n *node, g *plotGroup, groupLabels *node) *plotSeries {
	s := &plotSeries{idx: int(n.numOr(0, "idx")), order: int(n.numOr(0, "order")), smooth: n.flag(r.strict, "smooth"), invert: n.flag(r.strict, "invertIfNegative"),
		points: map[int]shape{}, burst: map[int]float64{}, labels: map[int]*tag{}}
	for _, v := range r.data(n.kid("tx"), false) {
		s.name = strings.TrimSpace(s.name + " " + v.text)
	}
	if v := n.kid("tx", "v"); v != nil {
		s.name = v.text
	}
	if s.named = s.name != ""; !s.named {
		s.name = "Series" + strconv.Itoa(s.order+1)
	}
	vals, cats := n.kid("val"), n.kid("cat")
	if vals == nil {
		vals = n.kid("yVal")
	}
	s.vals = r.data(vals, r.d.visible)
	for i := range s.vals {
		if s.vals[i].word {
			s.vals[i].num = 0
		}
	}
	if x := n.kid("xVal"); x != nil {
		s.xs = r.data(x, r.d.visible)
		if g.kind != "scatter" && g.kind != "bubble" {
			s.cats = s.xs
		}
	}
	s.sizes = r.data(n.kid("bubbleSize"), r.d.visible)
	if cats != nil {
		s.cats = r.data(cats, r.d.visible)
		if cats.kid("strRef") != nil { // read as text, dates and numbers too
			for i := range s.cats {
				s.cats[i].num = math.NaN()
			}
		}
		if len(cats.deep("lvl")) > 1 {
			r.miss("the outer levels of its categories")
		}
	}
	ref := vals.kid("numRef", "f").textOr()
	s.focus = strings.HasPrefix(ref[strings.LastIndexByte(ref, '!')+1:], "_sheets.chart")

	auto := r.b.accent(s.idx)
	line := g.kind == "line" || g.kind == "scatter"
	or := shape{fill: paint{c: auto}, line: outline{paint: paint{none: true, c: auto}, w: 1}}
	if line {
		or.line = outline{paint: paint{c: auto}, w: 3}
	}
	s.shape = r.b.shapeOf(n.kid("spPr"), or)
	for _, p := range n.named("dPt") {
		i := int(p.numOr(-1, "idx"))
		own := s.shape
		if g.kind == "pie" || g.vary && len(n.named("dPt")) > 0 && !s.shape.fill.set {
			own.fill = paint{c: r.b.accent(i)}
		}
		if p.kid("spPr") != nil {
			s.points[i] = r.b.shapeOf(p.kid("spPr"), own)
		}
		if v, ok := p.num("explosion"); ok {
			s.burst[i] = v / 100
		}
	}
	if v, ok := n.num("explosion"); ok {
		s.burst[-1] = v / 100
	}
	if p := r.b.paint(first(n.deep("invertSolidFillFmt")).kid("spPr")); p.set {
		s.below = p
	}
	m := n.kid("marker")
	s.marker = marker{symbol: "none", size: 7}
	if m == nil && (g.kind == "scatter" || g.kind == "line" && g.markers) || m != nil && (m.val("symbol") == "" || m.val("symbol") == "auto") {
		s.marker.symbol = autoMarkers[max(s.idx, 0)%len(autoMarkers)]
	}
	if m != nil {
		if v := m.val("symbol"); v != "" && v != "auto" {
			s.marker.symbol = v
		}
		s.marker.size = m.numOr(s.marker.size, "size")
		if s.marker.symbol == "picture" {
			s.marker.symbol = "square"
			r.miss("the pictures on its points")
		}
	}
	base := auto
	if s.shape.line.set && !s.shape.line.none {
		base = s.shape.line.c
	}
	s.marker.shape = r.b.shapeOf(m.kid("spPr"), shape{fill: paint{c: base}, line: outline{paint: paint{c: base}, w: 1}})
	if s.marker.symbol == "dash" || s.marker.symbol == "dot" {
		s.marker.shape.line.none = true
	}

	if line {
		for _, p := range n.named("dPt") {
			i := int(p.numOr(-1, "idx"))
			if o, ok := s.points[i]; ok && !o.line.none && !s.shape.line.none && (o.line.c != s.shape.line.c || o.line.w != s.shape.line.w || o.line.dash != s.shape.line.dash) {
				r.miss("the look of single stretches of " + quoteName(s.name) + " (drawn as the rest of its line)")
			}
			if m := p.kid("marker"); m != nil {
				own := r.b.shapeOf(m.kid("spPr"), s.marker.shape)
				if v := m.val("symbol"); (s.marker.symbol != "none" || v != "none") && (own != s.marker.shape && m.kid("spPr") != nil || v != "" && v != "auto" && v != s.marker.symbol || m.numOr(s.marker.size, "size") != s.marker.size) {
					r.miss("the look of single markers of " + quoteName(s.name) + " (drawn as the others)")
				}
			}
		}
	}
	for _, k := range []*node{groupLabels, n.kid("dLbls")} {
		if k == nil {
			continue
		}
		s.label = r.tag(k, nil, g)
		for _, l := range k.named("dLbl") {
			s.labels[int(l.numOr(-1, "idx"))] = r.tag(l, s.label, g)
		}
	}
	if n.kid("trendline") != nil {
		r.miss("the trendline of " + quoteName(s.name))
	}
	if n.kid("errBars") != nil {
		r.miss("the error bars of " + quoteName(s.name))
	}
	if n.kid("spPr", "blipFill") != nil || n.kid("pictureOptions") != nil {
		r.miss("the pictures its bars are filled with")
	}
	return s
}

func quoteName(s string) string { return `"` + s + `"` }

func first(ns []*node) *node {
	if len(ns) == 0 {
		return nil
	}
	return ns[0]
}

func (r *chartReader) tag(n *node, all *tag, g *plotGroup) *tag {
	t := &tag{look: r.d.base, inset: [4]float64{4, 2, 4, 2}, linked: true, sep: ", ", fill: paint{none: true}}
	if g.kind == "pie" {
		t.sep = "\n"
	}
	if all != nil {
		*t = *all
		t.dx, t.dy, t.text, t.gone = 0, 0, nil, false
	}
	t.gone = n.flag(false, "delete")
	t.look = r.b.textOf(n.kid("txPr"), t.look)
	if f := n.kid("numFmt"); f != nil {
		v := f.attr["sourceLinked"]
		// Where it is not said (openpyxl), Excel shows the cells' format.
		t.code, t.linked = f.attr["formatCode"], v != "0" && v != "false"
	}
	if p := r.b.paint(n.kid("spPr")); p.set {
		t.fill = p
	}
	if v := n.val("dLblPos"); v != "" {
		t.pos = v
	}
	if v := n.kid("separator"); v != nil {
		t.sep = v.text
	}
	t.value, t.series = n.flag(r.strict, "showVal"), n.flag(r.strict, "showSerName")
	t.category, t.part = n.flag(r.strict, "showCatName"), n.flag(r.strict, "showPercent")
	for _, x := range n.kid("extLst").deep("showDataLabelsRange") {
		if x.attr["val"] == "1" || x.attr["val"] == "true" {
			r.miss("the words its labels take from cells")
		}
	}
	body := n.kid("txPr", "bodyPr")
	if body == nil {
		body = n.kid("tx", "rich", "bodyPr")
	}
	for i, name := range []string{"lIns", "tIns", "rIns", "bIns"} {
		if v, err := strconv.ParseFloat(body.attrOr(name), 64); err == nil {
			t.inset[i] = v / emuPerPx
		}
	}
	if m := n.kid("layout", "manualLayout"); m != nil {
		t.dx, t.dy = m.numOr(0, "x"), m.numOr(0, "y")
	}
	if tx := n.kid("tx"); tx != nil {
		if rich := tx.kid("rich"); rich != nil {
			for _, p := range rich.named("p") {
				for _, f := range p.named("fld") {
					// Excel puts a value in place of these as it draws.
					if t := f.kid("t"); t != nil && strings.HasPrefix(t.text, "[") && strings.HasSuffix(t.text, "]") {
						t.text = ""
						r.miss("the words its labels take from cells")
					}
				}
				s := ""
				for i, rn := range r.runs(p, t.look) {
					if s += rn.text; i == 0 {
						t.look = rn.look
					}
				}
				t.text = append(t.text, s)
			}
		} else if v := r.data(tx, false); len(v) > 0 {
			t.text = []string{v[0].text}
		}
	}
	return t
}

// data reads what an element of a series refers to: the cells, and what the
// chart keeps of them where the cells cannot tell.
func (r *chartReader) data(n *node, visible bool) []datum {
	if n == nil {
		return nil
	}
	var src *node
	for _, k := range n.all() {
		switch k.name {
		case "numRef", "strRef", "multiLvlStrRef", "numLit", "strLit":
			src = k
		}
	}
	if src == nil {
		return nil
	}
	kept := src.kid("numCache")
	for _, name := range []string{"strCache", "multiLvlStrCache"} {
		if kept == nil {
			kept = src.kid(name)
		}
	}
	if strings.HasSuffix(src.name, "Lit") {
		kept = src
	}
	numbers := kept != nil && (kept.name == "numCache" || kept.name == "numLit")
	was := cached(kept, numbers)
	f := strings.TrimPrefix(strings.TrimSpace(src.kid("f").textOr()), "=")
	if f == "" {
		return was
	}
	got, ok := r.cells(f, visible)
	if !ok {
		if len(was) == 0 {
			r.miss("the values of " + f)
		}
		return was
	}
	for i := range got {
		if got[i].lost && got[i].text == "?" && i < len(was) { // not worked out
			got[i] = was[i]
		}
	}
	return got
}

func cached(n *node, numbers bool) []datum {
	if n == nil {
		return nil
	}
	pts := n.named("pt")
	if lvl := n.kid("lvl"); lvl != nil {
		pts = lvl.named("pt")
	}
	count := int(n.numOr(0, "ptCount"))
	out := make([]datum, clampInt(count, 0, 1<<16))
	code := n.kid("formatCode").textOr()
	for i := range out {
		out[i] = datum{num: math.NaN(), code: code}
	}
	for _, p := range pts {
		i, err := strconv.Atoi(p.attr["idx"])
		if err != nil || i < 0 || i >= len(out) {
			continue
		}
		out[i].text = p.kid("v").textOr()
		if c := p.attr["formatCode"]; c != "" {
			out[i].code = c
		}
		if numbers {
			if v, err := strconv.ParseFloat(strings.TrimSpace(out[i].text), 64); err == nil {
				out[i].num = v
				out[i].text = engine.FormatNumber(v, out[i].code, false)
			} else {
				out[i].lost = true
			}
		}
	}
	return out
}

func clampInt(v, lo, hi int) int { return min(hi, max(lo, v)) }

// focusFormula is what the bar that stands out is drawn over (charts sheets
// makes): the values of the rows called something, and zero for the others.
var focusFormula = regexp.MustCompile(`^IF\((.+?!\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)=("(?:[^"]|"")*"|[-0-9.eE+]+),(.+),0\)$`)

// sliceFormula is the same of a pie: what comes before the slice, the slice,
// and what comes after.
var sliceFormula = regexp.MustCompile(`^CHOOSE\(\{1,2,3\},SUM\(INDEX\((.+?),1\):INDEX\(.+?,MATCH\(TRUE,INDEX\((.+?!\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)=("(?:[^"]|"")*"|[-0-9.eE+]+),0\),0\)\)\)-`)

func (r *chartReader) cells(f string, visible bool) ([]datum, bool) {
	out, ok := r.areas(f, visible)
	if ok {
		return out, true
	}
	text, ok := r.b.named(f)
	if !ok {
		return nil, false
	}
	text = strings.TrimPrefix(strings.TrimSpace(text), "=")
	if out, ok := r.areas(text, visible); ok {
		return out, true
	}
	where, want, vals := "", "", ""
	slice := false
	if m := focusFormula.FindStringSubmatch(text); m != nil {
		where, want, vals = m[1], m[2], m[3]
	} else if m := sliceFormula.FindStringSubmatch(text); m != nil {
		vals, where, want, slice = m[1], m[2], m[3], true
	} else {
		return nil, false
	}
	names, ok1 := r.areas(where, visible)
	got, ok2 := r.areas(vals, visible)
	if !ok1 || !ok2 || len(names) != len(got) {
		return nil, false
	}
	isText := strings.HasPrefix(want, `"`)
	num, _ := strconv.ParseFloat(want, 64)
	if isText {
		want = strings.ReplaceAll(want[1:len(want)-1], `""`, `"`)
	}
	is := func(n datum) bool {
		if isText {
			return math.IsNaN(n.num) && strings.EqualFold(n.text, want)
		}
		return n.num == num
	}
	for _, v := range got {
		if v.lost { // not worked out, or an error: the chart's own values tell
			return nil, false
		}
	}
	if slice {
		parts := []datum{{}, {}, {}} // what comes before it, it, what comes after
		at := 0
		for i, v := range got {
			if at == 0 && is(names[i]) {
				at = 1
			} else if at == 1 {
				at = 2
			}
			if !math.IsNaN(v.num) {
				parts[at].num += v.num
			}
		}
		return parts, at > 0
	}
	for i, n := range names {
		if !is(n) || math.IsNaN(got[i].num) {
			got[i] = datum{num: 0, code: got[i].code}
		}
	}
	return got, true
}

// areas reads the cells of one or more ranges: Sheet!$B$2:$B$9.
func (r *chartReader) areas(f string, visible bool) ([]datum, bool) {
	f = strings.TrimSpace(f)
	if strings.HasPrefix(f, "(") && strings.HasSuffix(f, ")") {
		f = f[1 : len(f)-1]
	}
	var out []datum
	for _, one := range splitUnion(f) {
		s, rg, ok := r.sh.resolve(one)
		if !ok {
			return nil, false
		}
		used := s.Used()
		rg.R2, rg.C2 = min(rg.R2, max(used.R2, rg.R1, r.lastRow(rg))), min(rg.C2, max(used.C2, rg.C1))
		if rg.Rows() > 1 && rg.Cols() > 1 { // levels of categories: the inner one
			rg.C1 = rg.C2
			r.miss("the outer levels of its categories")
		}
		for row := rg.R1; row <= rg.R2; row++ {
			for col := rg.C1; col <= rg.C2; col++ {
				if visible && (s.RowHidden(row) || s.ColHidden(col)) {
					continue
				}
				out = append(out, r.cell(s, row, col))
			}
		}
	}
	return out, true
}

// lastRow keeps a range that is not whole columns as it is: rows without data
// are categories too.
func (r *chartReader) lastRow(rg grid.Range) int {
	if rg.R2 >= grid.MaxRows {
		return rg.R1
	}
	return min(rg.R2, rg.R1+1<<15)
}

func (r *chartReader) cell(s *grid.Sheet, row, col int) datum {
	v := r.sh.wb.Value(s, row, col)
	d := datum{num: math.NaN()}
	if v == nil || v.IsEmpty() {
		return d
	}
	d.code = r.sh.wb.FormatOf(v).Code
	if v.Pending {
		d.text, d.lost = "?", true
		return d
	}
	switch v.Kind {
	case grid.Number:
		d.num = v.Num
		d.text = engine.FormatNumber(v.Num, d.code, r.sh.wb.Date1904)
	case grid.Error:
		d.text, d.lost = v.Text, true
	case grid.Empty:
	default:
		d.word = v.Kind == grid.Text
		d.text = grid.Display(v, r.sh.wb.FormatOf(v), r.sh.wb.Date1904)
	}
	return d
}

func splitUnion(f string) (out []string) {
	quoted, from := false, 0
	for i, c := range f {
		switch {
		case c == '\'':
			quoted = !quoted
		case c == ',' && !quoted:
			out, from = append(out, f[from:i]), i+1
		}
	}
	return append(out, f[from:])
}

func splitLines(s string) []string {
	return strings.Split(strings.ReplaceAll(s, "\r\n", "\n"), "\n")
}

func splitWords(s string) []string {
	if w := strings.Fields(s); len(w) > 0 {
		return w
	}
	return []string{""}
}

// dayOf is the day of a date in a sheet.
func dayOf(v float64, d1904 bool) time.Time {
	from := time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)
	if d1904 {
		from = time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC)
	}
	return from.AddDate(0, 0, int(math.Floor(v)))
}

func serialOf(t time.Time, d1904 bool) float64 {
	return math.Round(t.Sub(dayOf(0, d1904)).Hours() / 24)
}
