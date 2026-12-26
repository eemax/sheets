package render

import (
	"cmp"
	"image"
	"image/color"
	"math"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/engine"
)

// Drawing a chart: what its part says, laid out as Excel does. Where Excel
// chooses for itself (the ends and steps of an axis, the room for labels), its
// choice is worked out from what it was seen to draw (testdata/charts).

// canvas is one chart being drawn, in pixels at scale 1.
type canvas struct {
	p          *painter
	d          *drawing
	x, y, w, h float64 // the chart
	// The plot, inside its axes.
	px0, py0, px1, py1 float64
	scales             map[*plotAxis]*scale
	slots              map[*plotAxis]*slots
	tags               []placedTag
}

// scale places values.
type scale struct {
	lo, hi, step float64
	log          float64
	reversed     bool
	horizontal   bool // it runs from left to right
	ticks        []float64
	from, to     float64 // pixels of its low and high end
}

func (s *scale) at(v float64) float64 {
	lo, hi := s.lo, s.hi
	if s.log > 0 {
		v, lo, hi = math.Log(math.Max(v, 1e-300)), math.Log(lo), math.Log(hi)
	}
	return s.from + (s.to-s.from)*(v-lo)/(hi-lo)
}

// base is where bars and areas stand: zero, or the end nearest to it.
func (s *scale) base() float64 {
	if s.log > 0 {
		return s.lo
	}
	return clampTo(0, s.lo, s.hi)
}

// slots places categories.
type slots struct {
	cats       []datum
	places     []float64 // of each point, counted in slots
	rank       []int     // of each point among the dates: labels and colours go by it
	count      float64
	mid        bool // points stand on the ends
	horizontal bool
	from, to   float64
	texts      []slotText
	axis       *plotAxis
	look       words
	plan       labelPlan
}

type slotText struct {
	at   float64
	text string
}

func (s *slots) center(place float64) float64 {
	if s.mid {
		return s.from + (s.to-s.from)*place/math.Max(s.count-1, 1)
	}
	return s.from + (s.to-s.from)*(place+0.5)/math.Max(s.count, 1)
}

func (s *slots) place(i int) float64 {
	if s.places == nil {
		return float64(i)
	}
	if i < len(s.places) {
		return s.places[i]
	}
	return math.NaN()
}

// index is the number the file knows a point by.
func (s *slots) index(i int) int {
	if s != nil && i < len(s.rank) {
		return s.rank[i]
	}
	return i
}

func (s *slots) band() float64 {
	if s.mid {
		return math.Abs(s.to-s.from) / math.Max(s.count-1, 1)
	}
	return math.Abs(s.to-s.from) / math.Max(s.count, 1)
}

// chart draws a chart in its box.
func (p *painter) chart(sh *sheet, pc placedChart) {
	c := p.canvas(pc)
	name := "the chart at " + pc.chart.Anchor
	if pc.chart.Title != "" {
		name = "the chart " + quoteName(pc.chart.Title)
	}
	miss := func(what string) {
		if !slices.Contains(sh.missing, what) {
			sh.missing = append(sh.missing, what)
		}
	}
	var err error
	if sh.book == nil {
		sh.book, err = readChartBook(sh.data)
	}
	if err == nil {
		c.d, err = sh.book.read(sh, pc.chart.Part)
	}
	if err != nil {
		p.box(c.x, c.y, c.x+c.w, c.y+c.h, color.NRGBA{255, 255, 255, 255})
		p.stroke([][]point{c.edge(0)}, outline{paint: paint{c: tintedInk}, w: 1})
		c.say("This chart could not be read")
		miss(name + " (its part of the file could not be read)")
		return
	}
	c.draw()
	for _, l := range c.d.left {
		miss("in " + name + ": " + l)
	}
}

func (p *painter) canvas(pc placedChart) *canvas {
	return &canvas{p: p, x: float64(pc.x), y: float64(pc.y), w: float64(pc.w), h: float64(pc.h)}
}

// say writes a line in the middle of the chart.
func (c *canvas) say(text string) {
	w := words{size: 11, italic: true, ink: tintedInk}
	c.p.write(text, w, c.x+(c.w-c.p.wide(text, w))/2, c.y+c.h/2)
}

// edge is the outline of the chart, its corners round by r.
func (c *canvas) edge(r float64) []point {
	x0, y0, x1, y1 := c.x+0.5, c.y+0.5, c.x+c.w-0.5, c.y+c.h-0.5
	if r <= 0 {
		return []point{{x0, y0}, {x1, y0}, {x1, y1}, {x0, y1}, {x0, y0}}
	}
	var f []point
	for q, m := range []point{{x1 - r, y0 + r}, {x1 - r, y1 - r}, {x0 + r, y1 - r}, {x0 + r, y0 + r}} {
		for k := 0; k <= 8; k++ {
			a := -math.Pi/2 + math.Pi/2*(float64(q)+float64(k)/8)
			f = append(f, point{m[0] + r*math.Cos(a), m[1] + r*math.Sin(a)})
		}
	}
	return append(f, f[0])
}

func (c *canvas) draw() {
	d := c.d
	if d.round {
		r := math.Min(12, math.Min(c.w, c.h)/8)
		if !d.frame.fill.none {
			c.p.polygon(c.edge(r), d.frame.fill.c)
		}
		c.p.stroke([][]point{c.edge(r)}, d.frame.line)
	} else {
		if !d.frame.fill.none {
			c.p.box(c.x, c.y, c.x+c.w, c.y+c.h, d.frame.fill.c)
		}
		c.p.stroke([][]point{c.edge(0)}, d.frame.line)
	}

	// What is left of the chart for the plot.
	x0, y0, x1, y1 := c.x+10, c.y+10, c.x+c.w-12, c.y+c.h-10
	if d.title != nil {
		if bottom := c.title(); !d.title.overlay {
			y0 = bottom + 6
		}
	}
	var known []*plotGroup
	for _, g := range d.groups {
		if what, no := chartNames[g.kind]; no {
			c.say(strings.ToUpper(what[:1]) + what[1:] + ": sheets render does not draw this kind")
			d.left = append(d.left, what)
			continue
		}
		known = append(known, g)
	}
	if d.groups = known; len(known) == 0 {
		return
	}
	if d.legend != nil {
		x0, y0, x1, y1 = c.legend(x0, y0, x1, y1)
	}
	// As Excel lays them: areas, bars, lines, points; those on the second axes
	// over the rest.
	slices.SortStableFunc(d.groups, func(a, b *plotGroup) int { return a.rank() - b.rank() })
	if d.groups[0].kind == "pie" {
		c.pies(x0, y0, x1, y1)
		c.writeTags()
		return
	}
	if len(d.shown()) == 0 {
		return
	}
	c.place(x0, y0, x1, y1)
	if c.px1-c.px0 < 8 || c.py1-c.py0 < 8 {
		c.say("too small to draw")
		d.left = append(d.left, "its plot, which has no room")
		return
	}
	if !d.plot.fill.none {
		c.p.box(c.px0, c.py0, c.px1, c.py1, d.plot.fill.c)
	}
	c.gridlines()
	c.p.clip = c.clipTo(0)
	for _, g := range d.groups {
		if g.kind == "area" {
			c.areas(g)
		}
	}
	for _, g := range d.groups {
		if g.kind == "bar" {
			c.bars(g)
		}
	}
	c.p.clip = image.Rectangle{}
	c.axisLines()
	for _, g := range d.groups {
		c.p.clip = c.clipTo(8)
		switch g.kind {
		case "line":
			c.lines(g)
		case "scatter", "bubble":
			c.scatter(g)
		}
		c.p.clip = image.Rectangle{}
	}
	if !d.plot.line.none {
		c.p.stroke([][]point{{{c.px0, c.py0}, {c.px1, c.py0}, {c.px1, c.py1}, {c.px0, c.py1}, {c.px0, c.py0}}}, d.plot.line)
	}
	c.axisWords()
	c.writeTags()
}

// clipTo is the plot and a little more, in the image's pixels.
func (c *canvas) clipTo(more float64) image.Rectangle {
	a, b := c.p.device(point{c.px0 - more - 1, c.py0 - more - 1}), c.p.device(point{c.px1 + more + 1, c.py1 + more + 1})
	return image.Rect(int(a[0]), int(a[1]), int(math.Ceil(b[0])), int(math.Ceil(b[1])))
}

func (g *plotGroup) rank() int {
	r := map[string]int{"area": 0, "bar": 1, "line": 2, "scatter": 3, "bubble": 4}[g.kind]
	if g.second {
		r += 10
	}
	return r
}

// title writes the chart's title and gives where it ends.
func (c *canvas) title() float64 {
	t := c.d.title
	most := c.w * 0.8
	var lines [][]run
	for _, l := range t.lines {
		lines = append(lines, c.foldRuns(l, most)...)
	}
	wide, high := 0.0, 0.0
	for _, l := range lines {
		w, h := c.sizeOf(l)
		wide, high = math.Max(wide, w), high+h
	}
	x, y := c.x+(c.w-wide)/2, c.y+7
	if t.layout != nil {
		if !math.IsNaN(t.layout.x) {
			x = c.x + t.layout.x*c.w + 4
		}
		if !math.IsNaN(t.layout.y) {
			y = c.y + t.layout.y*c.h + 2
		}
	}
	for _, l := range lines {
		w, h := c.sizeOf(l)
		at := x + (wide-w)/2
		if t.left {
			at = x
		}
		c.writeRuns(l, at, y+h/2)
		y += h
	}
	return y
}

func (c *canvas) sizeOf(l []run) (w, h float64) {
	for _, r := range l {
		w, h = w+c.p.wide(r.text, r.look), math.Max(h, r.look.line())
	}
	if h == 0 {
		h = c.d.base.line()
	}
	return w, h
}

func (c *canvas) writeRuns(l []run, x, y float64) {
	for _, r := range l {
		c.p.write(r.text, r.look, x, y)
		x += c.p.wide(r.text, r.look)
	}
}

// foldRuns breaks a paragraph into lines.
func (c *canvas) foldRuns(l []run, most float64) (out [][]run) {
	if len(l) == 1 {
		for _, s := range c.p.fold(l[0].text, l[0].look, most) {
			out = append(out, []run{{s, l[0].look}})
		}
		return out
	}
	if len(l) == 0 {
		return nil
	}
	// Words in several looks, one after another.
	var line []run
	wide := 0.0
	for _, r := range l {
		for i, word := range strings.SplitAfter(r.text, " ") {
			w := c.p.wide(strings.TrimRight(word, " "), r.look)
			if len(line) > 0 && wide+w > most && (i > 0 || strings.HasSuffix(line[len(line)-1].text, " ")) {
				out, line, wide = append(out, line), nil, 0
			}
			if n := len(line); n > 0 && line[n-1].look == r.look {
				line[n-1].text += word
			} else {
				line = append(line, run{word, r.look})
			}
			wide += c.p.wide(word, r.look)
		}
	}
	return append(out, line)
}

// --- the legend

type key struct {
	name  string
	kind  string // bar, line
	shape shape
	mark  marker
}

func (d *drawing) keys() (out []key) {
	i := 0
	add := func(k key) {
		if !d.legend.hidden[i] {
			out = append(out, k)
		}
		i++
	}
	var groups []*plotGroup
	groups = append(groups, d.groups...)
	slices.SortStableFunc(groups, func(a, b *plotGroup) int { return a.rank() - b.rank() })
	for _, g := range groups {
		if g.kind == "pie" || g.byPoint(d) {
			if len(g.series) == 0 || g.series[0].focus {
				continue
			}
			s := g.series[0]
			for k := range s.vals {
				name := itoa(k + 1)
				if k < len(s.cats) {
					name = s.cats[k].text
				}
				add(key{name: name, kind: "bar", shape: s.pointShape(k, true, d.accents)})
			}
			continue
		}
		from := len(out)
		for _, s := range g.series {
			k := key{name: s.name, kind: "bar", shape: s.shape}
			if g.kind == "line" || g.kind == "scatter" {
				k.kind, k.mark = "line", s.marker
			}
			if g.kind == "bubble" {
				k.kind = "bar"
			}
			add(k)
		}
		if g.stacked && !g.horizontal && (d.legend.pos == "r" || d.legend.pos == "l" || d.legend.pos == "tr") {
			slices.Reverse(out[from:]) // as the parts lie on each other
		}
	}
	return out
}

// byPoint tells whether each point has a colour of its own.
func (g *plotGroup) byPoint(d *drawing) bool {
	return g.vary && g.kind == "bar" && len(d.shown()) == 1 && len(g.series) > 0 && !g.series[0].shape.fill.set
}

func (s *plotSeries) pointShape(i int, vary bool, accent func(int) color.NRGBA) shape {
	if sh, ok := s.points[i]; ok {
		return sh
	}
	sh := s.shape
	if vary {
		sh.fill = paint{c: accent(i)}
	}
	return sh
}

func (c *canvas) legend(x0, y0, x1, y1 float64) (float64, float64, float64, float64) {
	l := c.d.legend
	keys := c.d.keys()
	if len(keys) == 0 {
		return x0, y0, x1, y1
	}
	keyWide := 7.0
	for _, k := range keys {
		if k.kind == "line" {
			keyWide = 27
		}
	}
	const gap, between = 4, 20
	line := l.look.line()
	wide, all := 0.0, 0.0
	for i := range keys {
		keys[i].name = c.p.short(keys[i].name, l.look, c.w*0.4)
		w := keyWide + gap + c.p.wide(keys[i].name, l.look)
		wide, all = math.Max(wide, w), all+w
	}
	bx, by, bw, bh := 0.0, 0.0, 0.0, 0.0
	side := l.pos == "r" || l.pos == "l" || l.pos == "tr"
	rows := 1
	switch {
	case l.layout != nil && l.layout.hasSize:
		m := l.layout
		bx, by, bw, bh = c.x+m.x*c.w, c.y+m.y*c.h, m.w*c.w, m.h*c.h
		side = bw < all+float64(len(keys))*4 && bh > line*1.6
	case side:
		bw, bh = wide+12, float64(len(keys))*(line+3)
		bx, by = x1-bw+4, (y0+y1)/2-bh/2
		if l.pos == "l" {
			bx = x0
		}
		if l.pos == "tr" {
			by = y0
		}
		by = math.Max(by, y0)
	default:
		bw = all + float64(len(keys)-1)*between + 24
		if bw > x1-x0 {
			rows = int(math.Ceil(bw / (x1 - x0)))
			bw = x1 - x0
		}
		bh = float64(rows)*line + 4
		bx, by = c.x+(c.w-bw)/2, y0
		if l.pos == "b" {
			by = y1 - bh
		}
	}
	draw := func(k key, x, y float64) {
		if k.kind == "line" {
			c.p.straight(x, y, x+keyWide, y, k.shape.line)
			c.mark(k.mark, x+keyWide/2, y)
		} else {
			fill := k.shape.fill
			if !fill.none {
				c.p.box(x+keyWide/2-3.5, y-3.5, x+keyWide/2+3.5, y+3.5, fill.c)
			}
			if !k.shape.line.none && k.shape.line.set {
				k.shape.line.w = 1
				x += keyWide/2 - 3.5
				c.p.stroke([][]point{{{x, y - 3.5}, {x + 7, y - 3.5}, {x + 7, y + 3.5}, {x, y + 3.5}, {x, y - 3.5}}}, k.shape.line)
				x -= keyWide/2 - 3.5
			}
		}
		c.p.write(k.name, l.look, x+keyWide+gap, y)
	}
	if side {
		step := math.Min(line+3, bh/float64(len(keys)))
		if l.layout != nil && l.layout.hasSize {
			step = bh / float64(len(keys))
		}
		for i, k := range keys {
			draw(k, bx+6, by+step*(float64(i)+0.5))
		}
	} else {
		per := (len(keys) + rows - 1) / rows
		for r := range rows {
			row := keys[min(r*per, len(keys)):min((r+1)*per, len(keys))]
			x := bx + 17
			if l.layout == nil {
				x = bx + 12
			}
			for _, k := range row {
				draw(k, x, by+bh*(float64(r)+0.5)/float64(rows))
				x += keyWide + gap + c.p.wide(k.name, l.look) + between
			}
		}
	}
	if l.overlay {
		return x0, y0, x1, y1
	}
	switch l.pos {
	case "l":
		x0 = math.Max(x0, bx+bw+6)
	case "t":
		y0 = math.Max(y0, by+bh+4)
	case "b":
		y1 = math.Min(y1, by-4)
	default:
		x1 = math.Min(x1, bx-6)
	}
	return x0, y0, x1, y1
}

// --- the plot's place and its axes

// place works out the scales, and the plot between the words of its axes.
func (c *canvas) place(x0, y0, x1, y1 float64) {
	d := c.d
	outer := true
	if m := d.inner; m != nil && m.hasSize {
		x0, y0 = c.x+m.x*c.w, c.y+m.y*c.h
		x1, y1 = x0+m.w*c.w, y0+m.h*c.h
		outer = !m.inner
	}
	c.px0, c.py0, c.px1, c.py1 = x0, y0, x1, y1
	c.fit()
	if !outer {
		// Words that would stand below the chart push the plot up.
		over := 0.0
		for a, s := range c.slots {
			if at, low := c.wordsAt(a); !a.deleted && a.place != "none" && !s.horizontal && low && s.plan.turn == 0 {
				most := 0
				for _, ls := range s.plan.lines {
					most = max(most, len(ls))
				}
				over = math.Max(over, at+c.under(a)+float64(most)*a.look.line()-(c.y+c.h-2))
			}
		}
		if over > 0 && over < c.py0-c.y {
			c.py0, c.py1 = c.py0-over, c.py1-over
			c.fit()
		}
		return
	}
	// Twice: the words decide the plot's size, and its size the words.
	for range 2 {
		l, t, r, b := c.margins()
		c.px0, c.py0, c.px1, c.py1 = x0+l, y0+t, x1-r, y1-b
		if c.px1-c.px0 < 8 || c.py1-c.py0 < 8 {
			return
		}
		c.fit()
	}
}

// fit sets the scales and slots for the plot as it lies.
func (c *canvas) fit() {
	for _, g := range c.d.groups {
		if g.val == nil {
			g.val = &plotAxis{kind: "valAx", deleted: true, min: math.NaN(), max: math.NaN(), major: math.NaN(), per: 1, look: c.d.base}
		}
		if g.cat == nil {
			g.cat = &plotAxis{kind: "catAx", deleted: true, min: math.NaN(), max: math.NaN(), major: math.NaN(), per: 1, look: c.d.base}
		}
	}
	c.scales, c.slots = map[*plotAxis]*scale{}, map[*plotAxis]*slots{}
	for _, g := range c.d.groups {
		if c.scales[g.val] == nil {
			c.scales[g.val] = c.valueScale(g.val, g.horizontal)
		}
		if g.kind == "scatter" || g.kind == "bubble" {
			if c.scales[g.cat] == nil {
				c.scales[g.cat] = c.xScale(g.cat)
			}
		} else if c.slots[g.cat] == nil {
			c.slots[g.cat] = c.catSlots(g.cat, g.val, g.horizontal)
		}
	}
}

type reach struct {
	lo, hi float64
	any    bool
}

func (r *reach) see(v float64) {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return
	}
	if !r.any {
		r.lo, r.hi, r.any = v, v, true
	}
	r.lo, r.hi = math.Min(r.lo, v), math.Max(r.hi, v)
}

func (c *canvas) valueScale(a *plotAxis, horizontal bool) *scale {
	var r reach
	pct := false
	for _, g := range c.d.groups {
		if g.val != a {
			continue
		}
		if !g.stacked {
			for _, s := range g.series {
				for _, v := range s.vals {
					r.see(v.num)
				}
			}
			continue
		}
		pct = pct || g.pct
		for i := range g.points() {
			if g.kind == "line" { // each line stands on the sum before it
				sum := 0.0
				for _, s := range g.series {
					sum += g.part(s, i)
					r.see(sum)
				}
				continue
			}
			g.stack(i, &r)
		}
	}
	s := &scale{log: a.log, reversed: a.reversed, horizontal: horizontal}
	if horizontal {
		s.from, s.to = c.px0, c.px1
	} else {
		s.from, s.to = c.py1, c.py0
	}
	c.steps(s, a, r, pct)
	return s
}

// stack sees where each part of a point ends, as Excel looks at it: the ones below zero
// stand under it, the others over it.
func (g *plotGroup) stack(i int, r *reach) {
	pos, neg := 0.0, 0.0
	for _, s := range g.series {
		if v := g.part(s, i); v < 0 {
			neg += v
			r.see(neg)
		} else if !math.IsNaN(s.at(i)) {
			pos += v
			r.see(pos)
		}
	}
}

func (c *canvas) xScale(a *plotAxis) *scale {
	var r reach
	for _, g := range c.d.groups {
		if g.cat != a {
			continue
		}
		for _, s := range g.series {
			for i := range s.vals {
				r.see(s.x(i))
			}
		}
	}
	s := &scale{log: a.log, reversed: a.reversed, horizontal: true, from: c.px0, to: c.px1}
	c.steps(s, a, r, false)
	return s
}

// x is where a point of a scatter plot stands: its place, where the file gives
// no numbers.
func (s *plotSeries) x(i int) float64 {
	for _, v := range s.xs {
		if v.word {
			return float64(i + 1)
		}
	}
	if len(s.xs) == 0 {
		return float64(i + 1)
	}
	if i < len(s.xs) {
		return s.xs[i].num
	}
	return math.NaN()
}

// steps sets the ends and ticks of a scale: as the file says, or as Excel
// chooses them.
func (c *canvas) steps(s *scale, a *plotAxis, r reach, pct bool) {
	if s.reversed {
		s.from, s.to = s.to, s.from
	}
	long := math.Abs(s.to - s.from)
	if s.log > 1 {
		if !r.any || r.hi <= 0 {
			r.lo, r.hi = 1, 10
		}
		base := math.Log(s.log)
		s.lo, s.hi = math.Pow(s.log, math.Floor(math.Log(math.Max(r.lo, 1e-9))/base+1e-9)), math.Pow(s.log, math.Ceil(math.Log(r.hi)/base-1e-9))
		if r.lo >= 1 {
			s.lo = math.Min(s.lo, r.hi)
		}
		if a.min > 0 {
			s.lo = a.min
		}
		if a.max > 0 {
			s.hi = a.max
		}
		if s.hi <= s.lo {
			s.hi = s.lo * s.log
		}
		for v := s.lo; v <= s.hi*1.0001 && len(s.ticks) < 60; v *= s.log {
			s.ticks = append(s.ticks, v)
		}
		return
	}
	s.log = 0
	most := int(long / (a.look.line() * 1.2))
	if s.horizontal {
		text := c.tick(a, math.Max(math.Abs(r.lo), math.Abs(r.hi)))
		most = int(long / (c.p.wide(text, a.look)*1.25 + 8))
	}
	most = clampInt(most, 1, 10)
	if pct {
		r.lo, r.hi = math.Max(-1, math.Min(0, r.lo)), math.Min(1, math.Max(0, r.hi))
	}
	s.lo, s.hi, s.step = autoScale(r, a.min, a.max, a.major, most, pct)
	from := s.lo
	for k := 0; k <= 1000; k++ {
		v := from + float64(k)*s.step
		if v > s.hi+s.step*1e-6 {
			break
		}
		if math.Abs(v) < s.step*1e-6 {
			v = 0
		}
		s.ticks = append(s.ticks, v)
	}
}

// autoScale gives an axis' ends and step. Those the file sets are kept (NaN for
// the others). Excel leaves a twentieth of the reach free over the highest
// value, starts from zero unless all values lie within a sixth of the highest,
// and takes the smallest step of 1, 2 or 5 that gives no more than most.
func autoScale(r reach, min, max, step float64, most int, pct bool) (lo, hi, by float64) {
	lo, hi = r.lo, r.hi
	if !r.any {
		lo, hi = 0, 1
	}
	if !math.IsNaN(min) {
		lo = math.Min(min, hi)
	}
	if !math.IsNaN(max) {
		hi = math.Max(max, lo)
	}
	if hi == lo {
		switch {
		case lo > 0:
			lo = 0
		case hi < 0:
			hi = 0
		default:
			hi = lo + 1
		}
	}
	low, high := lo, hi
	if !pct {
		switch {
		case lo >= 0 && (hi-lo)/hi > 1./6:
			low, high = 0, hi+hi*0.05
		case lo >= 0:
			low, high = math.Max(0, lo-(hi-lo)/2), hi+(hi-lo)*0.05
		case hi <= 0 && (hi-lo)/-lo > 1./6:
			low, high = lo+lo*0.05, 0
		case hi <= 0:
			low, high = lo-(hi-lo)*0.05, math.Min(0, hi+(hi-lo)/2)
		default:
			low, high = lo-(hi-lo)*0.05, hi+(hi-lo)*0.05
		}
	}
	ends := func(by float64) (float64, float64) {
		a, b := math.Floor(low/by+1e-9)*by, math.Ceil(high/by-1e-9)*by
		if !math.IsNaN(min) {
			a = min
		}
		if !math.IsNaN(max) {
			b = max
		}
		if b <= a {
			b = a + by
		}
		return a, b
	}
	if step > 0 {
		lo, hi = ends(step)
		if (hi-lo)/step <= 1000 {
			return lo, hi, step
		}
	}
	size := math.Pow(10, math.Floor(math.Log10(math.Max(high-low, 1e-300)))-2)
	for k := 0; k < 40; k++ {
		by = size * []float64{1, 2, 5}[k%3]
		if k%3 == 2 {
			size *= 10
		}
		lo, hi = ends(by)
		if (hi-lo)/by <= float64(most)+1e-6 {
			break
		}
	}
	return lo, hi, by
}

// tick is the text of a value on an axis.
func (c *canvas) tick(a *plotAxis, v float64) string {
	code := a.code
	if a.linked || code == "" {
		code = c.codeOf(a)
	}
	v /= a.per
	if r := math.Round(v*1e12) / 1e12; math.Abs(v) < 1e3 && math.Abs(v) > 1e-6 {
		v = r // no noise of adding steps up
	}
	return engine.FormatNumber(v, code, c.d.d1904)
}

// codeOf is the number format of the first cell an axis shows.
func (c *canvas) codeOf(a *plotAxis) string {
	for _, g := range c.d.groups {
		if g.val == a && g.pct {
			return "0%"
		}
		for _, s := range g.series {
			from := s.vals
			if g.cat == a {
				from = s.xs
			} else if g.val != a {
				continue
			}
			for _, v := range from {
				if v.code != "" {
					return v.code
				}
			}
		}
	}
	return "General"
}

// points is how many points the longest series of a group has.
func (g *plotGroup) points() int {
	n := 0
	for _, s := range g.series {
		n = max(n, len(s.vals))
	}
	return n
}

// part is what a series adds to a stack.
func (g *plotGroup) part(s *plotSeries, i int) float64 {
	v := s.at(i)
	if math.IsNaN(v) {
		return 0
	}
	if g.pct {
		sum := 0.0
		for _, o := range g.series {
			if w := o.at(i); !math.IsNaN(w) {
				sum += math.Abs(w)
			}
		}
		if sum == 0 {
			return 0
		}
		return v / sum
	}
	return v
}

func (c *canvas) catSlots(a, val *plotAxis, horizontal bool) *slots {
	s := &slots{horizontal: horizontal, axis: a, look: a.look, mid: val.mid}
	n := 0
	for _, g := range c.d.groups {
		if g.cat != a {
			continue
		}
		if g.kind == "bar" {
			s.mid = false
		}
		n = max(n, g.points())
		for _, sr := range g.series {
			if s.cats == nil {
				s.cats = sr.cats
			}
		}
	}
	n = max(n, len(s.cats))
	s.count = float64(n)
	if horizontal {
		s.from, s.to = c.py1, c.py0
	} else {
		s.from, s.to = c.px0, c.px1
	}
	if a.reversed {
		s.from, s.to = s.to, s.from
	}
	code := a.code
	name := func(i int) string {
		if i >= len(s.cats) {
			if len(s.cats) > 0 {
				return ""
			}
			return itoa(i + 1)
		}
		v := s.cats[i]
		if !math.IsNaN(v.num) && !a.linked && code != "" {
			return engine.FormatNumber(v.num, code, c.d.d1904)
		}
		return v.text
	}
	dated := a.auto || a.kind == "dateAx"
	first, last := math.Inf(1), math.Inf(-1)
	for _, v := range s.cats {
		if math.IsNaN(v.num) {
			dated = dated && a.kind == "dateAx" && v.text == ""
			continue
		}
		if a.auto {
			p := engine.DatePartsOf(v.num, v.code)
			dated = dated && (p.Year || p.Month || p.Day)
		}
		first, last = math.Min(first, v.num), math.Max(last, v.num)
	}
	dated = dated && first <= last && last-first < 1<<20
	if dated {
		c.dates(s, a, first, last)
	} else {
		for i := range n {
			s.texts = append(s.texts, slotText{float64(i), name(i)})
		}
	}
	s.plan = c.planLabels(s, dated)
	return s
}

// dates places points on an axis of time.
func (c *canvas) dates(s *slots, a *plotAxis, first, last float64) {
	d1904 := c.d.d1904
	unit := a.baseUnit
	if unit == "" {
		gap := math.Inf(1)
		var days []float64
		for _, v := range s.cats {
			if !math.IsNaN(v.num) {
				days = append(days, v.num)
			}
		}
		slices.Sort(days)
		for i := 1; i < len(days); i++ {
			if g := days[i] - days[i-1]; g >= 1 {
				gap = math.Min(gap, g)
			}
		}
		switch {
		case gap >= 365 && !math.IsInf(gap, 0):
			unit = "years"
		case gap >= 28 && !math.IsInf(gap, 0):
			unit = "months"
		default:
			unit = "days"
		}
	}
	count := func(v float64) float64 {
		t := dayOf(v, d1904)
		switch unit {
		case "years":
			return float64(t.Year())
		case "months":
			return float64(t.Year()*12 + int(t.Month()))
		}
		return math.Floor(v)
	}
	from := count(first)
	order := make([]int, len(s.cats))
	for i, v := range s.cats {
		order[i] = i
		if math.IsNaN(v.num) { // on no day: not drawn, and counted last
			s.places = append(s.places, math.NaN())
		} else {
			s.places = append(s.places, count(v.num)-from)
		}
	}
	key := func(i int) float64 {
		if v := s.cats[i].num; !math.IsNaN(v) {
			return v
		}
		return math.Inf(1)
	}
	slices.SortStableFunc(order, func(a, b int) int { return cmp.Compare(key(a), key(b)) })
	s.rank = make([]int, len(order))
	for k, i := range order {
		s.rank[i] = k
	}
	s.count = count(last) - from + 1
	code := a.code
	if a.linked || code == "" {
		for _, v := range s.cats {
			if code = v.code; code != "" {
				break
			}
		}
	}
	at := func(k float64) string {
		t := dayOf(first, d1904)
		switch unit {
		case "years":
			t = t.AddDate(int(k), 0, 0)
		case "months":
			t = t.AddDate(0, int(k), 1-t.Day())
		default:
			t = t.AddDate(0, 0, int(k))
		}
		return engine.FormatNumber(serialOf(t, d1904), code, d1904)
	}
	step := 0.0
	if a.major > 0 {
		step = a.major
		switch a.stepUnit {
		case "years":
			step *= map[string]float64{"days": 365.25, "months": 12, "years": 1}[unit]
		case "months":
			step *= map[string]float64{"days": 30.4375, "months": 1}[unit]
		}
	}
	if step < 1 {
		wide := c.p.wide(at(0), a.look) + 10
		if s.horizontal {
			wide = a.look.line()
		}
		need := wide / math.Max(s.band(), 1e-6)
		steps := []float64{1, 2, 7, 14, 30.4375, 61, 91.3, 182.6, 365.25, 730.5, 1826}
		if unit == "months" {
			steps = []float64{1, 2, 3, 4, 6, 12, 24, 60, 120}
		} else if unit == "years" {
			steps = []float64{1, 2, 5, 10, 20, 50}
		}
		step = steps[len(steps)-1]
		for _, k := range steps {
			if k >= need {
				step = k
				break
			}
		}
	}
	if months := a.major * map[string]float64{"months": 1, "years": 12}[a.stepUnit]; unit == "days" && months >= 1 {
		// The same day of each month, however long the months are.
		for n := 0; len(s.texts) < 2000; n += int(months) {
			k := count(serialOf(dayOf(first, d1904).AddDate(0, n, 0), d1904)) - from
			if k >= s.count {
				return
			}
			s.texts = append(s.texts, slotText{k, at(k)})
		}
	}
	for k := 0.0; k < s.count && len(s.texts) < 2000; k += step {
		s.texts = append(s.texts, slotText{math.Round(k), at(math.Round(k))})
	}
}

// labelPlan is how the categories are written.
type labelPlan struct {
	lines [][]string // of each text
	turn  float64
	every int
	size  float64 // the room they take from the axis outwards
}

func (c *canvas) planLabels(s *slots, dated bool) labelPlan {
	a := s.axis
	look := a.look
	line := look.line()
	p := labelPlan{every: 1}
	wide, word := 0.0, 0.0
	for _, t := range s.texts {
		wide = math.Max(wide, c.p.wide(t.text, look))
		for _, w := range splitWords(t.text) {
			word = math.Max(word, c.p.wide(w, look))
		}
	}
	band := s.band()
	if dated && len(s.texts) > 1 {
		band *= s.texts[1].at - s.texts[0].at
	}
	if s.horizontal {
		p.every = max(a.skip, int(math.Ceil(line*0.9/math.Max(band, 0.1))))
		most := c.px0 - c.x - 14
		if c.d.inner == nil || !c.d.inner.inner {
			most = c.w * 0.4
		}
		room := max(1, int(band*float64(p.every)/line))
		for _, t := range s.texts {
			ls := c.p.fold(t.text, look, math.Max(most, 20))
			if len(ls) > room {
				ls = append(ls[:room-1:room-1], strings.Join(ls[room-1:], " "))
			}
			for i := range ls {
				ls[i] = c.p.short(ls[i], look, math.Max(most, 20))
				p.size = math.Max(p.size, c.p.wide(ls[i], look))
			}
			p.lines = append(p.lines, ls)
		}
		p.size += 10
		return p
	}
	lying := func(every int, folded bool) {
		p.every = every
		most := 0
		for _, t := range s.texts {
			ls := []string{t.text}
			if folded {
				ls = c.p.fold(t.text, look, band*float64(every)-3)
			}
			most = max(most, len(ls))
			p.lines = append(p.lines, ls)
		}
		p.size = 6 + line*float64(most)
	}
	standing := func(turn float64) {
		sin, cos := math.Sincos(math.Abs(turn) * math.Pi / 180)
		p.turn = turn
		if p.every = a.skip; p.every < 1 {
			p.every = max(1, int(math.Ceil(line*0.95/math.Max(sin, 0.3)/math.Max(band, 0.1))))
		}
		most := c.h * 0.35
		for _, t := range s.texts {
			p.lines = append(p.lines, []string{c.p.short(t.text, look, most/math.Max(sin, 0.3))})
		}
		p.size = 6 + math.Min(wide*sin, most) + line*cos
	}
	numbers := len(s.cats) > 0 && !math.IsNaN(s.cats[0].num)
	switch {
	case look.turned && look.turn != 0:
		standing(look.turn)
	case a.skip > 0:
		lying(a.skip, !dated && !numbers)
	case wide <= band-1 || len(s.texts) < 2:
		lying(1, false)
	case dated || numbers || look.turned && word > band-3:
		lying(int(math.Ceil((wide+6)/math.Max(band, 0.1))), false)
	default:
		lying(1, true)
		most := 0
		for _, ls := range p.lines {
			most = max(most, len(ls))
		}
		if look.turned || word <= band-3 && most <= 3 {
			break
		}
		p = labelPlan{}
		if band >= line*0.9 {
			standing(-45)
		} else {
			standing(-90)
		}
	}
	return p
}

// sideOf is where an axis stands along the other one, from 0 (its low end) to
// 1. crossing is the value it goes through; NaN for its ends.
func (c *canvas) sideOf(a *plotAxis) (at float64, far bool) {
	var on *plotAxis
	for _, g := range c.d.groups {
		if g.cat == a {
			on = g.val
		} else if g.val == a {
			on = g.cat
		}
	}
	if on == nil {
		return 0, false
	}
	if s := c.scales[on]; s != nil {
		v := s.base()
		switch {
		case !math.IsNaN(a.crossesAt):
			v = clampTo(a.crossesAt, s.lo, s.hi)
		case a.crosses == "max":
			v = s.hi
		case a.crosses == "min":
			v = s.lo
		}
		return s.at(v), a.crosses == "max"
	}
	if s := c.slots[on]; s != nil {
		if a.crosses == "max" {
			return s.to, true
		}
		if v := a.crossesAt; !math.IsNaN(v) && v > 1 && s.count > 0 {
			return s.from + (s.to-s.from)*clampTo((v-1)/s.count, 0, 1), v > s.count
		}
		return s.from, false
	}
	return 0, false
}

// lies tells whether an axis runs from left to right.
func (c *canvas) lies(a *plotAxis) bool {
	if s := c.scales[a]; s != nil {
		return s.horizontal
	}
	if s := c.slots[a]; s != nil {
		return !s.horizontal
	}
	return a.kind != "valAx"
}

// wordsAt is where an axis' labels stand: the line they hang from, and
// whether on the low side of it (under it, or to its left).
func (c *canvas) wordsAt(a *plotAxis) (at float64, low bool) {
	lies := c.lies(a)
	ends := []float64{c.px0, c.px1}
	if lies {
		ends = []float64{c.py1, c.py0}
	}
	line, _ := c.sideOf(a)
	// The low side is the start of the axis it crosses, wherever that is.
	start, end := ends[0], ends[1]
	for _, g := range c.d.groups {
		on := g.cat
		if g.cat == a {
			on = g.val
		} else if g.val != a {
			continue
		}
		if on.reversed {
			start, end = end, start
		}
		break
	}
	switch a.place {
	case "low":
		return start, start == ends[0]
	case "high":
		return end, end == ends[0]
	}
	return line, math.Abs(line-ends[1]) > 1
}

// room is what the words of an axis take from its line outwards.
func (c *canvas) room(a *plotAxis) float64 {
	if a.deleted {
		return 0
	}
	size := 0.0
	if a.place != "none" {
		if s := c.slots[a]; s != nil {
			size = s.plan.size
		} else if s := c.scales[a]; s != nil {
			if s.horizontal {
				size = 6 + a.look.line()
			} else {
				for _, v := range s.ticks {
					size = math.Max(size, c.p.wide(c.tick(a, v), a.look)+10)
				}
			}
		}
	}
	if a.title != nil && !a.title.overlay {
		size += c.captionHigh(a.title) + 5
	}
	return size
}

func (c *canvas) captionHigh(t *caption) float64 {
	h := 0.0
	for _, l := range t.lines {
		_, high := c.sizeOf(l)
		h += high
	}
	return h
}

func (c *canvas) usedAxes() (out []*plotAxis) {
	for _, g := range c.d.groups {
		for _, a := range []*plotAxis{g.cat, g.val} {
			if !slices.Contains(out, a) {
				out = append(out, a)
			}
		}
	}
	return out
}

func (c *canvas) margins() (l, t, r, b float64) {
	for _, a := range c.usedAxes() {
		room := c.room(a)
		at, low := c.wordsAt(a)
		if c.lies(a) {
			if low {
				b = math.Max(b, room-(c.py1-at))
			} else {
				t = math.Max(t, room-(at-c.py0))
			}
			if s := c.scales[a]; s != nil && len(s.ticks) > 0 && !a.deleted { // half the last number stands out
				r = math.Max(r, c.p.wide(c.tick(a, s.hi), a.look)/2-4)
			}
			continue
		}
		if low {
			l = math.Max(l, room-(at-c.px0))
		} else {
			r = math.Max(r, room-(c.px1-at))
		}
		t = math.Max(t, a.look.line()/2-4)
	}
	return l, t, r, b
}

func (c *canvas) gridlines() {
	for _, a := range c.usedAxes() {
		if a.grid == nil {
			continue
		}
		var at []float64
		if s := c.scales[a]; s != nil {
			for _, v := range s.ticks {
				at = append(at, s.at(v))
			}
		} else if s := c.slots[a]; s != nil {
			for k := 0.0; k <= s.count; k++ {
				at = append(at, s.from+(s.to-s.from)*k/math.Max(s.count, 1))
			}
		}
		for _, v := range at {
			if c.lies(a) {
				c.p.straight(v, c.py0, v, c.py1, *a.grid)
			} else {
				c.p.straight(c.px0, v, c.px1, v, *a.grid)
			}
		}
	}
}

func (c *canvas) axisLines() {
	for _, a := range c.usedAxes() {
		if a.deleted {
			continue
		}
		at, _ := c.sideOf(a)
		lies := c.lies(a)
		if lies {
			c.p.straight(c.px0, at, c.px1, at, a.line)
		} else {
			c.p.straight(at, c.py0, at, c.py1, a.line)
		}
		if a.major1 == "none" {
			continue
		}
		var ticks []float64
		if s := c.scales[a]; s != nil {
			for _, v := range s.ticks {
				ticks = append(ticks, s.at(v))
			}
		} else if s := c.slots[a]; s != nil && s.count <= 200 {
			for k := 0.0; k <= s.count; k += float64(max(1, s.plan.every)) {
				ticks = append(ticks, s.from+(s.to-s.from)*k/math.Max(s.count, 1))
			}
		}
		in, out := 0.0, 4.0
		if a.major1 != "out" {
			in = 4
		}
		if a.major1 == "in" {
			out = 0
		}
		for _, v := range ticks {
			if lies {
				c.p.straight(v, at-in, v, at+out, a.line)
			} else {
				c.p.straight(at-out, v, at+in, v, a.line)
			}
		}
	}
}

func (c *canvas) axisWords() {
	for _, a := range c.usedAxes() {
		if a.deleted {
			continue
		}
		at, low := c.wordsAt(a)
		lies := c.lies(a)
		line := a.look.line()
		if a.place != "none" {
			if s := c.scales[a]; s != nil {
				for _, v := range s.ticks {
					text := c.tick(a, v)
					w := c.p.wide(text, a.look)
					switch {
					case lies && low:
						c.p.write(text, a.look, s.at(v)-w/2, at+gapUnder+line/2)
					case lies:
						c.p.write(text, a.look, s.at(v)-w/2, at-gapUnder-line/2)
					case low:
						c.p.write(text, a.look, at-gapBeside-w, s.at(v))
					default:
						c.p.write(text, a.look, at+gapBeside, s.at(v))
					}
				}
			} else if s := c.slots[a]; s != nil {
				c.categories(s, at, low)
			}
		}
		if a.title != nil {
			c.axisTitle(a, at, low, lies)
		}
	}
}

// How far an axis' words stand from it.
const (
	gapUnder  = 9
	gapBeside = 12
)

func (c *canvas) categories(s *slots, at float64, low bool) {
	look, line := s.look, s.look.line()
	off := c.under(s.axis)
	for i, t := range s.texts {
		if i >= len(s.plan.lines) || i%s.plan.every != 0 {
			continue
		}
		mid := s.center(t.at)
		ls := s.plan.lines[i]
		if s.horizontal {
			for k, l := range ls {
				y := mid + (float64(k)-float64(len(ls)-1)/2)*line
				if low {
					c.p.write(l, look, at-gapBeside-c.p.wide(l, look), y)
				} else {
					c.p.write(l, look, at+gapBeside, y)
				}
			}
			continue
		}
		if s.plan.turn != 0 {
			along := 1.0 // the end of the text under its bar
			if s.plan.turn > 0 {
				along = 0
			}
			y := at + off
			if !low {
				along, y = 1-along, at-off
			}
			text := ls[0]
			if cos := math.Cos(s.plan.turn * math.Pi / 180); cos > 0.1 { // not out of the chart
				room := mid - c.x
				if along == 0 {
					room = c.x + c.w - mid
				}
				text = c.p.short(text, look, (room-4)/cos)
			}
			c.p.writeTurned(text, look, mid, y, s.plan.turn, along)
			continue
		}
		for k, l := range ls {
			y := at + off + (float64(k)+0.5)*line
			if !low {
				y = at - off - (float64(len(ls)-k)-0.5)*line
			}
			c.p.write(l, look, mid-c.p.wide(l, look)/2, y)
		}
	}
}

// under is how far under its axis a category is written: four pixels more for
// each hundred of its offset.
func (c *canvas) under(a *plotAxis) float64 { return gapUnder + (a.offset-100)/100*4 }

func (c *canvas) axisTitle(a *plotAxis, at float64, low, lies bool) {
	t := a.title
	high := c.captionHigh(t)
	out := c.room(a) - high // the words between it and the axis
	if t.overlay {
		out = c.room(a) + 2
	}
	turn := -90.0
	if lies {
		turn = 0
	}
	if t.turned {
		turn = t.turn
	}
	for i, l := range t.lines {
		w, h := c.sizeOf(l)
		k := (float64(i) + 0.5) * h
		if lies {
			x, y := (c.px0+c.px1-w)/2, at+out+k+3
			if !low {
				y = at - out - high + k
			}
			if m := t.layout; m != nil && !math.IsNaN(m.x) && !math.IsNaN(m.y) {
				x, y = c.x+m.x*c.w+4, c.y+m.y*c.h+k
			}
			c.writeRuns(l, x, y)
			continue
		}
		x, y := at-out-high+k-3, (c.py0+c.py1)/2
		if !low {
			x = at + out + k
		}
		if m := t.layout; m != nil && !math.IsNaN(m.x) && !math.IsNaN(m.y) {
			x, y = c.x+m.x*c.w+k, c.y+m.y*c.h+w/2
		}
		text, look := "", a.look
		for _, r := range l {
			text += r.text
			look = r.look
		}
		if turn == 0 {
			c.p.write(text, look, math.Max(c.x+4, x-w/2), y)
		} else {
			c.p.writeTurned(text, look, x, y, turn, 0.5)
		}
	}
}
