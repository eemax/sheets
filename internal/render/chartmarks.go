package render

import (
	"image/color"
	"math"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/xlsx"
)

// The marks of a chart (bars, lines, slices, points) and the labels on them.

func (c *canvas) bars(g *plotGroup) {
	val, cat := c.scales[g.val], c.slots[g.cat]
	n := g.points()
	count := float64(len(g.series))
	if g.stacked {
		count = 1
	}
	if count == 0 {
		return
	}
	over := g.overlap / 100
	if g.stacked {
		over = 0
	}
	thick := cat.band() / (count - (count-1)*over + g.gap/100)
	all := thick * (count - (count-1)*over)
	way := 1.0 // along the axis
	if cat.to < cat.from {
		way = -1
	}
	pos, neg := make([]float64, n), make([]float64, n)
	for k, s := range g.series {
		vary := g.byPoint(c.d)
		for i := range s.vals {
			v := s.at(i)
			if math.IsNaN(v) || math.IsNaN(cat.place(i)) {
				continue
			}
			from, to := val.base(), v
			off := -all/2 + float64(k)*thick*(1-over)
			if g.stacked {
				off = -all / 2
				v = g.part(s, i)
				if v >= 0 {
					from, to = pos[i], pos[i]+v
					pos[i] = to
				} else {
					from, to = neg[i], neg[i]+v
					neg[i] = to
				}
			}
			mid := cat.center(cat.place(i))
			a, b := mid+way*off, mid+way*(off+thick)
			if a > b {
				a, b = b, a
			}
			p, q := val.at(clampTo(from, val.lo, val.hi)), val.at(clampTo(to, val.lo, val.hi))
			sh := s.pointShape(cat.index(i), vary, c.d.accents)
			if v < 0 && s.invert {
				if s.below.set {
					sh.fill = s.below
				} else if _, own := s.points[cat.index(i)]; !own { // Excel leaves it white
					sh.fill = paint{set: true, c: color.NRGBA{255, 255, 255, 255}}
					if sh.line.none {
						sh.line = outline{paint: paint{set: true, c: s.shape.fill.c}, w: 1}
					}
				}
			}
			x0, y0, x1, y1 := a, math.Min(p, q), b, math.Max(p, q)
			if g.horizontal {
				x0, y0, x1, y1 = math.Min(p, q), a, math.Max(p, q), b
			}
			if !sh.fill.none && math.Abs(p-q) > 0.05 {
				c.p.box(x0, y0, x1, y1, sh.fill.c)
				if !sh.line.none {
					c.p.stroke([][]point{{{x0, y0}, {x1, y0}, {x1, y1}, {x0, y1}, {x0, y0}}}, sh.line)
				}
			}
			c.barTag(g, s, i, v, p, q, (a+b)/2)
		}
	}
}

// barTag puts the label of a bar from p to q (along the values), at mid across.
func (c *canvas) barTag(g *plotGroup, s *plotSeries, i int, v, p, q, mid float64) {
	t := c.tagOf(g, s, i)
	if t == nil {
		return
	}
	pos := t.pos
	if pos == "" {
		pos = "outEnd"
		if g.stacked {
			pos = "ctr"
		}
	}
	way := 1.0 // the direction the bar grows
	if q < p || q == p && (v < 0) != !g.horizontal {
		way = -1
	}
	half, barGap := t.high/2, 3.0
	if g.horizontal {
		half, barGap = t.wide/2, 5.0
	}
	at := q + way*(half+barGap)
	switch pos {
	case "inEnd":
		at = q - way*(half+barGap)
	case "inBase":
		at = p + way*(half+barGap)
	case "ctr":
		at = (p + q) / 2
	}
	if g.horizontal {
		c.put(t, at, mid)
	} else {
		c.put(t, mid, at)
	}
}

func (c *canvas) areas(g *plotGroup) {
	val, cat := c.scales[g.val], c.slots[g.cat]
	n := g.points()
	below := make([]float64, n)
	for _, s := range g.series {
		var top, bottom []point
		for _, i := range c.inOrder(cat, len(s.vals)) {
			v := s.at(i)
			if math.IsNaN(cat.place(i)) {
				continue
			}
			if g.stacked {
				v = g.part(s, i)
			} else if math.IsNaN(v) {
				v = 0
			}
			from := val.base()
			to := v
			if g.stacked {
				from, to = below[i], below[i]+v
				below[i] = to
			}
			x := cat.center(cat.place(i))
			p, q := val.at(clampTo(from, val.lo, val.hi)), val.at(clampTo(to, val.lo, val.hi))
			if g.horizontal {
				continue
			}
			top, bottom = append(top, point{x, q}), append([]point{{x, p}}, bottom...)
			if t := c.tagOf(g, s, i); t != nil {
				c.put(t, x, (p+q)/2)
			}
		}
		f := append(top, bottom...)
		if len(top) < 2 {
			continue
		}
		if !s.shape.fill.none {
			c.p.polygon(f, s.shape.fill.c)
		}
		if !s.shape.line.none {
			c.p.stroke([][]point{append(f, f[0])}, s.shape.line)
		}
	}
}

func (c *canvas) lines(g *plotGroup) {
	val, cat := c.scales[g.val], c.slots[g.cat]
	sum := make([]float64, g.points())
	for _, s := range g.series {
		var runs [][]point
		var on []point
		type spot struct {
			i    int
			x, y float64
		}
		var spots []spot
		for _, i := range c.inOrder(cat, len(s.vals)) {
			v := s.at(i)
			if math.IsNaN(cat.place(i)) {
				continue
			}
			if math.IsNaN(v) && !g.stacked {
				switch {
				case i < len(s.vals) && s.vals[i].lost || c.d.blanks == "span":
					continue
				case c.d.blanks == "zero":
					v = 0
				default:
					if len(on) > 0 {
						runs, on = append(runs, on), nil
					}
					continue
				}
			}
			if g.stacked {
				sum[i] += g.part(s, i)
				v = sum[i]
			}
			q := point{cat.center(cat.place(i)), val.at(v)}
			on = append(on, q)
			spots = append(spots, spot{i, q[0], q[1]})
		}
		if len(on) > 0 {
			runs = append(runs, on)
		}
		// A point between two gaps has a marker, and no line.
		c.line(slices.DeleteFunc(runs, func(r []point) bool { return len(r) < 2 }), s, g)
		for _, q := range spots {
			m := s.marker
			if own, ok := s.points[cat.index(q.i)]; ok && own.fill.set {
				m.shape.fill = own.fill
			}
			c.mark(m, q.x, q.y)
			c.pointTag(g, s, q.i, q.x, q.y)
		}
	}
}

// line draws a series' line, each stretch in its point's colour where one is
// set.
func (c *canvas) line(runs [][]point, s *plotSeries, g *plotGroup) {
	if s.smooth {
		for i := range runs {
			runs[i] = rounded(runs[i])
		}
	}
	c.p.stroke(runs, s.shape.line)
}

// rounded is a smooth line through points.
func rounded(pts []point) []point {
	if len(pts) < 3 {
		return pts
	}
	at := func(i int) point { return pts[clampInt(i, 0, len(pts)-1)] }
	out := []point{pts[0]}
	for i := 0; i+1 < len(pts); i++ {
		a, b, d, e := at(i-1), at(i), at(i+1), at(i+2)
		for k := 1; k <= 12; k++ {
			t := float64(k) / 12
			var q point
			for j := range q {
				q[j] = 0.5 * (2*b[j] + (d[j]-a[j])*t + (2*a[j]-5*b[j]+4*d[j]-e[j])*t*t + (3*b[j]-a[j]-3*d[j]+e[j])*t*t*t)
			}
			out = append(out, q)
		}
	}
	return out
}

// inOrder is the points of a series as they come along the axis.
func (c *canvas) inOrder(s *slots, n int) []int {
	out := make([]int, n)
	for i := range out {
		out[i] = i
	}
	for i := 1; i < n && s.places != nil; i++ {
		for k := i; k > 0 && s.index(out[k]) < s.index(out[k-1]); k-- {
			out[k], out[k-1] = out[k-1], out[k]
		}
	}
	return out
}

func (c *canvas) pointTag(g *plotGroup, s *plotSeries, i int, x, y float64) {
	t := c.tagOf(g, s, i)
	if t == nil {
		return
	}
	reach := 0.0
	if s.marker.symbol != "none" {
		reach = s.marker.size * 96 / 72 / 2
	}
	gap := pointGap + reach
	switch t.pos {
	case "l":
		x -= t.wide/2 + gap
	case "t":
		y -= t.high/2 + gap
	case "b":
		y += t.high/2 + gap
	case "ctr":
	default:
		x += t.wide/2 + gap
	}
	c.put(t, x, y)
}

func (c *canvas) mark(m marker, x, y float64) {
	r := m.size * 96 / 72 / 2
	fill := func(f []point) {
		if !m.shape.fill.none {
			c.p.polygon(f, m.shape.fill.c)
		}
		if !m.shape.line.none {
			c.p.stroke([][]point{append(f, f[0])}, m.shape.line)
		}
	}
	line := m.shape.line
	if line.none {
		line = outline{paint: m.shape.fill, w: 1}
	}
	switch m.symbol {
	case "none", "":
	case "circle":
		fill(disc(x, y, r))
	case "dot":
		fill([]point{{x, y - 1}, {x + r, y - 1}, {x + r, y + 1}, {x, y + 1}})
	case "dash":
		fill([]point{{x - r, y - r/5}, {x + r, y - r/5}, {x + r, y + r/5}, {x - r, y + r/5}})
	case "diamond":
		fill([]point{{x, y - r}, {x + r, y}, {x, y + r}, {x - r, y}})
	case "triangle":
		fill([]point{{x, y - r}, {x + r, y + r}, {x - r, y + r}})
	case "x":
		c.p.stroke([][]point{{{x - r, y - r}, {x + r, y + r}}, {{x - r, y + r}, {x + r, y - r}}}, line)
	case "plus":
		c.p.stroke([][]point{{{x - r, y}, {x + r, y}}, {{x, y - r}, {x, y + r}}}, line)
	case "star":
		c.p.stroke([][]point{{{x - r, y - r}, {x + r, y + r}}, {{x - r, y + r}, {x + r, y - r}}, {{x, y - r}, {x, y + r}}}, line)
	default:
		fill([]point{{x - r, y - r}, {x + r, y - r}, {x + r, y + r}, {x - r, y + r}})
	}
}

func (c *canvas) scatter(g *plotGroup) {
	val, cat := c.scales[g.val], c.scales[g.cat]
	most := 0.0
	for _, s := range g.series {
		for _, v := range s.sizes {
			if !math.IsNaN(v.num) {
				most = math.Max(most, math.Abs(v.num))
			}
		}
	}
	for _, s := range g.series {
		var runs [][]point
		var on []point
		for i := range s.vals {
			x, y := s.x(i), s.at(i)
			if math.IsNaN(x) || math.IsNaN(y) {
				if len(on) > 0 {
					runs, on = append(runs, on), nil
				}
				continue
			}
			on = append(on, point{cat.at(x), val.at(y)})
		}
		runs = append(runs, on)
		if g.kind == "scatter" {
			c.line(runs, s, g)
		}
		for i := range s.vals {
			x, y := s.x(i), s.at(i)
			if math.IsNaN(x) || math.IsNaN(y) {
				continue
			}
			px, py := cat.at(x), val.at(y)
			if g.kind == "bubble" {
				size := 1.0
				if i < len(s.sizes) && most > 0 {
					size = math.Sqrt(math.Max(s.sizes[i].num, 0) / most)
				}
				if size > 0 { // the largest is a quarter of the plot
					sh := s.pointShape(i, false, c.d.accents)
					r := size * math.Min(c.px1-c.px0, c.py1-c.py0) / 8
					if !sh.fill.none {
						c.p.polygon(disc(px, py, r), sh.fill.c)
					}
					f := disc(px, py, r)
					c.p.stroke([][]point{append(f, f[0])}, sh.line)
				}
			} else {
				m := s.marker
				if own, ok := s.points[i]; ok && own.fill.set {
					m.shape.fill = own.fill
				}
				c.mark(m, px, py)
			}
			c.pointTag(g, s, i, px, py)
		}
	}
}

func (c *canvas) pies(x0, y0, x1, y1 float64) {
	g := c.d.groups[0]
	if len(g.series) == 0 {
		return
	}
	outside := 0.0 // the room labels take around it
	for _, s := range g.series {
		total := 0.0
		for i := range s.vals {
			if v := s.at(i); !math.IsNaN(v) {
				total += math.Abs(v)
			}
		}
		for i := range s.vals {
			t := c.tagOf(g, s, i)
			if t == nil || g.hole > 0 {
				continue
			}
			if t.pos == "outEnd" || (t.pos == "" || t.pos == "bestFit") && math.Abs(s.at(i)) < total/10 {
				outside = math.Max(outside, t.high+4)
			}
		}
	}
	own := false
	if m := c.d.inner; m != nil && m.hasSize {
		x0, y0 = c.x+m.x*c.w, c.y+m.y*c.h
		x1, y1 = x0+m.w*c.w, y0+m.h*c.h
		own = true
	}
	cx, cy := (x0+x1)/2, (y0+y1)/2
	r := math.Min(x1-x0, y1-y0) / 2
	if !own {
		r = r*0.94 - outside
	}
	burst := 0.0
	for _, s := range g.series[:min(1, len(g.series))] {
		for _, v := range s.burst {
			burst = math.Max(burst, v)
		}
	}
	r /= 1 + burst
	if r < 4 {
		c.d.left = append(c.d.left, "its plot, which has no room")
		return
	}
	for _, g := range c.d.groups {
		if g.kind == "pie" && len(g.series) > 0 {
			c.pie(g, cx, cy, r)
		}
	}
}

// pie draws one pie; sheets lays the slice that stands out over another.
func (c *canvas) pie(g *plotGroup, cx, cy, r float64) {
	hole := r * g.hole
	ring := (r - hole) / float64(len(g.series))
	if g.hole == 0 { // a pie shows its first series
		g.series, ring = g.series[:1], r
	}
	for k, s := range g.series {
		total := 0.0
		for i := range s.vals {
			if v := s.at(i); !math.IsNaN(v) {
				total += math.Abs(v)
			}
		}
		if total == 0 {
			continue
		}
		in, out := hole+float64(k)*ring, hole+float64(k+1)*ring
		angle := (g.start - 90) * math.Pi / 180
		for i := range s.vals {
			v := math.Abs(s.at(i))
			if math.IsNaN(v) || v == 0 {
				continue
			}
			sweep := 2 * math.Pi * v / total
			mid := angle + sweep/2
			push, ok := s.burst[i]
			if !ok {
				push = s.burst[-1]
			}
			ox, oy := cx+push*r*math.Cos(mid), cy+push*r*math.Sin(mid)
			steps := max(2, int(sweep*r/2))
			var f, back []point
			for j := 0; j <= steps; j++ {
				a := angle + sweep*float64(j)/float64(steps)
				f = append(f, point{ox + out*math.Cos(a), oy + out*math.Sin(a)})
				if in > 0 {
					back = append([]point{{ox + in*math.Cos(a), oy + in*math.Sin(a)}}, back...)
				}
			}
			if in == 0 && sweep < 2*math.Pi-1e-6 {
				back = []point{{ox, oy}}
			}
			f = append(f, back...)
			sh := s.pointShape(i, g.vary, c.d.accents)
			if !sh.fill.none {
				c.p.polygon(f, sh.fill.c)
			}
			if !sh.line.none {
				c.p.stroke([][]point{append(f, f[0])}, sh.line)
			}
			if t := c.tagOf(g, s, i); t != nil {
				t.share(v / total)
				c.size(t)
				cos, sin := math.Cos(mid), math.Sin(mid)
				at := (in + out) / 2
				pos := t.pos
				if pos == "" || pos == "bestFit" {
					pos = "inEnd"
					if g.hole > 0 {
						pos = "ctr"
					} else if out*1.6*math.Sin(math.Min(sweep, math.Pi)/2) < t.wide*math.Abs(sin)*0.8+t.high*math.Abs(cos)*0.8 { // wider than its slice
						pos = "outEnd"
					}
				}
				dx, dy := 0.0, 0.0
				switch pos {
				case "outEnd":
					at = out
					dx, dy = xlsx.BesideSlice(t.wide, t.high, mid)
				case "inEnd": // the label's box reaches so far towards the middle
					at = out - t.wide/2*math.Abs(cos) - t.high/2*math.Abs(sin) - 3
				}
				c.put(t, ox+at*cos+dx, oy+at*sin+dy)
			}
			angle += sweep
		}
	}
}

// --- labels

// pointGap is how far a label stands from its point.
const pointGap = 7.5

// placedTag is a label with its text, ready to be written.
type placedTag struct {
	*tag
	lines      []string
	parts      []string // what it says, its share left open as ""
	wide, high float64
	x, y       float64 // its middle
	open       int     // the place of the share in parts, -1 for none
}

// tagOf is the label of a point, nil without one.
func (c *canvas) tagOf(g *plotGroup, s *plotSeries, i int) *placedTag {
	t := s.label
	if own, ok := s.labels[c.slots[g.cat].index(i)]; ok {
		t = own
	}
	if t == nil || t.gone || i >= len(s.vals) {
		return nil
	}
	v := s.vals[i]
	if math.IsNaN(v.num) {
		return nil
	}
	p := &placedTag{tag: t, open: -1}
	if len(t.text) > 0 {
		p.lines = t.text
		c.size(p)
		return p
	}
	if t.series {
		p.parts = append(p.parts, s.name)
	}
	if t.category {
		name := itoa(i + 1)
		if g.cat != nil && c.slots[g.cat] != nil && c.slots[g.cat].places == nil && i < len(c.slots[g.cat].texts) {
			name = c.slots[g.cat].texts[i].text
		} else if s.xs != nil && i < len(s.xs) {
			name = s.xs[i].text
		} else if i < len(s.cats) {
			name = s.cats[i].text
		}
		p.parts = append(p.parts, name)
	}
	if t.value {
		code := t.code
		if t.linked || code == "" {
			code = v.code
		}
		if text := engine.FormatNumber(v.num, code, c.d.d1904); text != "" {
			p.parts = append(p.parts, text)
		}
	}
	if t.part && g.kind == "pie" {
		p.open = len(p.parts)
		p.parts = append(p.parts, "")
	}
	if len(p.parts) == 0 {
		return nil
	}
	c.size(p)
	return p
}

// share fills in what part of the whole a slice is.
func (t *placedTag) share(part float64) {
	if t.open < 0 {
		return
	}
	code := t.code
	if t.linked || code == "" || t.value || code == "General" {
		code = "0%"
	}
	t.parts[t.open] = engine.FormatNumber(part, code, false)
}

func (c *canvas) size(t *placedTag) {
	if len(t.text) == 0 {
		t.lines = strings.Split(strings.ReplaceAll(strings.Join(t.parts, t.sep), "\r", ""), "\n")
	}
	t.wide = 0
	for _, l := range t.lines {
		t.wide = math.Max(t.wide, c.p.wide(l, t.look))
	}
	t.wide += t.inset[0] + t.inset[2]
	t.high = t.look.line()*float64(len(t.lines)) + t.inset[1] + t.inset[3]
}

// put places a label with its middle at (x, y), moved as the file says.
func (c *canvas) put(t *placedTag, x, y float64) {
	t.x, t.y = x+t.dx*c.w, y+t.dy*c.h
	// Excel keeps labels on the chart.
	t.x = clampTo(t.x, c.x+t.wide/2, math.Max(c.x+c.w-t.wide/2, c.x+t.wide/2))
	t.y = clampTo(t.y, c.y+t.high/2, math.Max(c.y+c.h-t.high/2, c.y+t.high/2))
	c.tags = append(c.tags, *t)
}

func (c *canvas) writeTags() {
	for _, t := range c.tags {
		if !t.fill.none {
			c.p.box(t.x-t.wide/2, t.y-t.high/2, t.x+t.wide/2, t.y+t.high/2, t.fill.c)
		}
		left := t.x - t.wide/2 + t.inset[0]
		in := t.wide - t.inset[0] - t.inset[2]
		top := t.y - t.high/2 + t.inset[1]
		if t.look.turned && t.look.turn != 0 {
			c.p.writeTurned(strings.Join(t.lines, " "), t.look, t.x, t.y, t.look.turn, 0.5)
			continue
		}
		for i, l := range t.lines {
			c.p.write(l, t.look, left+(in-c.p.wide(l, t.look))/2, top+(float64(i)+0.5)*t.look.line())
		}
	}
}
