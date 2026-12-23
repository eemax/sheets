package render

import (
	"image"
	"image/color"
	"math"

	"golang.org/x/image/font"
	"golang.org/x/image/font/sfnt"
	"golang.org/x/image/math/fixed"
	"golang.org/x/image/vector"
)

// Shapes, anti-aliased, in pixels at scale 1.

type point [2]float64

func (p *painter) device(q point) point {
	return point{(q[0] + float64(p.ox)) * p.scale, (q[1] + float64(p.oy)) * p.scale}
}

// path fills closed figures as one: where they lie on each other, the colour
// is put on once. Each has to turn the same way (see turned).
func (p *painter) path(figures [][]point, c color.NRGBA) {
	if c.A == 0 {
		return
	}
	x0, y0, x1, y1 := math.Inf(1), math.Inf(1), math.Inf(-1), math.Inf(-1)
	to := make([][]point, 0, len(figures))
	for _, f := range figures {
		if len(f) < 3 {
			continue
		}
		g := make([]point, len(f))
		for i, q := range f {
			if math.IsNaN(q[0]) || math.IsNaN(q[1]) {
				return
			}
			g[i] = p.device(q)
			g[i][0], g[i][1] = clampTo(g[i][0], -1e5, 1e5), clampTo(g[i][1], -1e5, 1e5)
			x0, y0, x1, y1 = math.Min(x0, g[i][0]), math.Min(y0, g[i][1]), math.Max(x1, g[i][0]), math.Max(y1, g[i][1])
		}
		to = append(to, g)
	}
	if len(to) == 0 {
		return
	}
	clip := p.img.Bounds()
	if !p.clip.Empty() {
		clip = clip.Intersect(p.clip)
	}
	box := image.Rect(int(math.Floor(x0)), int(math.Floor(y0)), int(math.Ceil(x1))+1, int(math.Ceil(y1))+1).Intersect(clip)
	if box.Empty() {
		return
	}
	z := vector.NewRasterizer(box.Dx(), box.Dy())
	ox, oy := float64(box.Min.X), float64(box.Min.Y)
	for _, g := range to {
		z.MoveTo(float32(g[0][0]-ox), float32(g[0][1]-oy))
		for _, q := range g[1:] {
			z.LineTo(float32(q[0]-ox), float32(q[1]-oy))
		}
		z.ClosePath()
	}
	z.Draw(p.img, box, image.NewUniform(c), image.Point{})
}

func clampTo(v, lo, hi float64) float64 { return math.Min(hi, math.Max(lo, v)) }

// turned gives a figure that runs clockwise.
func turned(f []point) []point {
	area := 0.0
	for i, a := range f {
		b := f[(i+1)%len(f)]
		area += a[0]*b[1] - b[0]*a[1]
	}
	if area >= 0 {
		return f
	}
	out := make([]point, len(f))
	for i, q := range f {
		out[len(f)-1-i] = q
	}
	return out
}

func (p *painter) polygon(f []point, c color.NRGBA) { p.path([][]point{f}, c) }

// box fills a rectangle whose sides stand on whole pixels.
func (p *painter) box(x0, y0, x1, y1 float64, c color.NRGBA) {
	on := func(v float64, off int) float64 { return math.Round((v+float64(off))*p.scale)/p.scale - float64(off) }
	a, b, d, e := on(math.Min(x0, x1), p.ox), on(math.Min(y0, y1), p.oy), on(math.Max(x0, x1), p.ox), on(math.Max(y0, y1), p.oy)
	p.polygon([]point{{a, b}, {d, b}, {d, e}, {a, e}}, c)
}

func disc(x, y, r float64) []point {
	f := make([]point, 24)
	for k := range f {
		a := 2 * math.Pi * float64(k) / 24
		f[k] = point{x + r*math.Cos(a), y + r*math.Sin(a)}
	}
	return f
}

// dashes are the lengths of a line's strokes and gaps, in widths of it.
var dashes = map[string][]float64{"sysDash": {3, 1}, "sysDot": {1, 1}, "dot": {1, 3}, "dash": {4, 3}, "lgDash": {8, 3},
	"dashDot": {4, 3, 1, 3}, "lgDashDot": {8, 3, 1, 3}, "lgDashDotDot": {8, 3, 1, 3, 1, 3}, "sysDashDot": {3, 1, 1, 1}, "sysDashDotDot": {3, 1, 1, 1, 1, 1}}

// stroke draws lines through points.
func (p *painter) stroke(lines [][]point, o outline) {
	if o.none || o.c.A == 0 {
		return
	}
	w := math.Max(o.w, 0.75)
	round := true
	if d := dashes[o.dash]; d != nil {
		round = false
		lines = dashed(lines, d, w, p.within(8*w+8))
	}
	var figures [][]point
	for _, pts := range lines {
		for i := 0; i+1 < len(pts); i++ {
			a, b := pts[i], pts[i+1]
			l := math.Hypot(b[0]-a[0], b[1]-a[1])
			if l == 0 {
				continue
			}
			nx, ny := -(b[1]-a[1])/l*w/2, (b[0]-a[0])/l*w/2
			figures = append(figures, turned([]point{{a[0] + nx, a[1] + ny}, {b[0] + nx, b[1] + ny}, {b[0] - nx, b[1] - ny}, {a[0] - nx, a[1] - ny}}))
		}
		if round && w > 1.2 {
			for _, q := range pts {
				figures = append(figures, disc(q[0], q[1], w/2))
			}
		}
	}
	p.path(figures, o.c)
}

// within is what is drawn on, and so much more, in points.
func (p *painter) within(more float64) [4]float64 {
	r := p.img.Bounds()
	if !p.clip.Empty() {
		r = r.Intersect(p.clip)
	}
	x, y := func(v int) float64 { return float64(v)/p.scale - float64(p.ox) }, func(v int) float64 { return float64(v)/p.scale - float64(p.oy) }
	return [4]float64{x(r.Min.X) - more, y(r.Min.Y) - more, x(r.Max.X) + more, y(r.Max.Y) + more}
}

// inside is the part of a line, from 0 to 1, that lies in a box.
func inside(a, b point, box [4]float64) (from, to float64, ok bool) {
	from, to = 0, 1
	for k := range 2 {
		d := b[k] - a[k]
		lo, hi := box[k]-a[k], box[k+2]-a[k]
		if d == 0 {
			if lo > 0 || hi < 0 {
				return 0, 0, false
			}
			continue
		}
		if lo, hi = lo/d, hi/d; lo > hi {
			lo, hi = hi, lo
		}
		from, to = math.Max(from, lo), math.Min(to, hi)
	}
	return from, to, from < to
}

// dashed cuts lines into strokes, those in a box: a line may run on for as long
// as a figure far off its axis has it.
func dashed(lines [][]point, pattern []float64, w float64, box [4]float64) (out [][]point) {
	whole := 0.0
	for _, v := range pattern {
		whole += v * w
	}
	for _, pts := range lines {
		k, left := 0, pattern[0]*w
		var run []point
		for i := 0; i+1 < len(pts); i++ {
			a, b := pts[i], pts[i+1]
			l := math.Hypot(b[0]-a[0], b[1]-a[1])
			at := 0.0
			on := func(d float64) point { return point{a[0] + (b[0]-a[0])*d/l, a[1] + (b[1]-a[1])*d/l} }
			if l == 0 || math.IsNaN(l) || math.IsInf(l, 0) {
				continue
			}
			from, to, seen := inside(a, b, box)
			skip := func(d float64) { // on along the pattern, drawing nothing
				if d <= 0 {
					return
				}
				if len(run) > 0 {
					out, run = append(out, run), nil
				}
				at += d
				for d = math.Mod(d, whole); d > 0; {
					step := math.Min(left, d)
					if d, left = d-step, left-step; left <= 1e-9 {
						k = (k + 1) % len(pattern)
						left = pattern[k] * w
					}
				}
			}
			if !seen {
				skip(l)
				continue
			}
			end := to * l
			skip(from * l)
			for at < end {
				step := math.Min(left, end-at)
				if k%2 == 0 {
					if len(run) == 0 {
						run = append(run, on(at))
					}
					run = append(run, on(at+step))
				}
				at += step
				if left -= step; left <= 1e-9 {
					if len(run) > 0 {
						out = append(out, run)
						run = nil
					}
					k = (k + 1) % len(pattern)
					left = pattern[k] * w
				}
			}
			skip(l - end)
		}
		if len(run) > 0 {
			out = append(out, run)
		}
	}
	return out
}

// straight draws a line along an axis, on whole pixels, so that it is sharp.
func (p *painter) straight(x0, y0, x1, y1 float64, o outline) {
	if o.none || o.c.A == 0 {
		return
	}
	if o.dash != "" && o.dash != "solid" {
		p.stroke([][]point{{{x0, y0}, {x1, y1}}}, o)
		return
	}
	// Its width in whole pixels, whatever it falls on.
	w := math.Max(1, math.Round(o.w*p.scale)) / p.scale
	first := func(v float64, off int) float64 {
		return math.Round((v+float64(off)-w/2)*p.scale)/p.scale - float64(off)
	}
	if x0 == x1 {
		x := first(x0, p.ox)
		p.box(x, y0, x+w, y1, o.c)
	} else {
		y := first(y0, p.oy)
		p.box(x0, y, x1, y+w, o.c)
	}
}

// wide is how wide a line of text is.
func (p *painter) wide(s string, w words) float64 {
	return float64(font.MeasureString(face(w.bold, w.italic, w.size, p.scale), s)) / 64 / p.scale
}

func (w words) line() float64 { return w.size * 96 / 72 * 1.22 }

// write puts a line of text with its middle height at y; x is its left end.
func (p *painter) write(s string, w words, x, y float64) {
	if s == "" || w.ink.A == 0 {
		return
	}
	if p.heard != nil {
		*p.heard = append(*p.heard, heard{s, x + p.wide(s, w)/2, y})
	}
	f := face(w.bold, w.italic, w.size, p.scale)
	d := &font.Drawer{Dst: p.img, Src: image.NewUniform(w.ink), Face: f}
	q := p.device(point{x, y + w.size*96/72*0.31*fontScale/0.88})
	drawString(d, s, q[0], q[1])
}

// writeTurned puts text at an angle, in degrees clockwise: the point (x, y) is
// the middle of its height, and along it lies at the part along of its length.
func (p *painter) writeTurned(s string, w words, x, y, angle, along float64) {
	if p.heard != nil {
		*p.heard = append(*p.heard, heard{s, x, y})
	}
	loadFonts()
	i := 0
	if w.bold {
		i |= 1
	}
	if w.italic {
		i |= 2
	}
	f := fonts[i]
	size := w.size * 96 / 72 * fontScale
	const em = 1000
	var buf sfnt.Buffer
	sin, cos := math.Sincos(angle * math.Pi / 180)
	at := -p.wide(s, w) * along
	drop := w.size * 96 / 72 * 0.31
	var figures [][]point
	for _, r := range s {
		g, err := f.GlyphIndex(&buf, r)
		if err != nil {
			continue
		}
		segs, err := f.LoadGlyph(&buf, g, fixed.I(em), nil)
		if err != nil {
			continue
		}
		to := func(q fixed.Point26_6) point {
			gx, gy := at+float64(q.X)/64/em*size, drop+float64(q.Y)/64/em*size
			return point{x + gx*cos - gy*sin, y + gx*sin + gy*cos}
		}
		var fig []point
		for _, sg := range segs {
			switch sg.Op {
			case sfnt.SegmentOpMoveTo:
				if len(fig) > 2 {
					figures = append(figures, fig)
				}
				fig = []point{to(sg.Args[0])}
			case sfnt.SegmentOpLineTo:
				fig = append(fig, to(sg.Args[0]))
			case sfnt.SegmentOpQuadTo:
				a, b, c := fig[len(fig)-1], to(sg.Args[0]), to(sg.Args[1])
				for k := 1; k <= 5; k++ {
					t := float64(k) / 5
					u := 1 - t
					fig = append(fig, point{u*u*a[0] + 2*u*t*b[0] + t*t*c[0], u*u*a[1] + 2*u*t*b[1] + t*t*c[1]})
				}
			case sfnt.SegmentOpCubeTo:
				a, b, c, d := fig[len(fig)-1], to(sg.Args[0]), to(sg.Args[1]), to(sg.Args[2])
				for k := 1; k <= 6; k++ {
					t := float64(k) / 6
					u := 1 - t
					fig = append(fig, point{u*u*u*a[0] + 3*u*u*t*b[0] + 3*u*t*t*c[0] + t*t*t*d[0], u*u*u*a[1] + 3*u*u*t*b[1] + 3*u*t*t*c[1] + t*t*t*d[1]})
				}
			}
		}
		if len(fig) > 2 {
			figures = append(figures, fig)
		}
		if adv, err := f.GlyphAdvance(&buf, g, fixed.I(em), font.HintingNone); err == nil {
			at += float64(adv) / 64 / em * size
		}
	}
	p.path(figures, w.ink)
}

// fold breaks text into lines no wider than width.
func (p *painter) fold(s string, w words, width float64) []string {
	var out []string
	for _, para := range splitLines(s) {
		line := ""
		for _, word := range splitWords(para) {
			if line != "" && p.wide(line+" "+word, w) > width {
				out, line = append(out, line), ""
			}
			if line != "" {
				line += " "
			}
			line += word
		}
		out = append(out, line)
	}
	return out
}

// short cuts text to a width, with an ellipsis.
func (p *painter) short(s string, w words, width float64) string {
	if p.wide(s, w) <= width {
		return s
	}
	r := []rune(s)
	for len(r) > 0 && p.wide(string(r)+"…", w) > width {
		r = r[:len(r)-1]
	}
	return string(r) + "…"
}
