package xlsx

import (
	"bytes"
	"fmt"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Charts, pictures and shapes of a sheet brought from another workbook.

// drawingHere is a drawing: its shapes show the copy's cells, and what is not
// brought (slicers) is off it.
func (b *bringing) drawingHere(data []byte, gone map[string]bool) ([]byte, error) {
	n, err := readNode(data)
	if err != nil {
		return nil, fmt.Errorf("its drawing cannot be read: %w", err)
	}
	n.keep(func(a *node) bool {
		off := false
		a.each(func(k *node) {
			off = off || k.is("graphicData") && (strings.HasSuffix(k.get("uri"), "/slicer") || strings.HasSuffix(k.get("uri"), "/timeslicer")) ||
				(k.is("chart") || k.is("blip")) && (gone[k.get("r:id")] && k.get("r:id") != "" || gone[k.get("r:embed")] && k.get("r:embed") != "")
		})
		return !off
	})
	n.each(func(k *node) {
		if f := k.get("textlink"); f != "" {
			if what, ok := b.comes(f); !ok {
				b.lose(lostShape, what, shapeName(k))
				k.set("textlink", "")
			} else {
				k.set("textlink", b.renamed(f))
			}
		}
		if m := k.get("macro"); m != "" {
			b.macros = true
			k.set("macro", "")
		}
		k.keep(func(c *node) bool {
			if (c.is("hlinkClick") || c.is("hlinkHover")) && gone[c.get("r:id")] {
				return false
			}
			if c.is("cameraTool") {
				f := c.get("cellRange")
				if what, ok := b.comes(f); !ok {
					b.lose(lostShape, what, "a picture of cells")
					return false
				}
				c.set("cellRange", b.renamed(f))
			}
			return true
		})
		k.keep(func(c *node) bool { return !c.is("ext") || len(c.kids) > 0 || c.has("cx") })
	})
	b.themed(n)
	return n.part(), nil
}

func shapeName(n *node) string {
	name := ""
	n.each(func(k *node) {
		if k.is("cNvPr") && name == "" {
			name = k.get("name")
		}
	})
	return name
}

var schemeNames = []string{"lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"}

// themed writes out the colours and fonts a drawing takes from the theme, where
// this workbook's has others.
func (b *bringing) themed(n *node) {
	src, dst := b.styles.src.sight.palette, b.styles.dst.sight.palette
	n.each(func(k *node) {
		if k.is("latin") {
			for mark, faces := range map[string][2]sightFace{"+mn-lt": {src.minor, dst.minor}, "+mj-lt": {src.major, dst.major}} {
				if k.get("typeface") == mark && faces[0].name("") != faces[1].name("") && faces[0].name("") != "" {
					k.set("typeface", faces[0].name(""))
				}
			}
		}
		if !k.is("schemeClr") {
			return
		}
		name := k.get("val")
		if as := map[string]string{"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}[name]; as != "" {
			name = as
		}
		i := slices.Index(schemeNames, name)
		if i < 0 || src.scheme[i] == "" || src.scheme[i] == dst.scheme[i] {
			return
		}
		hex, times, plus := src.scheme[i], 1.0, 0.0
		plain := !slices.ContainsFunc(k.kids, func(c *node) bool { return !c.is("lumMod") && !c.is("lumOff") && !c.is("alpha") })
		if plain { // as they are read here and in LibreOffice too
			for _, c := range k.kids {
				v, _ := strconv.ParseFloat(c.get("val"), 64)
				switch {
				case c.is("lumMod"):
					times *= v / 100000
				case c.is("lumOff"):
					plus += v / 100000
				}
			}
			k.keep(func(c *node) bool { return c.is("alpha") })
			hex = lighter(hex, times, plus)
		}
		k.name = strings.TrimSuffix(k.name, "schemeClr") + "srgbClr"
		k.attrs = []nodeAttr{{"val", hex}}
	})
}

// lighter is a colour with its lightness taken times, and more added.
func lighter(hex string, times, plus float64) string {
	if times == 1 && plus == 0 {
		return hex
	}
	v, _ := strconv.ParseUint(hex, 16, 32)
	h, s, l := excelize.RGBToHSL(uint8(v>>16), uint8(v>>8), uint8(v))
	r, g, x := excelize.HSLToRGB(h, s, max(0, min(1, l*times+plus)))
	return fmt.Sprintf("%02X%02X%02X", r, g, x)
}

// chartHere is a chart. What it draws from places that do not come, it draws
// from values of its own.
func (b *bringing) chartHere(data []byte, part string, rels *[]*node) ([]byte, error) {
	n, err := readNode(data)
	if err != nil {
		return nil, fmt.Errorf("a chart of it cannot be read: %w", err)
	}
	pfx := strings.TrimSuffix(n.name, local(n.name))
	name := chartName(n)
	newer := !strings.Contains(n.get("xmlns"+strings.TrimSuffix(":"+strings.TrimSuffix(pfx, ":"), ":")), "drawingml/2006/chart")
	if newer { // of a kind Excel 2016 brought (cx:): it has no way to hold values without their cells
		n.each(func(k *node) {
			if k.is("f") && len(k.kids) == 0 {
				k.text = b.renamed(k.text)
			}
		})
		b.themed(n)
		return n.part(), nil
	}
	b.titles = map[*node]bool{} // their texts are in runs, a series' name is not
	n.each(func(k *node) {
		if t := k.kid("tx"); k.is("title") && t != nil {
			b.titles[t] = true
		}
	})
	n.each(func(k *node) {
		k.keep(func(c *node) bool {
			if c.is("pivotSource") || c.is("pivotFmts") {
				return false
			}
			if !c.is("ext") {
				return true
			}
			// Newer Excel's additions: of series filtered out, or labels from cells.
			ok, lacks := true, ""
			c.each(func(f *node) {
				if len(f.kids) == 0 && (f.is("f") || f.is("sqref")) {
					if what, comes := b.comes(f.text); !comes {
						ok, lacks = false, what
					}
				}
			})
			if lacks != "" {
				b.said = append(b.said, fmt.Sprintf("a chart (%s) has labels or a series put aside that read %s, which did not come: they are left out", name, lacks))
			}
			return ok && !c.hasIn("pivotOptions")
		})
		for i, c := range k.kids {
			switch local(c.name) {
			case "numRef", "strRef", "multiLvlStrRef":
				f := c.kid("f")
				if f == nil {
					continue
				}
				if g := coverName.FindStringSubmatch(f.text); g != nil {
					// Of a sheet copied there by hand it is the original's: here its
					// own, which it is given as the chart settles (settleCharts).
					f.text = grid.QuoteSheet(b.to) + "!" + g[1]
					continue
				}
				own := strings.TrimPrefix(strings.TrimSpace(f.text), "[0]!") // this workbook's, before a name
				if what, ok := b.comes(own); !ok {
					k.kids[i] = b.drawnValues(k, c, b.unnamed(own), pfx)
					if k.kids[i] == nil {
						b.lose(lostChartData, what, name)
						k.kids[i] = b.noValues(k, pfx)
					} else {
						b.lose(lostChart, what, name)
					}
				} else if b.name(own) != nil {
					f.text = grid.QuoteSheet(b.to) + "!" + own // a name is the copy's now
				}
			case "f", "sqref":
				if len(c.kids) == 0 {
					c.text = b.renamed(c.text)
				}
			}
		}
	})
	b.chartDates(n, pfx)
	if !b.styles.sameTheme() {
		b.themed(n)
		b.seriesColors(n, pfx)
		b.overrideTheme(n, part, pfx, rels)
	}
	return n.part(), nil
}

// newChartReads is what a chart of a newer kind (a waterfall, a treemap) reads
// that does not come: such a chart cannot hold values without their cells.
func (b *bringing) newChartReads(data []byte) (what string) {
	n, err := readNode(data)
	if err != nil {
		return ""
	}
	n.each(func(k *node) {
		if k.is("f") && len(k.kids) == 0 {
			if lacks, ok := b.comes(k.text); !ok {
				what = lacks
			}
		}
	})
	return what
}

func (n *node) hasIn(name string) bool {
	found := false
	n.each(func(k *node) { found = found || k.is(name) })
	return found
}

// chartName is what a chart is called for what is said of it: its title.
func chartName(n *node) string {
	text := ""
	n.each(func(k *node) {
		if k.is("title") && text == "" {
			k.each(func(t *node) {
				if t.is("t") || t.is("v") {
					text += t.text
				}
			})
		}
	})
	if text == "" {
		return "without a title"
	}
	return text
}

// drawnValues gives what a chart reads (ref, in up) as values of its own; nil
// where they are not known.
func (b *bringing) drawnValues(up, ref *node, f, pfx string) *node {
	var pts []*node
	code, texts := "", false
	d := formula.DepsOf(f)
	if s := (*grid.Sheet)(nil); len(d.Refs) == 1 && plainRange.MatchString(f) {
		if s = b.from.Sheet(d.Refs[0].Sheet); s == nil {
			return nil
		}
		i := 0
		r := d.Refs[0].Range
		for row := r.R1; row <= r.R2; row++ {
			for col := r.C1; col <= r.C2; col++ {
				i++
				c := b.from.Value(s, row, col)
				texts = texts || c != nil && c.Kind == grid.Text
				if c == nil || c.Kind == grid.Empty && !c.Pending {
					continue
				}
				if c.Pending {
					return nil
				}
				text := c.Text
				switch c.Kind {
				case grid.Number:
					v := c.Num
					if b.dated(c) {
						v += b.days
					}
					text = strconv.FormatFloat(v, 'g', -1, 64)
				case grid.Bool:
					text = map[bool]string{true: "1", false: "0"}[c.Bool]
				}
				if ref.is("numRef") && !up.is("cat") && c.Kind != grid.Number && c.Kind != grid.Bool {
					text = "0" // as Excel draws a text
				}
				pts = append(pts, el(pfx+"pt", "idx", strconv.Itoa(i-1)).with(textNode(pfx+"v", text)))
			}
		}
		pts = append([]*node{el(pfx+"ptCount", "val", strconv.Itoa(i))}, pts...)
		if c := ref.kid("numCache"); c != nil && c.kid("formatCode") != nil {
			code = c.kid("formatCode").text
		}
	} else {
		cache := ref.kid("numCache")
		if cache == nil {
			cache = ref.kid("strCache")
		}
		if m := ref.kid("multiLvlStrCache"); m != nil && m.kid("lvl") != nil {
			cache = m.kid("lvl")
			if pc := m.kid("ptCount"); pc != nil {
				pts = append(pts, pc)
			}
		}
		if cache == nil {
			return nil
		}
		for _, k := range cache.kids {
			if k.is("pt") || k.is("ptCount") {
				pts = append(pts, k)
			} else if k.is("formatCode") {
				code = k.text
			}
		}
	}
	if up.is("tx") {
		text := ""
		for _, p := range pts {
			if v := p.kid("v"); v != nil {
				text = strings.TrimSpace(text + " " + v.text)
			}
		}
		if b.titles[up] {
			return el(pfx+"rich").with(el("a:bodyPr", "xmlns:a", drawingNS), el("a:p", "xmlns:a", drawingNS).with(el("a:r").with(textNode("a:t", text))))
		}
		return textNode(pfx+"v", text)
	}
	if ref.is("numRef") && !(texts && up.is("cat")) {
		lit := el(pfx + "numLit")
		if code != "" {
			lit.with(textNode(pfx+"formatCode", code))
		}
		return lit.with(pts...)
	}
	return el(pfx + "strLit").with(pts...)
}

const drawingNS = "http://schemas.openxmlformats.org/drawingml/2006/main"

func textNode(name, text string) *node { return &node{name: name, text: text} }

// noValues stands where a chart draws from values nobody knows.
func (b *bringing) noValues(up *node, pfx string) *node {
	if up.is("tx") {
		if b.titles[up] {
			return el(pfx+"rich").with(el("a:bodyPr", "xmlns:a", drawingNS), el("a:p", "xmlns:a", drawingNS))
		}
		return textNode(pfx+"v", "?")
	}
	return el(pfx + "numLit").with(el(pfx+"ptCount", "val", "0"))
}

// chartDates moves a chart's days where the workbooks count from different
// years: what it keeps of its cells goes, for Excel to read again.
func (b *bringing) chartDates(n *node, pfx string) {
	if b.days == 0 {
		return
	}
	set := false
	n.each(func(k *node) {
		if k.is("date1904") {
			k.set("val", map[bool]string{true: "1", false: "0"}[b.days < 0])
			set = true
		}
		k.keep(func(c *node) bool { return !c.is("numCache") })
		date := k.is("dateAx")
		if f := k.kid("numFmt"); k.is("valAx") && f != nil {
			kind := grid.ClassifyFormat(f.get("formatCode")).Kind
			date = kind == grid.Date || kind == grid.DateTime
		}
		if s := k.kid("scaling"); date && s != nil {
			for _, e := range s.kids {
				if v, err := strconv.ParseFloat(e.get("val"), 64); err == nil && (e.is("min") || e.is("max")) {
					e.set("val", strconv.FormatFloat(v+b.days, 'f', -1, 64))
				}
			}
		}
	})
	if !set {
		n.kids = slices.Insert(n.kids, 0, el(pfx+"date1904", "val", map[bool]string{true: "1", false: "0"}[b.days < 0]))
	}
}

// seriesColors writes out the colours series take from the theme in turn.
func (b *bringing) seriesColors(n *node, pfx string) {
	src := b.styles.src.sight.palette
	paint := func(i int) *node {
		hex := src.scheme[4+i%6]
		if hex == "" {
			return nil
		}
		switch i / 6 % 3 { // the next six are darker, those after lighter
		case 1:
			hex = lighter(hex, .6, 0)
		case 2:
			hex = lighter(hex, .8, .2)
		}
		return el("a:solidFill", "xmlns:a", drawingNS).with(el("a:srgbClr", "val", hex))
	}
	after := func(s *node, names ...string) int {
		at := 0
		for i, k := range s.kids {
			if slices.Contains(names, local(k.name)) {
				at = i + 1
			}
		}
		return at
	}
	n.each(func(c *node) {
		if !strings.HasSuffix(c.name, "Chart") {
			return
		}
		kind := local(c.name)
		vary := c.kid("varyColors")
		all := 0
		for _, s := range c.kids {
			if s.is("ser") {
				all++
			}
		}
		varies := all == 1 && vary != nil && (!vary.has("val") || truthy(vary.get("val"))) // a colour for each point
		pie := slices.Contains([]string{"pieChart", "pie3DChart", "doughnutChart", "ofPieChart"}, kind)
		for _, s := range c.kids {
			if !s.is("ser") {
				continue
			}
			idx := 0
			if k := s.kid("idx"); k != nil {
				idx, _ = strconv.Atoi(k.get("val"))
			}
			lines := slices.Contains([]string{"lineChart", "line3DChart", "scatterChart", "radarChart"}, kind) && !(kind == "radarChart" && c.kid("radarStyle").get("val") == "filled")
			own := s.kid("spPr")
			filled := func(n *node) bool {
				return n != nil && slices.ContainsFunc(n.kids, func(k *node) bool { return strings.HasSuffix(k.name, "Fill") })
			}
			colored := filled(own) || lines && filled(own.kid("ln"))
			if pie || varies && (strings.HasPrefix(kind, "bar") || kind == "bubbleChart") {
				b.sliceColors(s, pfx, colored, paint, after)
				continue
			}
			if colored || varies || kind == "stockChart" || kind == "surfaceChart" || kind == "surface3DChart" || paint(idx) == nil {
				continue
			}
			fill := paint(idx)
			if lines {
				ln := el("a:ln", "xmlns:a", drawingNS).with(fill)
				if own != nil && own.kid("ln") != nil {
					own.kid("ln").kids = append([]*node{fill}, own.kid("ln").kids...)
					continue
				}
				fill = ln
			}
			if own == nil {
				own = el(pfx + "spPr")
				s.kids = slices.Insert(s.kids, after(s, "idx", "order", "tx"), own)
			}
			if fill.is("solidFill") {
				own.kids = slices.Insert(own.kids, after(own, "xfrm", "custGeom", "prstGeom"), fill)
			} else {
				own.kids = slices.Insert(own.kids, after(own, "xfrm", "custGeom", "prstGeom", "noFill", "solidFill"), fill)
			}
		}
	})
}

// sliceColors does so for the slices of a pie, or the bars of a series in many
// colours.
func (b *bringing) sliceColors(s *node, pfx string, colored bool, paint func(int) *node, after func(*node, ...string) int) {
	if colored {
		return
	}
	n := 0
	if v := s.kid("val"); v != nil {
		v.each(func(k *node) {
			if k.is("ptCount") {
				n, _ = strconv.Atoi(k.get("val"))
			}
			if k.is("f") && n == 0 {
				for _, r := range formula.Refs(k.text) {
					n = r.Range.Rows() * r.Range.Cols()
				}
			}
		})
	}
	var made []*node
	for i := range min(n, 60) {
		has := slices.ContainsFunc(s.kids, func(k *node) bool {
			return k.is("dPt") && k.kid("idx") != nil && k.kid("idx").get("val") == strconv.Itoa(i)
		})
		if has || paint(i) == nil {
			continue
		}
		made = append(made, el(pfx+"dPt").with(el(pfx+"idx", "val", strconv.Itoa(i)), el(pfx+"bubble3D", "val", "0"), el(pfx+"spPr").with(paint(i))))
	}
	s.kids = slices.Insert(s.kids, after(s, "idx", "order", "tx", "spPr", "explosion", "invertIfNegative", "pictureOptions", "dPt"), made...)
	slices.SortStableFunc(s.kids, func(x, y *node) int {
		if !x.is("dPt") || !y.is("dPt") {
			return 0
		}
		i, _ := strconv.Atoi(x.kid("idx").get("val"))
		j, _ := strconv.Atoi(y.kid("idx").get("val"))
		return i - j
	})
}

// overrideTheme gives a chart the theme it was drawn with, as Excel does when it
// pastes one with the look it had: for what the chart does not say itself.
func (b *bringing) overrideTheme(n *node, part, pfx string, rels *[]*node) {
	if slices.ContainsFunc(*rels, func(r *node) bool { return strings.HasSuffix(r.get("Type"), "/themeOverride") }) || len(b.styles.src.theme) == 0 {
		return
	}
	t, err := readNode(b.styles.src.theme)
	if err != nil || t.kid("themeElements") == nil {
		return
	}
	parts := t.kid("themeElements")
	apfx := strings.TrimSuffix(t.name, "theme")
	if parts.kid("clrScheme") == nil || parts.kid("fontScheme") == nil || parts.kid("fmtScheme") == nil || parts.hasIn("blip") {
		return
	}
	over := &node{name: apfx + "themeOverride", attrs: slices.DeleteFunc(slices.Clone(t.attrs), func(a nodeAttr) bool { return a.name == "name" })}
	over.with(parts.kid("clrScheme"), parts.kid("fontScheme"), parts.kid("fmtScheme"))
	data := over.part()
	name := ""
	for _, zp := range b.dst.list {
		if strings.HasPrefix(zp.name, "xl/theme/themeOverride") && bytes.Equal(zp.data, data) {
			name = zp.name
		}
	}
	if name == "" {
		name = b.dst.free("xl/theme/themeOverride1.xml")
		b.dst.put(name, data)
		b.dst.typed(name, "application/vnd.openxmlformats-officedocument.themeOverride+xml")
	}
	id := "rIdTheme"
	*rels = append(*rels, el("Relationship", "Id", id, "Type", docRelNS+"/themeOverride", "Target", relativeTo(b.copied[part], name)))
	if n.kid("clrMapOvr") != nil {
		return
	}
	m := el(pfx+"clrMapOvr", "bg1", "lt1", "tx1", "dk1", "bg2", "lt2", "tx2", "dk2", "accent1", "accent1", "accent2", "accent2", "accent3", "accent3",
		"accent4", "accent4", "accent5", "accent5", "accent6", "accent6", "hlink", "hlink", "folHlink", "folHlink")
	at := 0
	for i, k := range n.kids {
		if slices.Contains([]string{"date1904", "lang", "roundedCorners", "AlternateContent", "style"}, local(k.name)) {
			at = i + 1
		}
	}
	n.kids = slices.Insert(n.kids, at, m)
}
