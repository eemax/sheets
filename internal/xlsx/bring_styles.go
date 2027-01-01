package xlsx

import (
	"cmp"
	"fmt"
	"math"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// The formats of a sheet brought from another workbook, added to those of the
// workbook it comes to. Each is looked for first, by what it says, so that
// bringing a sheet again adds nothing. What another theme, palette or default
// font would show otherwise is written out.

// styleSide is a workbook's styles part, with what its colours and fonts mean.
type styleSide struct {
	root   *node
	boxes  map[int]bool // cell formats with an in-cell check box
	sight  *Sight       // its palette, looks and own font
	theme  []byte
	digits float64 // the width of a digit of its own font in pixels, 0 when not known
}

// styleParts are the lists of a styles part in the order they have to stand.
var styleParts = []string{"numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"}

func (p *pkg) styleSide() (*styleSide, error) {
	wbPath, relsPath, _, err := p.workbookParts()
	if err != nil {
		return nil, err
	}
	rels, err := p.rels(relsPath, pathDir(wbPath))
	if err != nil {
		return nil, err
	}
	var styles, theme string
	for _, r := range rels {
		switch {
		case strings.HasSuffix(r.Type, "/styles"):
			styles = r.Target
		case strings.HasSuffix(r.Type, "/theme"):
			theme = r.Target
		}
	}
	b, err := p.read(styles)
	if err != nil {
		return nil, fmt.Errorf("reading styles: %w", err)
	}
	b, ok := unprefix(b)
	if !ok {
		return nil, fmt.Errorf("its styles are written in a way sheets does not read")
	}
	s := &styleSide{sight: &Sight{palette: p.sightPalette(theme, styles)}, boxes: p.checkStyles(rels)}
	if s.root, err = readNode(b); err != nil {
		return nil, fmt.Errorf("reading styles: %w", err)
	}
	if err := s.sight.readLooks(p, styles); err != nil {
		return nil, err
	}
	if theme != "" {
		s.theme, _ = p.read(theme)
	}
	s.digits = digitWidth(s.sight.Font, s.sight.Size)
	return s, nil
}

// list is a list of the part; nil when it has none.
func (s *styleSide) list(name string) *node { return s.root.kid(name) }

func (s *styleSide) items(name string) []*node {
	if l := s.list(name); l != nil {
		return l.kids
	}
	return nil
}

// add puts an item at the end of a list, made where it is missing, and gives
// its number.
func (s *styleSide) add(name string, item *node) int {
	l := s.list(name)
	if l == nil {
		l = el(name)
		at := slices.IndexFunc(s.root.kids, func(k *node) bool {
			return slices.Index(styleParts, local(k.name)) > slices.Index(styleParts, name)
		})
		if at < 0 {
			at = len(s.root.kids)
		}
		s.root.kids = slices.Insert(s.root.kids, at, l)
	}
	l.kids = append(l.kids, item)
	l.set("count", strconv.Itoa(len(l.kids)))
	return len(l.kids) - 1
}

// digitWidths are the widths of a digit in fonts workbooks are made with, by
// their size: what column widths count.
var digitWidths = map[string]float64{"calibri": .507, "carlito": .507, "arial": .556, "helvetica": .556, "liberation sans": .556, "aptos narrow": .49,
	"times new roman": .5, "liberation serif": .5, "verdana": .636, "tahoma": .546, "segoe ui": .539, "courier new": .6, "cambria": .554, "georgia": .61}

func digitWidth(font string, size float64) float64 {
	return math.Round(digitWidths[strings.ToLower(font)] * size * 96 / 72)
}

// styleMerge brings formats from one workbook to another.
type styleMerge struct {
	src, dst *styleSide
	// values: the other file is one of values alone, and its cells take the
	// look of this workbook.
	values bool

	has  map[string]map[string]int // the items of each list of dst, by what they say
	made map[string]map[int]int    // where those of src went
	laid map[laidKey]int
}

type laidKey struct {
	xf   int
	look CellLook
}

func newStyleMerge(src, dst *styleSide) *styleMerge {
	m := &styleMerge{src: src, dst: dst, has: map[string]map[string]int{}, made: map[string]map[int]int{}, laid: map[laidKey]int{}}
	for _, name := range []string{"fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "dxfs"} {
		m.has[name], m.made[name] = map[string]int{}, map[int]int{}
		for i, n := range dst.items(name) {
			k := said(name, n)
			if _, ok := m.has[name][k]; !ok {
				m.has[name][k] = i
			}
		}
	}
	return m
}

// said is what an item says, however it is written.
func said(list string, n *node) string {
	switch n = n.clone(); list {
	case "fonts":
		n = usualFont(n)
	case "dxfs":
		if f := n.kid("font"); f != nil {
			for _, k := range f.kids {
				if v := k.get("val"); (v == "1" || v == "true") && !k.is("family") && !k.is("charset") && !k.is("sz") {
					k.drop("val") // one that says no says it to the cell's
				}
			}
			slices.SortStableFunc(f.kids, func(a, b *node) int { // excelize writes them in another order than Excel
				return slices.Index(fontOrder, local(a.name)) - slices.Index(fontOrder, local(b.name))
			})
		}
	case "borders":
		n.attrs = slices.DeleteFunc(n.attrs, func(a nodeAttr) bool { return !truthy(a.value) })
		n.keep(func(k *node) bool { return k.get("style") != "" && k.get("style") != "none" })
	case "cellXfs", "cellStyleXfs":
		n.keep(func(k *node) bool { return !k.is("extLst") })
		// That a format is applied is for the dialog; the format counts.
		n.attrs = slices.DeleteFunc(n.attrs, func(a nodeAttr) bool {
			return strings.HasPrefix(a.name, "apply") || a.value == "0" && a.name != "xfId" || a.value == "false"
		})
		for _, k := range n.kids {
			k.attrs = slices.DeleteFunc(k.attrs, func(a nodeAttr) bool {
				return a.name == "locked" && truthy(a.value) || a.name != "locked" && (a.value == "0" || a.value == "false") || a.name == "horizontal" && a.value == "general" || a.name == "vertical" && a.value == "bottom"
			})
		}
		n.keep(func(k *node) bool { return len(k.attrs) > 0 })
	}
	n.each(func(k *node) {
		slices.SortFunc(k.attrs, func(a, b nodeAttr) int { return cmp.Compare(a.name, b.name) })
		for i, a := range k.attrs {
			switch a.value {
			case "true":
				k.attrs[i].value = "1"
			case "false":
				k.attrs[i].value = "0"
			}
		}
		k.text = strings.TrimSpace(k.text)
	})
	return n.String()
}

var fontOrder = []string{"b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme"}

// usualFont gives a font's properties in the order Excel writes them, without
// those that say no.
func usualFont(n *node) *node {
	n.keep(func(k *node) bool {
		v := k.get("val")
		return slices.Contains(fontOrder, local(k.name)) && !(v == "0" || v == "false") && !(k.is("u") && v == "none")
	})
	for _, k := range n.kids {
		if v := k.get("val"); v == "1" || v == "true" || k.is("u") && v == "single" {
			if !k.is("family") && !k.is("charset") && !k.is("sz") {
				k.drop("val")
			}
		}
	}
	slices.SortStableFunc(n.kids, func(a, b *node) int {
		return slices.Index(fontOrder, local(a.name)) - slices.Index(fontOrder, local(b.name))
	})
	return n
}

// put gives the number of an item in a list of dst, added if it is not there.
func (m *styleMerge) put(list string, n *node) int {
	k := said(list, n)
	if i, ok := m.has[list][k]; ok {
		return i
	}
	i := m.dst.add(list, n)
	m.has[list][k] = i
	return i
}

// color makes a colour of src one that shows the same in dst: as it is where
// the two agree, or written out.
func (m *styleMerge) color(n *node) {
	c := colorRef{Auto: n.get("auto"), RGB: n.get("rgb"), Theme: n.get("theme"), Tint: n.get("tint"), Indexed: n.get("indexed")}
	if truthy(c.Auto) || c.Theme == "" && (c.Indexed == "" || c.Indexed == "64" || c.Indexed == "65" || c.Indexed == "81" || c.RGB != "") {
		return
	}
	was := m.src.sight.palette.of(&c)
	if was == "" || was == m.dst.sight.palette.of(&c) {
		return
	}
	n.drop("theme", "tint", "indexed", "auto")
	n.set("rgb", "FF"+was)
}

// colors does so for every colour in n.
func (m *styleMerge) colors(n *node) {
	n.each(func(k *node) {
		if len(k.attrs) > 0 && strings.Contains(strings.ToLower(local(k.name)), "color") {
			m.color(k)
		}
	})
}

// sameTheme tells whether the two workbooks' themes have the same colours.
func (m *styleMerge) sameTheme() bool {
	return m.src.sight.palette.scheme == m.dst.sight.palette.scheme
}

// face makes a font (of a cell, or of a run of its text) one of dst. whole
// says that what it leaves out is the workbook's own, as in a cell's.
func (m *styleMerge) face(n *node, whole bool) {
	m.colors(n)
	name := n.kid("name")
	if name == nil {
		name = n.kid("rFont")
	}
	a, b := m.src.sight, m.dst.sight
	if sc := n.kid("scheme"); sc != nil && name != nil {
		of := func(s *Sight) string {
			switch sc.get("val") {
			case "minor":
				return s.palette.minor.name(name.get("val"))
			case "major":
				return s.palette.major.name(name.get("val"))
			}
			return name.get("val")
		}
		if was := of(a); was != of(b) {
			name.set("val", was)
			n.keep(func(k *node) bool { return !k.is("scheme") })
		}
	}
	if !whole {
		return
	}
	if name == nil && a.Font != b.Font {
		n.kids = append(n.kids, el("name", "val", a.Font))
	}
	if n.kid("sz") == nil && a.Size != b.Size {
		n.kids = append(n.kids, el("sz", "val", strconv.FormatFloat(a.Size, 'g', -1, 64)))
	}
}

// moved is where item i of a list of src went; make makes it one of dst.
func (m *styleMerge) moved(list string, i int, make func(*node)) int {
	if to, ok := m.made[list][i]; ok {
		return to
	}
	items := m.src.items(list)
	if i < 0 || i >= len(items) {
		return 0
	}
	n := items[i].clone()
	n.keep(func(k *node) bool { return !k.is("extLst") })
	make(n)
	to := m.put(list, n)
	m.made[list][i] = to
	return to
}

func (m *styleMerge) font(i int) int {
	return m.moved("fonts", i, func(n *node) { m.face(n, true); usualFont(n) })
}

// numFmt is the number in dst of a number format of src.
func (m *styleMerge) numFmt(id string) string {
	code := ""
	for _, f := range m.src.items("numFmts") {
		if f.get("numFmtId") == id {
			code = f.get("formatCode")
		}
	}
	return m.code(id, code)
}

// code is a number of dst for a number format: its own where that means the
// same there. code is "" for one Excel comes with.
func (m *styleMerge) code(id, code string) string {
	n, _ := strconv.Atoi(id)
	most, there := 163, ""
	for _, f := range m.dst.items("numFmts") {
		v, _ := strconv.Atoi(f.get("numFmtId"))
		most = max(most, v)
		if v == n {
			there = f.get("formatCode")
		}
	}
	if code == there && (code != "" || n < 164) {
		return id
	}
	if code == "" {
		if code, _ = grid.BuiltinFormatCode(n); code == "" {
			return "0"
		}
	}
	for _, f := range m.dst.items("numFmts") {
		if f.get("formatCode") == code {
			return f.get("numFmtId")
		}
	}
	now := strconv.Itoa(most + 1)
	m.dst.add("numFmts", el("numFmt", "numFmtId", now, "formatCode", code))
	return now
}

// xf makes a format one of dst, with the font, fill and border given.
func (m *styleMerge) xf(n *node, font, fill, border int) {
	num := m.numFmt(cmp.Or(n.get("numFmtId"), "0"))
	was := *n
	n.attrs = nil
	for _, a := range []nodeAttr{{"numFmtId", num}, {"fontId", strconv.Itoa(font)}, {"fillId", strconv.Itoa(fill)}, {"borderId", strconv.Itoa(border)}} {
		n.attrs = append(n.attrs, a)
	}
	n.kids = slices.DeleteFunc(slices.Clone(was.kids), func(k *node) bool { return !k.is("alignment") && !k.is("protection") })
	for _, a := range []string{"quotePrefix", "pivotButton"} {
		if truthy(was.get(a)) {
			n.set(a, "1")
		}
	}
	for _, a := range []struct {
		name string
		on   bool
	}{{"applyNumberFormat", num != "0"}, {"applyFont", font != 0}, {"applyFill", fill != 0}, {"applyBorder", border != 0},
		{"applyAlignment", n.kid("alignment") != nil}, {"applyProtection", n.kid("protection") != nil}} {
		if a.on {
			n.set(a.name, "1")
		}
	}
}

func (m *styleMerge) parts(n *node) (font, fill, border int) {
	at := func(a string) int { i, _ := strconv.Atoi(n.get(a)); return i }
	return m.font(at("fontId")), m.moved("fills", at("fillId"), m.colors), m.moved("borders", at("borderId"), m.colors)
}

// cell is the number in dst of a cell format of src.
func (m *styleMerge) cell(i int) int {
	if len(m.src.items("cellXfs")) == 0 {
		return 0
	}
	if i < 0 || i >= len(m.src.items("cellXfs")) {
		i = 0
	}
	if m.values {
		return m.moved("cellXfs", i, func(n *node) {
			var own *node
			if xfs := m.dst.items("cellXfs"); len(xfs) > 0 {
				own = xfs[0]
			}
			at := func(a string) int { i, _ := strconv.Atoi(own.get(a)); return i }
			n.kids = nil
			m.xf(n, at("fontId"), at("fillId"), at("borderId"))
			n.set("xfId", cmp.Or(own.get("xfId"), "0"))
		})
	}
	return m.moved("cellXfs", i, func(n *node) {
		style, _ := strconv.Atoi(n.get("xfId"))
		font, fill, border := m.parts(n)
		m.xf(n, font, fill, border)
		n.set("xfId", strconv.Itoa(m.named(style)))
	})
}

// named is the place in dst of the named style (Normal, Percent, ...) that a
// format of src is made after. One dst has by that name keeps its look there:
// the format says its own whole.
func (m *styleMerge) named(xf int) int {
	var was *node
	for _, s := range m.src.items("cellStyles") {
		if s.get("xfId") == strconv.Itoa(xf) {
			was = s
			break
		}
	}
	if was == nil || was.get("builtinId") == "0" {
		return m.normal()
	}
	for _, s := range m.dst.items("cellStyles") {
		if strings.EqualFold(s.get("name"), was.get("name")) {
			i, _ := strconv.Atoi(s.get("xfId"))
			return i
		}
	}
	xfs := m.src.items("cellStyleXfs")
	if xf >= len(xfs) || len(m.dst.items("cellStyleXfs")) == 0 {
		return m.normal()
	}
	n := xfs[xf].clone()
	font, fill, border := m.parts(n)
	m.xf(n, font, fill, border)
	for _, a := range xfs[xf].attrs { // what the style leaves alone
		if strings.HasPrefix(a.name, "apply") {
			n.set(a.name, a.value)
		}
	}
	to := m.dst.add("cellStyleXfs", n) // one style each
	s := was.clone()
	s.keep(func(*node) bool { return false })
	s.drop("xr:uid")
	s.set("xfId", strconv.Itoa(to))
	m.dst.add("cellStyles", s)
	return to
}

// normal is the place of the Normal style in dst.
func (m *styleMerge) normal() int {
	for _, s := range m.dst.items("cellStyles") {
		if s.get("builtinId") == "0" {
			i, _ := strconv.Atoi(s.get("xfId"))
			return i
		}
	}
	return 0
}

// under is a cell format of src with what a table's style shows under it
// written in (look): for a theme whose colours dst does not have.
func (m *styleMerge) under(i int, look CellLook) int {
	own := m.src.sight.Look(i)
	if own == look {
		return m.cell(i)
	}
	key := laidKey{i, look}
	if to, ok := m.laid[key]; ok {
		return to
	}
	plain := m.cell(i) // may add to the list
	n := m.dst.items("cellXfs")[plain].clone()
	at := func(a string) int { i, _ := strconv.Atoi(n.get(a)); return i }
	item := func(list string, i int, name string) *node {
		if l := m.dst.items(list); i < len(l) {
			return l[i].clone()
		}
		return el(name)
	}
	rgb := func(c string) string { return "FF" + strings.TrimPrefix(c, "#") }
	font, fill, border := at("fontId"), at("fillId"), at("borderId")
	if own.Bold != look.Bold || own.Color != look.Color {
		f := item("fonts", font, "font")
		f.keep(func(k *node) bool { return !k.is("b") && !k.is("color") })
		if look.Bold {
			f.kids = append(f.kids, el("b"))
		}
		if look.Color != "" {
			f.kids = append(f.kids, el("color", "rgb", rgb(look.Color)))
		}
		font = m.put("fonts", usualFont(f))
	}
	if own.Fill != look.Fill && look.Fill != "" {
		fill = m.put("fills", el("fill").with(el("patternFill", "patternType", "solid").with(el("fgColor", "rgb", rgb(look.Fill)), el("bgColor", "indexed", "64"))))
	}
	b := item("borders", border, "border")
	for _, s := range []struct {
		name     string
		own, now Edge
	}{{"left", own.Left, look.Left}, {"right", own.Right, look.Right}, {"top", own.Top, look.Top}, {"bottom", own.Bottom, look.Bottom}} {
		if s.own == s.now {
			continue
		}
		e := el(s.name, "style", s.now.Style)
		if s.now.Color != "" {
			e.with(el("color", "rgb", rgb(s.now.Color)))
		}
		b.keep(func(k *node) bool { return !k.is(s.name) })
		b.kids = append(b.kids, e)
	}
	order := []string{"start", "left", "end", "right", "top", "bottom", "diagonal", "vertical", "horizontal"}
	slices.SortStableFunc(b.kids, func(x, y *node) int { return slices.Index(order, local(x.name)) - slices.Index(order, local(y.name)) })
	border = m.put("borders", b)
	for a, v := range map[string]int{"fontId": font, "fillId": fill, "borderId": border} {
		n.set(a, strconv.Itoa(v))
	}
	for _, a := range []string{"applyFont", "applyFill", "applyBorder"} {
		n.set(a, "1")
	}
	to := m.put("cellXfs", n)
	m.laid[key] = to
	return to
}

// dxf is the number in dst of a format of src that rules and tables lay over
// cells.
func (m *styleMerge) dxf(i int) int {
	return m.moved("dxfs", i, func(n *node) {
		if f := n.kid("font"); f != nil {
			m.face(f, false)
		}
		m.colors(n)
		if f := n.kid("numFmt"); f != nil {
			f.set("numFmtId", m.code("", f.get("formatCode")))
		}
	})
}

// tableStyle brings a table style somebody made, and gives its name in dst.
func (m *styleMerge) tableStyle(name string) string {
	find := func(s *styleSide, name string) *node {
		for _, t := range s.items("tableStyles") {
			if strings.EqualFold(t.get("name"), name) {
				return t
			}
		}
		return nil
	}
	was := find(m.src, name)
	if _, _, builtin := patternOf(name); was == nil || builtin {
		return name // one Excel comes with (LibreOffice writes those out), or none
	}
	// Two styles are one where they lay the same formats, wherever those are.
	says := func(t *node, dxfs []*node) string {
		t = t.clone()
		t.drop("xr9:uid", "count", "name")
		for _, k := range t.kids {
			if i, err := strconv.Atoi(k.get("dxfId")); err == nil && i < len(dxfs) {
				k.set("dxfId", said("dxfs", dxfs[i]))
			}
		}
		return said("", t)
	}
	n := was.clone()
	n.drop("xr9:uid")
	for _, k := range n.kids {
		if i, err := strconv.Atoi(k.get("dxfId")); err == nil {
			k.set("dxfId", strconv.Itoa(m.dxf(i)))
		}
	}
	for try := 1; ; try++ {
		to := name
		if try > 1 {
			to = fmt.Sprintf("%s %d", name, try)
		}
		n.set("name", to)
		there := find(m.dst, to)
		if there == nil {
			if m.dst.list("tableStyles") == nil {
				m.dst.add("tableStyles", n)
				m.dst.list("tableStyles").set("defaultTableStyle", "TableStyleMedium2")
				m.dst.list("tableStyles").set("defaultPivotStyle", "PivotStyleLight16")
				return to
			}
			m.dst.add("tableStyles", n)
			return to
		}
		if says(there, m.dst.items("dxfs")) == says(n, m.dst.items("dxfs")) {
			return to
		}
	}
}

// hasStyle tells whether dst has a named style.
func (m *styleMerge) hasStyle(name string) bool {
	return slices.ContainsFunc(m.dst.items("cellStyles"), func(s *node) bool { return s.get("name") == name })
}

// wide is a column's width of src in the digits of dst.
func (m *styleMerge) wide(w float64) float64 {
	if m.values || m.src.digits == 0 || m.dst.digits == 0 || m.src.digits == m.dst.digits {
		return w
	}
	return math.Round(w*m.src.digits/m.dst.digits*1e6) / 1e6
}

// sameFont tells whether the workbooks have the same font of their own.
func (m *styleMerge) sameFont() bool {
	a, b := m.src.sight, m.dst.sight
	return a.Font == b.Font && a.Size == b.Size
}
