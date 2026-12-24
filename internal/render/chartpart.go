package render

import (
	"bytes"
	"encoding/xml"
	"image/color"
	"math"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/xlsx"
)

// Reading a chart part: its elements whatever their prefix, colours from the
// workbook's theme, and what Excel takes for an element that is left out.

// node is an element of a part. Its methods take a nil node for one that is
// not there.
type node struct {
	name string
	attr map[string]string
	kids []*node
	text string
}

func parsePart(b []byte) *node {
	root := &node{}
	open := []*node{root}
	dec := xml.NewDecoder(bytes.NewReader(b))
	dec.Strict = false
	for {
		tok, err := dec.RawToken()
		if err != nil {
			break
		}
		top := open[len(open)-1]
		switch t := tok.(type) {
		case xml.StartElement:
			n := &node{name: t.Name.Local, attr: map[string]string{}}
			for _, a := range t.Attr {
				n.attr[a.Name.Local] = a.Value
			}
			top.kids = append(top.kids, n)
			open = append(open, n)
		case xml.EndElement:
			if len(open) > 1 {
				open = open[:len(open)-1]
			}
			if top.name == "AlternateContent" { // what every reader understands
				up := open[len(open)-1]
				up.kids = append(up.kids[:len(up.kids)-1], top.kid("Fallback").all()...)
			}
		case xml.CharData:
			top.text += string(t)
		}
	}
	if len(root.kids) == 0 {
		return nil
	}
	for _, k := range root.kids {
		if len(k.kids) > 0 {
			return k
		}
	}
	return root.kids[0]
}

func (n *node) all() []*node {
	if n == nil {
		return nil
	}
	return n.kids
}

func (n *node) kid(names ...string) *node {
	for _, name := range names {
		var next *node
		for _, k := range n.all() {
			if k.name == name {
				next = k
				break
			}
		}
		if n = next; n == nil {
			return nil
		}
	}
	return n
}

func (n *node) named(name string) (out []*node) {
	for _, k := range n.all() {
		if k.name == name {
			out = append(out, k)
		}
	}
	return out
}

// deep finds the elements of a name at any depth.
func (n *node) deep(name string) (out []*node) {
	for _, k := range n.all() {
		if k.name == name {
			out = append(out, k)
		}
		out = append(out, k.deep(name)...)
	}
	return out
}

// val is the val of the element under n that names lead to, "" without one.
func (n *node) val(names ...string) string {
	if k := n.kid(names...); k != nil {
		return k.attr["val"]
	}
	return ""
}

func (n *node) num(names ...string) (float64, bool) {
	v, err := strconv.ParseFloat(strings.TrimSpace(n.val(names...)), 64)
	return v, err == nil && !math.IsNaN(v) && !math.IsInf(v, 0)
}

func (n *node) numOr(or float64, names ...string) float64 {
	if v, ok := n.num(names...); ok {
		return v
	}
	return or
}

// flag is a yes or no; without the element, or.
func (n *node) flag(or bool, name string) bool {
	k := n.kid(name)
	if k == nil {
		return or
	}
	v, ok := k.attr["val"]
	return !ok || v == "1" || v == "true"
}

// chartBook is what the charts of a workbook have in common.
type chartBook struct {
	files  *xlsx.ChartFiles
	theme  map[string]color.NRGBA
	names  []*node
	sheets []string
	// strict tells how Excel takes a yes or no that is left out: as the
	// standard has it (yes), or, in a file that says it is Excel 2007's (as
	// XlsxWriter's do), as Excel 2007 wrote it (no). Excel's own answers:
	// what it saves of files from openpyxl and XlsxWriter.
	strict bool
}

func readChartBook(data []byte) (*chartBook, error) {
	files, err := xlsx.OpenChartFiles(data)
	if err != nil {
		return nil, err
	}
	b := &chartBook{files: files, theme: map[string]color.NRGBA{}, strict: true}
	for _, k := range parsePart(files.App).all() {
		if k.name == "AppVersion" && strings.HasPrefix(strings.TrimSpace(k.text), "12.") {
			b.strict = false
		}
	}
	for name, hex := range map[string]string{"dk1": "000000", "lt1": "FFFFFF", "dk2": "1F497D", "lt2": "EEECE1", "accent1": "4F81BD", "accent2": "C0504D",
		"accent3": "9BBB59", "accent4": "8064A2", "accent5": "4BACC6", "accent6": "F79646", "hlink": "0000FF", "folHlink": "800080"} {
		b.theme[name] = nrgba(hex)
	}
	if files.Theme != nil {
		for _, k := range parsePart(files.Theme).kid("themeElements", "clrScheme").all() {
			if c, ok := b.color(k); ok {
				b.theme[k.name] = c
			}
		}
	}
	wb := parsePart(files.Workbook)
	b.names = wb.kid("definedNames").named("definedName")
	for _, s := range wb.kid("sheets").named("sheet") {
		b.sheets = append(b.sheets, s.attr["name"])
	}
	return b, nil
}

// named is the formula of a defined name written as sheet!name or book!name.
func (b *chartBook) named(ref string) (string, bool) {
	i := strings.LastIndexByte(ref, '!')
	name, scope := ref[i+1:], ""
	if i >= 0 {
		scope = strings.ReplaceAll(strings.Trim(ref[:i], "'"), "''", "'")
	}
	found, ok := "", false
	for _, n := range b.names {
		if !strings.EqualFold(n.attr["name"], name) {
			continue
		}
		id, local := n.attr["localSheetId"]
		k, err := strconv.Atoi(id)
		if local && (err != nil || k < 0 || k >= len(b.sheets) || !strings.EqualFold(b.sheets[k], scope)) {
			continue
		}
		if !ok || local {
			found, ok = n.text, true
		}
	}
	return found, ok
}

func nrgba(hex string) color.NRGBA {
	c, _ := hexColor(hex)
	return color.NRGBA{c.R, c.G, c.B, 255}
}

var presetColors = map[string]string{"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000", "blue": "0000FF", "yellow": "FFFF00",
	"gray": "808080", "grey": "808080", "orange": "FFA500", "purple": "800080", "lime": "00FF00", "cyan": "00FFFF", "aqua": "00FFFF", "magenta": "FF00FF", "fuchsia": "FF00FF",
	"navy": "000080", "teal": "008080", "maroon": "800000", "olive": "808000", "silver": "C0C0C0", "brown": "A52A2A", "pink": "FFC0CB", "gold": "FFD700",
	"ltGray": "D3D3D3", "lightGray": "D3D3D3", "dkGray": "A9A9A9", "darkGray": "A9A9A9", "dkBlue": "00008B", "darkBlue": "00008B", "dkRed": "8B0000", "darkRed": "8B0000",
	"dkGreen": "006400", "darkGreen": "006400", "ltBlue": "ADD8E6", "lightBlue": "ADD8E6", "ltGreen": "90EE90", "lightGreen": "90EE90"}

// color is the colour an element holds (a solidFill, a stop of a gradient).
func (b *chartBook) color(n *node) (color.NRGBA, bool) {
	for _, k := range n.all() {
		var c color.NRGBA
		ok := true
		switch k.name {
		case "srgbClr":
			var rgb color.RGBA
			rgb, ok = hexColor(k.attr["val"])
			c = color.NRGBA{rgb.R, rgb.G, rgb.B, 255}
		case "sysClr":
			hex := k.attr["lastClr"]
			if hex == "" {
				hex = map[string]string{"window": "FFFFFF"}[k.attr["val"]]
			}
			if hex == "" {
				hex = "000000"
			}
			c = nrgba(hex)
		case "schemeClr":
			name := k.attr["val"]
			if as, is := map[string]string{"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}[name]; is {
				name = as
			}
			c, ok = b.theme[name]
		case "prstClr":
			var hex string
			hex, ok = presetColors[k.attr["val"]]
			c = nrgba(hex)
		case "scrgbClr":
			part := func(name string) uint8 { return toByte(fromLinear(percent(k.attr[name]))) }
			c = color.NRGBA{part("r"), part("g"), part("b"), 255}
		default:
			continue
		}
		if !ok {
			return c, false
		}
		return adjust(c, k), true
	}
	return color.NRGBA{}, false
}

func percent(s string) float64 {
	if t, ok := strings.CutSuffix(s, "%"); ok {
		v, _ := strconv.ParseFloat(t, 64)
		return v / 100
	}
	v, _ := strconv.ParseFloat(s, 64)
	return v / 100000
}

func toByte(v float64) uint8 { return uint8(math.Round(255 * math.Min(1, math.Max(0, v)))) }

func toLinear(v float64) float64 {
	if v <= 0.04045 {
		return v / 12.92
	}
	return math.Pow((v+0.055)/1.055, 2.4)
}

func fromLinear(v float64) float64 {
	if v <= 0.0031308 {
		return v * 12.92
	}
	return 1.055*math.Pow(v, 1/2.4) - 0.055
}

// adjust makes a colour lighter, darker or see-through as its element says.
func adjust(c color.NRGBA, n *node) color.NRGBA {
	r, g, b := float64(c.R)/255, float64(c.G)/255, float64(c.B)/255
	each := func(f func(float64) float64) { r, g, b = f(r), f(g), f(b) }
	alpha := 1.0
	for _, k := range n.all() {
		v := percent(k.attr["val"])
		switch k.name {
		case "alpha":
			alpha = v
		case "lumMod", "lumOff", "satMod", "satOff":
			h, s, l := toHSL(r, g, b)
			switch k.name {
			case "lumMod":
				l *= v
			case "lumOff":
				l += v
			case "satMod":
				s *= v
			case "satOff":
				s += v
			}
			r, g, b = fromHSL(h, math.Min(1, math.Max(0, s)), math.Min(1, math.Max(0, l)))
		case "tint":
			each(func(x float64) float64 { return fromLinear(toLinear(x)*v + 1 - v) })
		case "shade":
			each(func(x float64) float64 { return fromLinear(toLinear(x) * v) })
		}
	}
	return color.NRGBA{toByte(r), toByte(g), toByte(b), toByte(alpha)}
}

func toHSL(r, g, b float64) (h, s, l float64) {
	hi, lo := math.Max(r, math.Max(g, b)), math.Min(r, math.Min(g, b))
	l = (hi + lo) / 2
	d := hi - lo
	if d == 0 {
		return 0, 0, l
	}
	if s = d / (hi + lo); l > 0.5 {
		s = d / (2 - hi - lo)
	}
	switch hi {
	case r:
		h = math.Mod((g-b)/d+6, 6)
	case g:
		h = (b-r)/d + 2
	default:
		h = (r-g)/d + 4
	}
	return h / 6, s, l
}

func fromHSL(h, s, l float64) (r, g, b float64) {
	q := l + s - l*s
	if l < 0.5 {
		q = l * (1 + s)
	}
	p := 2*l - q
	at := func(t float64) float64 {
		t = math.Mod(t+1, 1)
		switch {
		case t < 1./6:
			return p + (q-p)*6*t
		case t < 0.5:
			return q
		case t < 2./3:
			return p + (q-p)*(2./3-t)*6
		}
		return p
	}
	return at(h + 1./3), at(h), at(h - 1./3)
}

// paint is a fill, or the colour of a line. set tells that the file says so:
// else it is Excel's own choice.
type paint struct {
	set, none bool
	c         color.NRGBA
}

type outline struct {
	paint
	w    float64 // pixels
	dash string
}

type shape struct {
	fill paint
	line outline
}

const emuPerPx = 9525

func (b *chartBook) paint(n *node) paint {
	for _, k := range n.all() {
		switch k.name {
		case "noFill":
			return paint{set: true, none: true}
		case "solidFill":
			if c, ok := b.color(k); ok {
				return paint{set: true, c: c}
			}
		case "gradFill": // its middle
			stops := k.kid("gsLst").named("gs")
			if len(stops) > 0 {
				if c, ok := b.color(stops[len(stops)/2]); ok {
					return paint{set: true, c: c}
				}
			}
		case "pattFill":
			if c, ok := b.color(k.kid("fgClr")); ok {
				return paint{set: true, c: c}
			}
		}
	}
	return paint{}
}

// shapeOf reads an spPr over what stands without it.
func (b *chartBook) shapeOf(spPr *node, or shape) shape {
	out := or
	if f := b.paint(spPr); f.set {
		out.fill = f
	}
	if ln := spPr.kid("ln"); ln != nil {
		if l := b.paint(ln); l.set {
			out.line.paint = l
		}
		if w, err := strconv.ParseFloat(ln.attr["w"], 64); err == nil {
			out.line.w = math.Max(w/emuPerPx, 0.75)
		}
		if d := ln.val("prstDash"); d != "" {
			out.line.dash = d
		}
	}
	return out
}

// words are how text looks.
type words struct {
	size         float64 // points
	bold, italic bool
	ink          color.NRGBA
	turn         float64 // degrees clockwise
	turned       bool    // the file sets the turn
}

// wordsOf reads run properties (rPr, defRPr) over what stands without them.
func (b *chartBook) wordsOf(rPr *node, or words) words {
	if rPr == nil {
		return or
	}
	if v, err := strconv.ParseFloat(rPr.attr["sz"], 64); err == nil && v > 0 {
		or.size = math.Min(v/100, 409) // Excel's largest
	}
	is := func(name string, to *bool) {
		if v, ok := rPr.attr[name]; ok {
			*to = v == "1" || v == "true"
		}
	}
	is("b", &or.bold)
	is("i", &or.italic)
	if p := b.paint(rPr); p.set && !p.none {
		or.ink = p.c
	}
	return or
}

func turnOf(body *node, or words) words {
	if v, err := strconv.ParseFloat(body.attrOr("rot"), 64); err == nil && math.Abs(v) <= 90*60000 {
		or.turn, or.turned = v/60000, true
	}
	switch body.attrOr("vert") {
	case "vert270":
		or.turn, or.turned = -90, true
	case "vert":
		or.turn, or.turned = 90, true
	}
	return or
}

func (n *node) attrOr(name string) string {
	if n == nil {
		return ""
	}
	return n.attr[name]
}

// textOf reads a txPr.
func (b *chartBook) textOf(txPr *node, or words) words {
	if txPr == nil {
		return or
	}
	if ps := txPr.named("p"); len(ps) > 0 {
		or = b.wordsOf(ps[0].kid("pPr", "defRPr"), or)
	}
	return turnOf(txPr.kid("bodyPr"), or)
}
