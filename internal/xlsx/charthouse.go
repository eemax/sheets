package xlsx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"html"
	"path"
	"reflect"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"sync"
	"unicode/utf16"

	"github.com/eemax/sheets/internal/grid"
)

// The life of a chart in the house style after it was added. Its drawing is
// named for it ("sheets chart 3"), which Excel keeps and nobody sees but in
// the Selection pane; everything else is read from the chart itself.
//
// Every edit ends here (settleCharts), whichever editor made it, on the file
// it leaves. A chart whose data, names or unit changed is drawn again from
// its spec, so that names stand where lines now end and never on each other,
// the unit is the one the figures now have, and what stood out still does.
// A chart someone has restyled in Excel is theirs: only what would be untrue
// is moved (a name left behind at a line's old end), and its look stays.
// The hidden names (one for each chart with a bar that stands out) are made
// and taken away here and nowhere else.

var (
	houseMark   = regexp.MustCompile(`\bname="sheets chart (\d+)( \(focus chosen\))?"`)
	chartNameID = regexp.MustCompile(`^` + regexp.QuoteMeta(recordPrefix) + `chart(\d+)\.(?:focus|follow)$`)
	chartNameEl = regexp.MustCompile(`<((?:\w+:)?)definedName\b[^>]*\bname="(` + regexp.QuoteMeta(recordPrefix) + `chart\d+\.(?:focus|follow))"[^>]*>([^<]*)</(?:\w+:)?definedName>`)
	anchorExt   = regexp.MustCompile(`<(?:\w+:)?ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"`)
	namesOpened = regexp.MustCompile(`<(?:\w+:)?definedNames[\s/>]`)
	namesClosed = regexp.MustCompile(`</(?:\w+:)?definedNames>`)
	namesEmpty  = regexp.MustCompile(`<(?:\w+:)?definedNames\s*(?:/>|>\s*</(?:\w+:)?definedNames>)`)
	namesAfter  = regexp.MustCompile(`</((?:\w+:)?)(?:sheets|functionGroups|externalReferences)>`)
	pointIdx    = regexp.MustCompile(`(<(?:\w+:)?dPt>\s*<(?:\w+:)?idx val=")(\d+)(")`)
	pointEl     = regexp.MustCompile(`(?s)<(?:\w+:)?dPt>.*?</(?:\w+:)?dPt>`)
	fillEl      = regexp.MustCompile(`(?s)<(?:\w+:)?solidFill>.*?</(?:\w+:)?solidFill>`)
	sheetTag    = regexp.MustCompile(`<(?:\w+:)?sheet\b[^>]*>`)
	coverRef    = regexp.MustCompile(`(<(?:\w+:)?f>)[^<]*!` + regexp.QuoteMeta(recordPrefix) + `chart\d+\.(focus|follow)(</)`)
	coverName   = regexp.MustCompile(`!(` + regexp.QuoteMeta(recordPrefix) + `chart\d+\.(?:focus|follow))$`)
	coverID     = regexp.MustCompile(`!` + regexp.QuoteMeta(recordPrefix) + `chart(\d+)\.(?:focus|follow)</`)
	figureIs    = regexp.MustCompile(`^(?:IF\(|CHOOSE\(.*?IF\()AND\(INDEX\(.*?\)=(?:` + literalIs + `),INDEX\([^)]*\)=(-?[0-9.eE+-]+)[,)]`)
	focusIs     = regexp.MustCompile(`^.*?=(` + literalIs + `)[,)]`)
)

// literalIs is a cell as a formula has it (literal).
const literalIs = `"(?:[^"]|"")*"(?:&"(?:[^"]|"")*")*|TRUE|FALSE|-?[0-9.eE+-]+`

// houseName is what the drawing of a chart in the house style is called: its
// number, and whether what stands out in it was chosen with --focus.
func houseName(id int, chosen bool) string {
	return fmt.Sprintf("sheets chart %d", id) + map[bool]string{true: " (focus chosen)"}[chosen]
}
func focusName(id int) string  { return fmt.Sprintf(recordPrefix+"chart%d.focus", id) }
func followName(id int) string { return fmt.Sprintf(recordPrefix+"chart%d.follow", id) }

// focusRef and followRef are those names as the chart reads them, on the sheet of
// its cells.
func (s *ChartSpec) focusRef(id int) string  { return s.home() + "!" + focusName(id) }
func (s *ChartSpec) followRef(id int) string { return s.home() + "!" + followName(id) }

func (s *ChartSpec) home() string {
	sheet, _, _ := strings.Cut(s.Series[0].Values, "!$")
	return sheet
}

// focusNames are the formulas of the two hidden names of a chart, "" for none:
// what lies over the bars in grey, and over that in colour.
type focusNames struct {
	cover, follow string
	sure          bool // the second finds what the chart is about, wherever it is
}

// into notes them as the names of a chart.
func (f focusNames) into(set map[string]string, id int) {
	if f.cover != "" {
		set[focusName(id)], set[followName(id)] = f.cover, f.follow
	}
}

// houseChart is where a chart in the house style is in a file.
type houseChart struct {
	id            int
	sheet, cell   string
	part, drawing string
	anchor        []byte
	w, h          uint
}

func (c houseChart) at() string { return grid.QuoteSheet(c.sheet) + "!" + c.cell }

// houseID is a chart's number in the house style, 0 where it is not in it: its
// drawing has it, or (openpyxl names every drawing anew) what it reads.
func (p *pkg) houseID(anchor []byte, part string) int {
	g := houseMark.FindSubmatch(anchor)
	if g == nil {
		b, err := p.raw(part)
		if err != nil {
			return 0
		}
		if g = coverID.FindSubmatch(b); g == nil {
			return 0
		}
	}
	id, _ := strconv.Atoi(string(g[1]))
	return id
}

// houseDrawn tells a chart in the house style by the ink of its axis, where
// nothing else is left to tell it by.
func (p *pkg) houseDrawn(part string) bool {
	b, err := p.raw(part)
	return err == nil && HouseDrawn(b)
}

// HouseDrawn tells a chart part in the house style by its axes, without the
// name of its drawing, which some programs drop.
func HouseDrawn(b []byte) bool {
	if !bytes.Contains(b, []byte(`"45000"`)) {
		return false
	}
	area := parseNode(b).at("chartSpace", "chart", "plotArea")
	for _, kind := range []string{"catAx", "dateAx"} {
		for _, a := range area.all(kind) {
			if colorOf(a.at("spPr", "ln", "solidFill")) == colorNamed(axisInk) {
				return true
			}
		}
	}
	return false
}

// houseCharts finds the charts in the house style. One that has lost its
// number has 0: what would be untrue in it is moved, as in one restyled.
func (p *pkg) houseCharts() []houseChart {
	var out []houseChart
	sheets := p.drawnSheets()
	names := make([]string, 0, len(sheets))
	for n := range sheets {
		names = append(names, n)
	}
	slices.Sort(names)
	for _, sheet := range names {
		drawing := p.sheetParts(sheets[sheet]).drawing
		if drawing == "" {
			continue
		}
		b, err := p.raw(drawing)
		if err != nil {
			continue
		}
		rels, err := p.rels(path.Join(path.Dir(drawing), "_rels", path.Base(drawing)+".rels"), path.Dir(drawing))
		if err != nil {
			continue
		}
		for _, el := range chartAnchorEl.FindAll(b, -1) {
			ids := chartID.FindAllSubmatch(el, -1)
			if len(ids) != 1 || groupEl.Match(el) {
				continue
			}
			c := houseChart{sheet: sheet, drawing: drawing, anchor: el}
			if g := fromEl.FindSubmatch(el); g != nil {
				col, _ := strconv.Atoi(string(g[1]))
				row, _ := strconv.Atoi(string(g[2]))
				c.cell = grid.CellName(row+1, col+1)
			}
			c.w, c.h = anchorSize(el)
			for _, r := range rels {
				if r.ID == string(ids[0][1]) {
					c.part = r.Target
				}
			}
			if c.part == "" {
				continue
			}
			if c.id = p.houseID(el, c.part); c.id > 0 || p.houseDrawn(c.part) {
				out = append(out, c)
			}
		}
	}
	return out
}

// chartsShown are the chart parts some drawing shows.
func (p *pkg) chartsShown() map[string]bool {
	out := map[string]bool{}
	for _, sheet := range p.drawnSheets() {
		drawing := p.sheetParts(sheet).drawing
		if drawing == "" {
			continue
		}
		rels, err := p.rels(path.Join(path.Dir(drawing), "_rels", path.Base(drawing)+".rels"), path.Dir(drawing))
		if err != nil {
			continue
		}
		for _, r := range rels {
			out[strings.ToLower(r.Target)] = true
		}
	}
	return out
}

// anchorSize is a drawing's size in pixels, 0 where only cells say it.
func anchorSize(el []byte) (w, h uint) {
	const emuPerPixel = 9525
	if g := anchorExt.FindSubmatch(el); g != nil {
		cx, _ := strconv.Atoi(string(g[1]))
		cy, _ := strconv.Atoi(string(g[2]))
		w, h = uint(cx/emuPerPixel), uint(cy/emuPerPixel)
	}
	return w, h
}

// --- reading a chart back

// xnode is an element of a chart, whatever its namespace's prefix.
type xnode struct {
	name string
	attr map[string]string
	kids []*xnode
	text string
}

func parseNode(b []byte) *xnode {
	dec := xml.NewDecoder(bytes.NewReader(b))
	root := &xnode{}
	stack := []*xnode{root}
	for {
		tok, err := dec.RawToken()
		if err != nil {
			break
		}
		top := stack[len(stack)-1]
		switch t := tok.(type) {
		case xml.StartElement:
			n := &xnode{name: t.Name.Local, attr: map[string]string{}}
			for _, a := range t.Attr {
				n.attr[a.Name.Local] = a.Value
			}
			top.kids = append(top.kids, n)
			stack = append(stack, n)
		case xml.EndElement:
			if len(stack) > 1 {
				stack = stack[:len(stack)-1]
			}
		case xml.CharData:
			top.text += string(t)
		}
	}
	return root
}

// at follows a path of element names, nil where there is none.
func (n *xnode) at(names ...string) *xnode {
	for _, name := range names {
		if n == nil {
			return nil
		}
		i := slices.IndexFunc(n.kids, func(k *xnode) bool { return k.name == name })
		if i < 0 {
			return nil
		}
		n = n.kids[i]
	}
	return n
}

func (n *xnode) all(name string) (out []*xnode) {
	if n != nil {
		for _, k := range n.kids {
			if k.name == name {
				out = append(out, k)
			}
		}
	}
	return out
}

func (n *xnode) val(names ...string) string {
	if n = n.at(names...); n == nil {
		return ""
	}
	return n.attr["val"]
}

// colorOf names the colour in a solidFill: "tx1 alpha34000", "1F5FA8".
func colorOf(fill *xnode) string {
	if fill == nil || len(fill.kids) == 0 {
		return ""
	}
	c := fill.kids[0]
	out := strings.ToUpper(c.attr["val"])
	if c.name == "schemeClr" {
		out = c.attr["val"]
	}
	for _, m := range c.kids {
		if m.attr["val"] != "100000" {
			out += " " + m.name + m.attr["val"]
		}
	}
	return out
}

func colorNamed(el string) string { return colorOf(parseNode([]byte(el))) }

var (
	quietInks = []string{colorNamed(quietLine), colorNamed(quietDeep), colorNamed(quietShades[0]), colorNamed(quietShades[1])}
	planInks  = []string{colorNamed(planBar)}
)

// drawnSeries is one series of a chart that is there.
type drawnSeries struct {
	idx               int
	typed             string // its name where no cell has it
	name, cats, vals  string
	color, line, dash string
	node              *xnode
}

func (s drawnSeries) shown() string {
	if s.color != "" {
		return s.color
	}
	return s.line
}

type drawnGroup struct {
	kind, dir, grouping string
	scale               string // the value axis it stands on
	ser                 []drawnSeries
}

func plotGroups(root *xnode) (out []drawnGroup) {
	area := root.at("chartSpace", "chart", "plotArea")
	if area == nil {
		return nil
	}
	for _, k := range area.kids {
		if !strings.HasSuffix(k.name, "Chart") {
			continue
		}
		g := drawnGroup{kind: k.name, dir: k.val("barDir"), grouping: k.val("grouping")}
		for _, id := range k.all("axId") {
			for _, a := range area.all("valAx") {
				if v := id.attr["val"]; v != "" && a.val("axId") == v {
					g.scale = v
				}
			}
		}
		for _, s := range k.all("ser") {
			d := drawnSeries{node: s}
			d.idx, _ = strconv.Atoi(s.val("idx"))
			ref := func(names ...string) string {
				for _, n := range names {
					for _, r := range []string{"strRef", "numRef", "multiLvlStrRef"} {
						if f := s.at(n, r, "f"); f != nil {
							return f.text
						}
					}
				}
				return ""
			}
			if v := s.at("tx", "v"); v != nil {
				d.typed = v.text
			}
			d.name, d.cats, d.vals = ref("tx"), ref("cat", "xVal"), ref("val", "yVal")
			d.color, d.line = colorOf(s.at("spPr", "solidFill")), colorOf(s.at("spPr", "ln", "solidFill"))
			if g.kind == "scatterChart" { // its dots are all there is of it
				d.color = colorOf(s.at("marker", "spPr", "solidFill"))
			}
			if d.dash = s.val("spPr", "ln", "prstDash"); d.dash == "solid" { // as openpyxl says it
				d.dash = ""
			}
			g.ser = append(g.ser, d)
		}
		out = append(out, g)
	}
	return out
}

func isPercent(wb *grid.Workbook, ref string) bool {
	cells, _ := cellsOf(wb, ref)
	_, f := numbersOf(wb, cells)
	return f.Kind == grid.Percent
}

// readHouse reads the spec of a chart in the house style back from it: false
// where it is one no more (someone gave it another type in Excel). The words
// are as drawn (see ownWords). Which category stands out, the point with the
// colour says (find); the hidden name says it where someone has moved the rows
// under it in Excel.
func readHouse(b []byte, c houseChart, names map[string]string) (s ChartSpec, ok bool) {
	root := parseNode(b)
	gs := plotGroups(root)
	helper := ""
	gs = slices.DeleteFunc(gs, func(g drawnGroup) bool { // the covers of a pie
		only := len(g.ser) > 0
		for _, d := range g.ser {
			if only = only && isHelper(d.vals); only && !strings.HasSuffix(d.vals, ".follow") {
				helper = nameRead(d.vals)
			}
		}
		return only
	})
	if len(gs) == 0 {
		return s, false
	}
	mark := houseMark.FindSubmatch(c.anchor)
	s = ChartSpec{point: -1, FocusGiven: mark != nil && len(mark[2]) > 0, Sheet: c.sheet, Anchor: c.cell, Width: c.w, Height: c.h}
	if s.Width == 0 || s.Height == 0 {
		s.Width, s.Height = 640, 360
	}
	var title, sub []string
	for _, p := range root.at("chartSpace", "chart", "title", "tx", "rich").all("p") {
		text, bold := "", false
		for _, r := range p.all("r") {
			if t := r.at("t"); t != nil {
				text += t.text
			}
			if pr := r.at("rPr"); pr != nil {
				if v := pr.attr["b"]; v == "1" || v == "true" {
					bold = true
				}
				if l := pr.at("latin"); l != nil && s.Font == "" {
					s.Font = l.attr["typeface"]
				}
			}
		}
		if bold && len(sub) == 0 {
			title = append(title, text)
		} else {
			sub = append(sub, text)
		}
	}
	s.head, s.sub = strings.TrimSpace(strings.Join(title, " ")), strings.TrimSpace(strings.Join(sub, " "))

	var ser []drawnSeries
	take := func(list []drawnSeries) {
		for _, d := range list {
			if isHelper(d.vals) {
				if !strings.HasSuffix(d.vals, ".follow") {
					helper = nameRead(d.vals)
				}
				continue
			}
			ser = append(ser, d)
		}
	}
	stacked := gs[0].grouping == "stacked"
	kinds := ""
	for _, g := range gs {
		kinds += g.kind + " "
	}
	bar := map[string]string{"bar": "bar"}[gs[0].dir]
	if bar == "" {
		bar = "column"
	}
	switch strings.TrimSpace(kinds) {
	case "barChart":
		s.Type, s.Stacked = bar, stacked
		take(gs[0].ser)
	case "barChart barChart":
		s.Type = bar
		take(gs[1].ser)
		take(gs[0].ser)
		s.Against = len(ser)
	case "barChart lineChart":
		s.Type, s.Rate = "column", 2
		take(gs[0].ser)
		take(gs[1].ser)
	case "lineChart":
		s.Type = "line"
		take(gs[0].ser)
		slices.SortStableFunc(ser, func(a, b drawnSeries) int { return a.idx - b.idx })
	case "areaChart":
		s.Type, s.Stacked = "area", true
		take(gs[0].ser)
	case "areaChart lineChart":
		s.Type = "area"
		take(gs[0].ser)
	case "pieChart":
		s.Type = "pie"
		take(gs[0].ser)
	case "scatterChart":
		s.Type = "scatter"
		take(gs[0].ser)
	default:
		return s, false
	}
	if len(ser) == 0 || s.Rate > 0 && len(ser) != 2 || s.Against > 0 && len(ser) != 2 {
		return s, false
	}
	s.Categories = ser[0].cats
	loud := -1
	for i, d := range ser {
		if _, _, ok := chartArea(d.vals); !ok && !strings.Contains(d.vals, "#REF!") {
			return s, false
		}
		s.Series = append(s.Series, SeriesSpec{Name: d.name, Values: d.vals, Text: d.typed})
		if s.Type == "line" && d.dash != "" && len(ser) == 2 {
			s.Against = i + 1
		}
		if !isQuiet(d.shown()) && s.Against != i+1 {
			if loud == -1 {
				loud = i
			} else {
				loud = -2
			}
		}
	}
	s.CategoryName = beside(s.Categories, s.headed())
	switch {
	case helper != "":
		s.Focus = FocusCategory
		s.point, s.unnamed = loudPoint(ser[0].node), names[helper] == ""
		if g := focusIs.FindStringSubmatch(names[helper]); g != nil {
			s.FocusValue = g[1]
		}
		if g := figureIs.FindStringSubmatch(names[helper]); g != nil {
			s.figure1 = g[1]
		}
	case s.Rate > 0:
		if !isQuiet(ser[0].shown()) { // the line is dark then, not one of the greys
			s.Focus = FocusSeries
		}
	case len(ser) > 1 && loud >= 0 && s.Against == 0:
		s.Focus, s.FocusSeries = FocusSeries, loud
	case s.Type == "line":
		for _, l := range ser[0].node.at("dLbls").all("dLbl") {
			if l.val("dLblPos") == "t" {
				s.Focus = FocusCategory
				s.point, _ = strconv.Atoi(l.val("idx"))
			}
		}
	case s.Type != "scatter": // LibreOffice keeps the colour, and not what covers it
		s.pointAlone(ser[0].node)
	}
	return s, true
}

// isQuiet tells the greys of the house, also where a program has written them
// out as colours (LibreOffice does).
func isQuiet(c string) bool {
	if slices.Contains(quietInks, strings.Replace(c, "000000 ", "tx1 ", 1)) {
		return true
	}
	return len(c) == 6 && strings.EqualFold(c[:2], c[2:4]) && strings.EqualFold(c[:2], c[4:]) && c[0] >= '9'
}

// loudPoint is the one point of a series with a colour, -1 where there is none
// or more than one.
func loudPoint(ser *xnode) int {
	at := -1
	for _, pt := range ser.all("dPt") {
		if c := colorOf(pt.at("spPr", "solidFill")); c != "" && !isQuiet(c) {
			if at >= 0 {
				return -1
			}
			at, _ = strconv.Atoi(pt.val("idx"))
		}
	}
	return at
}

// pointAlone has the one point with a colour, among quiet ones, stand out.
func (s *ChartSpec) pointAlone(ser *xnode) {
	at := loudPoint(ser)
	quiet := isQuiet(colorOf(ser.at("spPr", "solidFill")))
	if s.Type == "pie" { // one slice alone has a colour and does not stand out
		quiet = len(ser.all("dPt")) > 1
	}
	if at >= 0 && quiet {
		s.Focus, s.point = FocusCategory, at
	}
}

// headed is a cell on the line the series have their names on: the first of those
// names, or the cell before the values where all are typed.
func (s *ChartSpec) headed() string {
	for _, sr := range s.Series {
		if _, _, ok := chartArea(sr.Name); ok {
			return sr.Name
		}
	}
	if len(s.Series) == 0 {
		return ""
	}
	return headOver(s.Series[0].Values)
}

// headOver is the cell over a column of values, or left of a row of them.
func headOver(values string) string {
	sheet, r, ok := chartArea(values)
	switch {
	case ok && r.C1 == r.C2 && r.R1 > 1:
		return ChartRef(sheet, grid.Range{R1: r.R1 - 1, C1: r.C1, R2: r.R1 - 1, C2: r.C1})
	case ok && r.R1 == r.R2 && r.C1 > 1 && r.C2 > r.C1:
		return ChartRef(sheet, grid.Range{R1: r.R1, C1: r.C1 - 1, R2: r.R1, C2: r.C1 - 1})
	}
	return ""
}

// beside is the cell with the name of the categories: over them (or left of
// them) on the line the series have their names on.
func beside(cats, head string) string {
	sheet, r, ok := chartArea(cats)
	_, n, ok2 := chartArea(head)
	if !ok || !ok2 {
		return ""
	}
	switch {
	case r.C1 == r.C2 && n.R1 < r.R1:
		return ChartRef(sheet, grid.Range{R1: n.R1, C1: r.C1, R2: n.R1, C2: r.C1})
	case r.R1 == r.R2 && n.C1 < r.C1:
		return ChartRef(sheet, grid.Range{R1: r.R1, C1: n.C1, R2: r.R1, C2: n.C1})
	}
	return ""
}

// literal is a cell as a formula has it.
func literal(c *grid.Cell) string {
	switch {
	case c == nil || c.Kind == grid.Empty:
		return ""
	case c.Kind == grid.Number:
		return strconv.FormatFloat(c.Num, 'g', -1, 64)
	case c.Kind == grid.Bool:
		return strings.ToUpper(strconv.FormatBool(c.Bool))
	}
	// Excel takes no text of over 255 characters in a formula: it is put together.
	var parts []string
	for r := []rune(c.Text); ; {
		n, size := 0, 0
		for ; n < len(r) && size < 250; n++ { // as Excel counts them, two for an emoji
			size += len(utf16.Encode(r[n : n+1]))
		}
		parts = append(parts, `"`+strings.ReplaceAll(string(r[:n]), `"`, `""`)+`"`)
		if r = r[n:]; len(r) == 0 {
			return strings.Join(parts, "&")
		}
	}
}

// spoken is the text of a cell as a formula has it.
func spoken(lit string) string {
	if !strings.HasPrefix(lit, `"`) {
		return lit
	}
	var b strings.Builder
	for i := 1; i < len(lit); i++ {
		if lit[i] == '"' {
			if i++; i < len(lit) && lit[i] == '&' { // `"&"`: the next piece
				i++
				continue
			}
			if i >= len(lit) {
				break
			}
		}
		b.WriteByte(lit[i])
	}
	return b.String()
}

// untold is what stood out where nothing says any more what it was.
const untold = "\x00"

// rowAt is the row of the point with the colour, -1 for none.
func (s *ChartSpec) rowAt(wb *grid.Workbook) int {
	try := *s
	try.Series = slices.Clone(s.Series)
	if try.Focus = FocusNone; try.fill(wb) != nil {
		return -1
	}
	row := try.rowOf(s.point)
	if row >= len(try.CategoryText) || row >= 0 && try.CategoryText[row] == "" {
		return -1
	}
	return row
}

// find has a category that stands out told by its row: the one with the
// colour, where the hidden name (FocusValue) says no other; else the one the
// name was given for, wherever someone has moved it. Where neither tells, or
// several are named so, nothing stands out, and that is said: it is never
// guessed.
func (s *ChartSpec) find(wb *grid.Workbook) {
	if s.Focus != FocusCategory {
		return
	}
	cells, _ := cellsOf(wb, s.Categories)
	var figures []*grid.Cell
	if s.figure1 != "" {
		figures, _ = cellsOf(wb, s.Series[0].Values)
	}
	is := func(i int) bool {
		l := literal(cells[i])
		return l != "" && strings.EqualFold(l, s.FocusValue) && (s.figure1 == "" || i < len(figures) && literal(figures[i]) == s.figure1)
	}
	row := s.rowAt(wb)
	if s.FocusValue == "" {
		if row < 0 {
			s.Focus, s.lost = FocusNone, untold
			return
		}
		s.place(row)
		return
	}
	if row < 0 || !is(row) {
		row = -1
		for i := range cells {
			if is(i) {
				if row >= 0 {
					row = -2
					break
				}
				row = i
			}
		}
	}
	if row >= 0 {
		s.place(row)
		return
	}
	s.Focus, s.twins = FocusNone, row == -2
	s.lost = spoken(s.FocusValue)
}

// place has the category of a row stand out.
func (s *ChartSpec) place(row int) { s.Focus, s.FocusAt, s.placed = FocusCategory, row, true }

// ownWords leaves the title and the line under it empty where they are what
// the chart says by itself, so that they follow the names of the columns; and
// takes off a line that was given the unit put after it.
func (s *ChartSpec) ownWords(wb *grid.Workbook) {
	head, sub := s.head, s.sub
	try := *s
	try.Title, try.Subtitle = "", ""
	try.Series = slices.Clone(s.Series)
	if try.fill(wb) != nil {
		s.Title, s.Subtitle = head, sub
		return
	}
	if head != try.head {
		s.Title, try.Title = head, head
		if try.fill(wb) != nil {
			return
		}
	}
	if sub == try.sub {
		return
	}
	s.Subtitle = sub
	if sub == "" {
		return
	}
	if i := strings.LastIndex(sub, ", "); i > 0 {
		try.Subtitle = sub[:i]
		if try.fill(wb) == nil && try.sub == sub {
			s.Subtitle = sub[:i]
		}
	}
}

// ChartLook is what of a chart's look someone may have changed by hand: not where
// things stand, nor what follows from the data.
func ChartLook(b []byte) string {
	root := parseNode(b)
	var out []string
	add := func(v ...string) { out = append(out, strings.Join(v, " ")) }
	text := func(pr *xnode) string {
		if pr == nil {
			return ""
		}
		face := ""
		if l := pr.at("latin"); l != nil {
			face = l.attr["typeface"]
		}
		bold := pr.attr["b"] == "1" || pr.attr["b"] == "true"
		return fmt.Sprint(pr.attr["sz"], bold, face, colorOf(pr.at("solidFill")))
	}
	chart := root.at("chartSpace", "chart")
	runs := map[string]bool{}
	for _, p := range chart.at("title", "tx", "rich").all("p") {
		for _, r := range p.all("r") {
			runs[text(r.at("rPr"))] = true
		}
	}
	add("title", fmt.Sprint(runs)) // sorted by fmt
	add("paper", colorOf(root.at("chartSpace", "spPr", "solidFill")), colorOf(root.at("chartSpace", "spPr", "ln", "solidFill")))
	add("legend", fmt.Sprint(chart.at("legend") != nil))
	for _, g := range plotGroups(root) {
		// What covers a colour is empty or grey, and nobody's to change.
		g.ser = slices.DeleteFunc(g.ser, func(s drawnSeries) bool { return isHelper(s.vals) })
		if len(g.ser) == 0 {
			continue
		}
		add(g.kind, g.dir, g.grouping)
		for _, s := range g.ser {
			w := ""
			if s.line != "" {
				w = s.node.at("spPr", "ln").attr["w"]
			}
			add("series", s.vals, s.color, s.line, w, s.dash, s.node.val("marker", "symbol"))
			points := map[string]bool{} // whichever has it: it moves with its row
			for _, pt := range s.node.all("dPt") {
				points[colorOf(pt.at("spPr", "solidFill"))] = true
			}
			add("points", fmt.Sprint(points))
			seen := map[string]bool{}
			labels := s.node.at("dLbls")
			for _, l := range append(labels.all("dLbl"), labels) {
				if l != nil && (l.val("showVal") == "1" || l.val("showSerName") == "1" || l.val("showPercent") == "1") {
					if ps := l.at("txPr").all("p"); len(ps) > 0 {
						seen[text(ps[0].at("pPr", "defRPr"))] = true
					}
				}
			}
			add("labels", fmt.Sprint(seen))
		}
	}
	for _, kind := range []string{"catAx", "dateAx", "valAx"} {
		for _, a := range chart.at("plotArea").all(kind) {
			if a.val("delete") == "1" { // Excel keeps no more of it
				add(kind, "gone", a.val("scaling", "orientation"), fmt.Sprint(a.at("scaling", "max") != nil))
				continue
			}
			line := ""
			if ln := a.at("majorGridlines"); ln != nil {
				line = "grid " + colorOf(ln.at("spPr", "ln", "solidFill"))
			}
			txt := ""
			if ps := a.at("txPr").all("p"); len(ps) > 0 {
				txt = text(ps[0].at("pPr", "defRPr"))
			}
			add(kind, a.val("delete"), a.val("scaling", "orientation"), a.val("tickLblPos"), line, txt, fmt.Sprint(a.at("scaling", "max") != nil, a.at("title") != nil))
		}
	}
	return strings.Join(out, "\n")
}

// labelled tells which points of a chart have a label of their own, and how
// far from the point it is set, or a colour that is not a quiet one.
func labelled(b []byte) string {
	var out []string
	for _, g := range plotGroups(parseNode(b)) {
		for _, s := range g.ser {
			if isHelper(s.vals) { // it says of those under it what they say
				continue
			}
			for _, pt := range s.node.all("dPt") {
				if !isQuiet(colorOf(pt.at("spPr", "solidFill"))) {
					out = append(out, s.vals+" "+pt.val("idx"))
				}
			}
			for _, l := range append(s.node.at("dLbls").all("dLbl"), s.node.at("dLbls")) {
				if f := l.at("numFmt"); f != nil && f.attr["sourceLinked"] == "" {
					out = append(out, "a format Excel takes no notice of")
				}
			}
			for _, l := range s.node.at("dLbls").all("dLbl") {
				x, _ := strconv.ParseFloat(l.val("layout", "manualLayout", "x"), 64)
				y, _ := strconv.ParseFloat(l.val("layout", "manualLayout", "y"), 64)
				out = append(out, fmt.Sprintf("%s %s %.2f %.2f", s.vals, l.val("idx"), x+0.0001, y+0.0001))
			}
		}
	}
	slices.Sort(out)
	return strings.Join(out, "\n")
}

// --- after an edit

// chartNames are the hidden names of charts in a workbook part, each as a
// chart reads it (nameKey): a sheet copied in Excel has its own of the same
// name.
func chartNames(wb []byte) map[string]string {
	if !bytes.Contains(wb, []byte(`"`+recordPrefix+"chart")) {
		return map[string]string{}
	}
	var sheets []string
	for _, tag := range sheetTag.FindAll(wb, -1) {
		n, _ := tagAttr(tag, "name")
		sheets = append(sheets, html.UnescapeString(n))
	}
	out := map[string]string{}
	for _, g := range chartNameEl.FindAllSubmatch(wb, -1) {
		n, _ := tagAttr(g[0], "localSheetId")
		if i, err := strconv.Atoi(n); err == nil && i >= 0 && i < len(sheets) {
			out[nameKey(sheets[i], string(g[2]))] = html.UnescapeString(string(g[3]))
		}
	}
	return out
}

func nameKey(sheet, name string) string { return strings.ToLower(sheet) + "!" + name }

// nameRead is the key of the name a series reads ('A sheet'!_sheets.chart1.focus).
func nameRead(ref string) string {
	i := strings.LastIndexByte(ref, '!')
	return nameKey(strings.ReplaceAll(strings.Trim(ref[:max(i, 0)], "'"), "''", "'"), ref[i+1:])
}

// themeLook is the font and the first accent colour of the workbook's theme:
// the one the workbook names, for a chart pasted with its look has one besides.
func (p *pkg) themeLook() (minor, accent string) {
	wbPath, relsPath, _, err := p.workbookParts()
	if err != nil {
		return "", ""
	}
	rels, err := p.rels(relsPath, path.Dir(wbPath))
	if err != nil {
		return "", ""
	}
	for _, r := range rels {
		if !strings.HasSuffix(r.Type, "/theme") {
			continue
		}
		b, err := p.raw(r.Target)
		if err != nil {
			return "", ""
		}
		el := parseNode(b).at("theme", "themeElements")
		if l := el.at("fontScheme", "minorFont", "latin"); l != nil {
			minor = l.attr["typeface"]
		}
		if c := el.at("clrScheme", "accent1", "srgbClr"); c != nil {
			accent = c.attr["val"]
		}
	}
	return minor, accent
}

func (s *ChartSpec) dressAsDrawn(minor, accent string) {
	face := s.Font
	if face == "+mn-lt" {
		face = minor
	}
	s.dress(face, minor, accent)
}

// openedCharts is a file opened to look after its charts.
type openedCharts struct {
	p             *pkg
	data          []byte
	charts        []houseChart
	names         map[string]string
	wbPart        string
	minor, accent string
	wb            *grid.Workbook // read when asked for
}

func openCharts(data []byte) (*openedCharts, error) {
	p, _, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	o := &openedCharts{p: p, data: data}
	if o.wbPart, _, _, err = p.workbookParts(); err != nil {
		return nil, err
	}
	b, err := p.raw(o.wbPart)
	if err != nil {
		return nil, err
	}
	o.names = chartNames(b)
	o.charts = p.houseCharts()
	if len(o.charts) > 0 {
		o.minor, o.accent = p.themeLook()
	}
	return o, nil
}

// book is the workbook as the charts read it: it has the cells down to the last
// row they draw, and may lack the others. An edit of a small sheet would
// otherwise take as long as reading all of a large workbook twice over.
func (o *openedCharts) book() (*grid.Workbook, error) {
	if o.wb == nil {
		o.wb = booksRead.of(o.data)
	}
	if o.wb == nil {
		if wb := stateOf(o.data).read(); wb != nil && wb.Resolver == nil {
			o.wb = wb
		}
	}
	if o.wb == nil {
		wb, _, _, err := parseSheets(o.data, false, o.reads())
		// Even a cached formula can read a what-if table or an
		// iterative formula outside the part read for the chart.
		if err == nil && (wb.Resolver != nil || slices.ContainsFunc(wb.Sheets, func(sh *grid.Sheet) bool { return len(sh.Formulas(lots)) > 0 })) {
			wb, err = ReadBytes(o.data)
		}
		if err != nil {
			return nil, err
		}
		o.wb = wb
		booksRead.keep(o.data, wb)
	}
	return o.wb, nil
}

// booksRead holds the workbooks last read for their charts: what is said of
// an edit (ChartsSaid) reads the same two files as what settled them.
var booksRead lastBooks

type lastBooks struct {
	sync.Mutex
	last [3]struct {
		data []byte
		wb   *grid.Workbook
	}
}

func (l *lastBooks) of(data []byte) *grid.Workbook {
	l.Lock()
	defer l.Unlock()
	for _, b := range l.last {
		if len(data) > 0 && len(b.data) == len(data) && &b.data[0] == &data[0] {
			return b.wb
		}
	}
	return nil
}

// keep holds a workbook as the one data has. One that works out results as
// they are asked for changes when read, and is not shared.
func (l *lastBooks) keep(data []byte, wb *grid.Workbook) {
	if wb.Resolver != nil || len(data) == 0 {
		return
	}
	l.Lock()
	defer l.Unlock()
	copy(l.last[1:], l.last[:2])
	l.last[0].data, l.last[0].wb = data, wb
}

var chartRefEl = regexp.MustCompile(`<(?:\w+:)?f>([^<]*)</`)

// drawnCells are cells a chart reads, their sheet in small letters.
type drawnCells struct {
	sheet string
	r     grid.Range
}

func (p *pkg) readBy(charts []houseChart) (out []drawnCells) {
	for _, c := range charts {
		raw, _ := p.raw(c.part)
		var refs []string
		for _, g := range chartRefEl.FindAllSubmatch(raw, -1) {
			if ref := html.UnescapeString(string(g[1])); !slices.Contains(refs, ref) {
				refs = append(refs, ref)
			}
		}
		// The names of the values and of the categories say its unit and its language, and
		// its part need not name them (see headed, beside).
		all := slices.Clone(refs)
		for _, ref := range refs {
			if head := headOver(ref); head != "" {
				all = append(all, head)
			}
		}
		for _, ref := range refs {
			for _, head := range all {
				if _, n, ok := chartArea(head); ok && n.Rows() == 1 && n.Cols() == 1 {
					if name := beside(ref, head); name != "" && !slices.Contains(all, name) {
						all = append(all, name)
					}
				}
			}
		}
		for _, ref := range all {
			if sheet, r, ok := chartArea(ref); ok {
				out = append(out, drawnCells{strings.ToLower(sheet), r})
			}
		}
	}
	return out
}

// houseReads are the cells the charts in the house style read.
func (p *pkg) houseReads() []drawnCells { return p.readBy(p.houseCharts()) }

// reads tells down to which row of a sheet the charts draw, 0 for none of it.
func (o *openedCharts) reads() func(sheet string) int {
	last := map[string]int{}
	for _, d := range o.p.readBy(o.charts) {
		last[d.sheet] = max(last[d.sheet], d.r.R2)
	}
	return func(sheet string) int { return last[strings.ToLower(sheet)] }
}

// spec reads a chart whole: its spec, filled from the file's cells, and its
// part.
func (o *openedCharts) spec(c houseChart) (s ChartSpec, raw []byte, ok bool) {
	raw, err := o.p.raw(c.part)
	if err != nil {
		return s, nil, false
	}
	if s, ok = readHouse(raw, c, o.names); !ok {
		return s, raw, false
	}
	wb, err := o.book()
	if err != nil {
		return s, raw, false
	}
	s.dressAsDrawn(o.minor, o.accent)
	s.find(wb)
	s.ownWords(wb)
	return s, raw, s.fill(wb) == nil
}

// settleCharts brings the charts in the house style of a file an edit leaves
// up to it. before is the file it was, nil for a new one; added are the charts
// put in since, by number, each with the category that stands out in it; trail
// says where the edit put the rows.
func settleCharts(before, after []byte, added map[int]addedFocus, trail Trail) ([]byte, error) {
	return settleChartsOf(before, after, nil, nil, added, trail)
}

// settleChartsOf is settleCharts, with the workbooks of the two files, nil where they are
// to be read: of a package without the rows of its sheets they cannot be.
func settleChartsOf(before, after []byte, wasBook, nowBook *grid.Workbook, added map[int]addedFocus, trail Trail) ([]byte, error) {
	now, err := openCharts(after)
	if err != nil || len(now.charts) == 0 && len(now.names) == 0 {
		return after, err
	}
	if len(now.charts) == 0 {
		return nameCharts(after, nil)
	}
	was := &openedCharts{}
	if before != nil {
		if was, err = openCharts(before); err != nil {
			return nil, err
		}
	}
	was.wb, now.wb = wasBook, nowBook
	wb, err := now.book()
	if err != nil {
		return nil, err
	}
	top, uses := 0, map[int]int{}
	for _, c := range append(slices.Clone(now.charts), was.charts...) {
		top = max(top, c.id)
	}
	for _, c := range now.charts {
		uses[c.id]++
	}
	parts, set := map[string][]byte{}, map[string]string{}
	wasThere := func(c houseChart) int {
		return slices.IndexFunc(was.charts, func(o houseChart) bool { return o.id == c.id && strings.EqualFold(o.part, c.part) })
	}
	// Of two with one number, the chart put in by this edit gets another, or
	// the later one.
	slices.Reverse(now.charts)
	slices.SortStableFunc(now.charts, func(a, b houseChart) int { return min(wasThere(a), 0) - min(wasThere(b), 0) })
	for _, c := range now.charts {
		raw, err := now.p.raw(c.part)
		if err != nil {
			continue
		}
		s, ok := readHouse(raw, c, now.names)
		if !ok {
			continue
		}
		s.dressAsDrawn(now.minor, now.accent)
		// The same chart as it was, and what it was about then.
		var old *ChartSpec
		oldRaw := raw
		given, isNew := added[c.id]
		brought := !isNew && trail.brought(c.sheet)
		if i := wasThere(c); i >= 0 && !isNew {
			if o, b, ok := was.spec(was.charts[i]); ok {
				old, oldRaw = &o, b
			}
		}
		fresh := c // a copy of a chart is one of its own
		if c.id == 0 {
			top++
			fresh.id = top
		}
		if c.id > 0 && uses[c.id] > 1 {
			uses[c.id]--
			top++
			fresh.id = top
			d := strings.ToLower(c.drawing)
			if parts[d] == nil {
				if parts[d], err = now.p.raw(c.drawing); err != nil {
					return nil, err
				}
			}
			mark := houseMark.ReplaceAll(c.anchor, []byte(`name="`+houseName(top, s.FocusGiven)+`"`))
			parts[d] = bytes.Replace(parts[d], c.anchor, mark, 1)
		}
		if old != nil {
			s.Title, s.Subtitle = old.Title, old.Subtitle
			if old.head != s.head || old.sub != s.sub { // given words by this edit
				s.ownWords(wb)
			}
		} else {
			s.ownWords(wb)
		}
		s.dropGone()
		if len(s.Series) == 0 {
			continue // nothing left to draw: Excel shows it empty, and an edit says so
		}
		switch {
		case s.Focus != FocusCategory:
		case old != nil && old.Focus == FocusCategory:
			s.follow(old, wb, trail)
		case isNew && given.value != "":
			s.followAdded(given, wb, trail)
		case old == nil && !isNew && !brought && s.asIn(was, c.id, wb, trail):
		default:
			s.find(wb)
		}
		if s.fill(wb) != nil {
			continue
		}
		base := s
		if old != nil {
			base = *old
		}
		if base.lost != "" { // drawn with what stood out while it was there
			base.Focus, base.FocusAt, base.FocusValue = FocusCategory, max(base.point, 0), `""`
		}
		drawn, _ := chartXML(base, c.id)
		looks := func(b []byte) string {
			if base.lost == untold { // its colour is not there to compare
				return pointsLook.ReplaceAllString(ChartLook(b), "")
			}
			return ChartLook(b)
		}
		// The same as before, and with its names where its lines end: a row
		// deleted in Excel takes them away, and figures typed there leave them
		// one on the other.
		if old != nil && old.lost == "" && !s.unnamed && (c.id == 0 || fresh.id == c.id) && bytes.Equal(raw, oldRaw) && sameChart(*old, s) && labelled(raw) == labelled([]byte(drawn)) {
			continue
		}
		// One brought from another workbook keeps the look it had there, while it
		// shows the same.
		if (!brought || old != nil && !sameChart(*old, s)) && looks([]byte(drawn)) == looks(oldRaw) {
			part, focus := chartXML(s, fresh.id)
			focus.into(set, fresh.id)
			if part != string(raw) {
				parts[strings.ToLower(c.part)] = []byte(part)
			}
			continue
		}
		// Its own name, on its own sheet: a copy made in Excel reads the
		// original's.
		b := coverRef.ReplaceAllFunc(raw, func(m []byte) []byte {
			g := coverRef.FindSubmatch(m)
			ref := s.focusRef(fresh.id)
			if string(g[2]) == "follow" {
				ref = s.followRef(fresh.id)
			}
			return slices.Concat(g[1], xmlEscape(ref), g[3])
		})
		b = moveEnds(b, &base, &s)
		if s.Focus == FocusCategory && s.FocusValue != "" {
			focusFormulas(&s).into(set, fresh.id)
		} else if coverRef.Match(raw) { // nothing left to cover: the name stays, for the chart reads it
			none := "ROW(" + s.Series[0].Values + ")*0"
			focusNames{cover: none, follow: none}.into(set, fresh.id)
		}
		if !bytes.Equal(b, raw) {
			parts[strings.ToLower(c.part)] = b
		}
	}
	out := after
	if len(parts) > 0 {
		if out, err = now.p.repack(after, parts); err != nil {
			return nil, err
		}
	}
	if out, err = nameCharts(out, set); err == nil {
		booksRead.keep(out, wb) // no cell is another
	}
	return out, err
}

var pointsLook = regexp.MustCompile(`(?m)^points .*$`)

// asIn has a chart copied by this edit be about what the one it was copied
// from is: false where that does not tell. Where charts with one number differ
// (a sheet copied in Excel, and copied again), its own coloured point does.
func (s *ChartSpec) asIn(was *openedCharts, id int, wb *grid.Workbook, trail Trail) bool {
	var from *ChartSpec
	n := 0
	for _, c := range was.charts {
		if c.id != id || id == 0 {
			continue
		}
		o, _, ok := was.spec(c)
		if !ok || o.Focus != FocusCategory {
			continue
		}
		n++
		if at, ok := cellAt(s.Categories, 0); ok {
			if at, ok = trail.was(at); ok && placeOf(o.Categories, at) >= 0 {
				from, n = &o, 1
				break
			}
		}
		from = &o
	}
	if n != 1 {
		return false
	}
	s.follow(from, wb, trail)
	return true
}

// addedFocus is what stands out in a chart put in by an edit: its value, its
// cell then, and how far the edit had come.
type addedFocus struct {
	value string
	cell  trailCell
	after int
}

// followAdded finds that cell where the rest of the edit put it.
func (s *ChartSpec) followAdded(a addedFocus, wb *grid.Workbook, trail Trail) {
	cells, _ := cellsOf(wb, s.Categories)
	for i := range cells {
		at, ok := cellAt(s.Categories, i)
		if ok {
			at, ok = trail[min(a.after, len(trail)):].was(at)
		}
		if ok && at.row == a.cell.row && at.col == a.cell.col && strings.EqualFold(at.sheet, a.cell.sheet) {
			s.place(i)
			return
		}
	}
	s.FocusValue, s.point = a.value, -1
	s.find(wb)
}

// focusFormulas is what the hidden names of a chart hold, for the covers of what
// stands out (draw.cover). Both are nothing while the point with the colour is the
// one it was given for: its row is called so, is shown, and has as many shown before
// it as when the chart was drawn (SUBTOTAL counts the rows in sight, whether a
// filter hides the others or a hand). Else the first is all the values, over every
// bar in grey, and the second the value of the row called so, at the place it has
// among those shown, or nothing where it is out of sight. Of a pie the second is what comes before
// the slice, the slice, and what comes after. A copy of the sheet made in Excel goes
// on reading the original's names, and has no cover: nor any figure of another
// sheet's.
//
// Excel knows no function for a column out of sight, so where the values lie along
// a row only another name moves the colour.
//
// The second names the row up to five times, which a long name has no room for in a
// formula: the first alone is there then, and all are grey once the row is elsewhere.
// Where that has no room either the colour stays at its place, as Excel leaves it.
func focusFormulas(s *ChartSpec) focusNames {
	f := focusFollowing(s, true)
	if !fitsFormula(f.follow) {
		f = focusFollowing(s, false)
	}
	if !fitsFormula(f.cover) {
		none := "ROW(" + s.Series[0].Values + ")*0"
		return focusNames{cover: none, follow: none}
	}
	return f
}

// fitsFormula tells whether Excel takes a formula of this length: 8,192 characters.
func fitsFormula(f string) bool { return len(f) < 8192 || len(utf16.Encode([]rune(f))) < 8192 }

// focusFollowing is focusFormulas whatever their length; without follows the second is
// nothing.
func focusFollowing(s *ChartSpec, follows bool) focusNames {
	c, v, k := s.Categories, s.Series[0].Values, s.FocusAt+1
	at := func(ref string, n any) string { return fmt.Sprintf("INDEX(%s,%v)", ref, n) }
	right := []string{at(c, k) + "=" + s.FocusValue}
	place := fmt.Sprintf("MATCH(TRUE,INDEX(%s=%s,0),0)", c, s.FocusValue)
	data := s.Series[0].Data
	alike := 0
	if s.named(s.FocusText) == -2 && s.FocusAt < len(data) && isNum(data[s.FocusAt]) {
		// Others have its name: its figure tells it from them.
		figure := strconv.FormatFloat(data[s.FocusAt], 'g', -1, 64)
		right = append(right, at(v, k)+"="+figure)
		place = fmt.Sprintf("MATCH(1,INDEX((%s=%s)*(%s=%s),0),0)", c, s.FocusValue, v, figure)
		for i, d := range data {
			if d == data[s.FocusAt] && i < len(s.CategoryText) && strings.EqualFold(s.CategoryText[i], s.FocusText) {
				alike++
			}
		}
	}
	line, along := "ROW", false
	if _, r, ok := chartArea(v); ok && r.R1 == r.R2 && r.C1 != r.C2 {
		line, along = "COLUMN", true
	}
	none := fmt.Sprintf("%s(%s)*0", line, v)
	follow := none
	if tally := s.tally; !along && tally != "" {
		shown := func(ref string) string { return "SUBTOTAL(103," + ref + ")" }
		// As many as are shown: one more, and the chart keeps an empty place for it.
		each := fmt.Sprintf("ROW(%s:INDEX(%s,MAX(1,%s)))", at(v, 1), v, shown(tally))
		none = each + "*0"
		is, n := 0, 0
		for i := range s.FocusAt + 1 {
			if s.hidden == nil || !s.hidden[i] {
				n++
				if i == s.FocusAt {
					is = 1
				}
			}
		}
		right = append(right, fmt.Sprintf("%s=%d", shown(at(tally, k)), is), fmt.Sprintf("%s=%d", shown(at(tally, 1)+":"+at(tally, k)), n))
		if s.Type == "column" && s.TimeUnit != "" && s.order() != nil {
			// The colour is counted by date there, and rows hidden after it move it too.
			sum := 0.0
			for i, d := range s.CategoryData {
				if isNum(d) && (s.hidden == nil || !s.hidden[i]) {
					sum += d
				}
			}
			right = append(right, fmt.Sprintf("SUBTOTAL(109,%s)=%s", c, numText(sum)))
		}
		before := shown(at(tally, 1)+":"+at(tally, place)) + "*" + shown(at(tally, place))
		follow = fmt.Sprintf("IF(%s-MIN(ROW(%s))+1=%s,%s,0)", each, v, before, at(v, place))
		if s.Type == "pie" {
			own, upTo := "SUBTOTAL(109,"+at(v, place)+")", "SUBTOTAL(109,"+at(v, 1)+":"+at(v, place)+")"
			follow = fmt.Sprintf("CHOOSE({1,2,3},%[1]s-%[2]s,%[2]s,SUBTOTAL(109,%[3]s)-%[1]s)", upTo, own, v)
		}
		if !follows || alike > 1 || s.Type == "pie" && s.sums { // nothing tells which, or how large
			follow = none
		}
	}
	is := right[0]
	if len(right) > 1 {
		is = "AND(" + strings.Join(right, ",") + ")"
	}
	f := focusNames{cover: fmt.Sprintf("IF(%s,%s,%s)", is, none, v), follow: none, sure: follow != none}
	switch {
	case s.Type == "pie":
		// Excel writes the names of slices of no size too, so there is no nothing to
		// draw: the grey slices always lie over the pie, and the one in colour over
		// them. The condition says which that is, to who reads the chart (readHouse).
		point := fmt.Sprintf("ROW(%s)*0", at(v, 1)) // one: the name belongs to the second
		if along {
			point = "0"
		}
		f.cover, f.follow = fmt.Sprintf("IF(%s,%s,%s)", is, point, v), point
		if f.sure {
			f.cover = fmt.Sprintf("IF(%s,%s,%s)", is, v, v)
			f.follow = fmt.Sprintf("IFERROR(IF(%s=1,%s,%s),%s)", "SUBTOTAL(103,"+at(s.tally, place)+")", follow, point, point)
		}
	case f.sure:
		f.follow = fmt.Sprintf("IF(%s,%s,IFERROR(%s,0))", is, none, follow)
	}
	return f
}

// dropGone leaves out the series whose cells were deleted.
func (s *ChartSpec) dropGone() {
	for i := len(s.Series) - 1; i >= 0; i-- {
		if strings.Contains(s.Series[i].Values, "#REF!") {
			s.drop(i)
		}
	}
}

// drop leaves a series out, and with it what it was to the others.
func (s *ChartSpec) drop(i int) {
	s.Series = slices.Delete(slices.Clone(s.Series), i, i+1)
	if s.Focus == FocusSeries {
		switch {
		case s.FocusSeries == i:
			s.Focus, s.FocusSeries = FocusNone, 0
		case s.FocusSeries > i:
			s.FocusSeries--
		}
	}
	if len(s.Series) == 1 && s.Focus == FocusSeries {
		s.Focus, s.FocusSeries = FocusNone, 0
	}
	s.Against, s.Rate = 0, 0
}

// follow has the same row stand out as in the chart before the edit.
func (s *ChartSpec) follow(old *ChartSpec, wb *grid.Workbook, trail Trail) {
	s.Focus = FocusNone
	if s.fill(wb) != nil {
		return
	}
	from := matchRows(old, s, trail)
	if at := slices.Index(from, old.FocusAt); at >= 0 && s.CategoryText[at] != "" {
		s.place(at)
		return
	}
	s.lost, s.twins = old.FocusText, twins(old, s, from, old.FocusAt)
}

// sameChart tells whether two filled specs draw the same.
func sameChart(a, b ChartSpec) bool {
	key := func(s ChartSpec) string { // NaN is not equal to itself
		s.lang = nil
		return fmt.Sprintf("%#v", s)
	}
	return reflect.DeepEqual(len(a.Series), len(b.Series)) && key(a) == key(b)
}

// moveEnds moves the names at the ends of lines, in a chart someone has given
// a look of their own, to where the lines end now.
func moveEnds(b []byte, before, after *ChartSpec) []byte {
	old, now := before.seen().inOrder(), after.seen().inOrder()
	if now.Focus == FocusCategory && now.FocusAt < 0 { // out of sight, and so its colour
		now.FocusAt = asidePoint + after.FocusAt
	}
	idx := regexp.MustCompile(`(<(?:\w+:)?dLbl>\s*<(?:\w+:)?idx val=")(\d+)(")`)
	return serEl.ReplaceAllFunc(b, func(ser []byte) []byte {
		// The colour, from the point it has in the file to its row's.
		mine := after.point >= 0 && refIn(serVal.Find(ser)) == now.Series[0].Values
		from, to := strconv.Itoa(after.point), strconv.Itoa(now.FocusAt)
		switch {
		case mine && now.Focus == FocusCategory && from != to:
			ser = pointIdx.ReplaceAllFunc(ser, func(m []byte) []byte {
				g := pointIdx.FindSubmatch(m)
				switch string(g[2]) {
				case from:
					return slices.Concat(g[1], []byte(to), g[3])
				case to:
					return slices.Concat(g[1], []byte(from), g[3])
				}
				return m
			})
		case mine && now.Focus == FocusNone && now.lost != "": // what had it is gone
			plain := fillEl.Find(ser)
			ser = pointEl.ReplaceAllFunc(ser, func(m []byte) []byte {
				if g := pointIdx.FindSubmatch(m); g == nil || string(g[2]) != from || plain == nil {
					return m
				}
				at := fillEl.FindIndex(m)
				if at == nil {
					return m
				}
				return slices.Concat(m[:at[0]], plain, m[at[1]:])
			})
		}
		found := idx.FindAllSubmatch(ser, -1)
		if len(found) == 1 && pointIdx.Match(ser) { // the figure of the bar that stands out
			if mine && string(found[0][2]) == from && now.Focus == FocusCategory {
				return idx.ReplaceAll(ser, []byte("${1}"+to+"${3}"))
			}
			return ser
		}
		if len(found) != 1 {
			return ser
		}
		vals := serVal.Find(ser)
		for i, sr := range now.Series {
			if refIn(vals) != sr.Values || i >= len(old.Series) {
				continue
			}
			if string(found[0][2]) == strconv.Itoa(lastOf(old.Series[i].Data)) {
				return idx.ReplaceAll(ser, []byte("${1}"+strconv.Itoa(lastOf(sr.Data))+"${3}"))
			}
		}
		return ser
	})
}

// nameCharts has a workbook hold the hidden names its charts read, and none
// besides: set are those made or changed.
func nameCharts(data []byte, set map[string]string) ([]byte, error) {
	p, _, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	wbPart, _, _, err := p.workbookParts()
	if err != nil {
		return nil, err
	}
	wb, err := p.raw(wbPart)
	if err != nil {
		return nil, err
	}
	had := chartNames(wb)
	if len(had) == 0 && len(set) == 0 {
		return data, nil
	}
	// The names read, and the sheet each is read on.
	read := regexp.MustCompile(`<(?:\w+:)?f>([^<]*)!(` + regexp.QuoteMeta(recordPrefix) + `chart\d+\.(?:focus|follow))</`)
	want := map[string]string{}
	shown := p.chartsShown()
	for name := range p.files {
		if !shown[strings.ToLower(name)] {
			continue // a sheet deleted leaves its charts' parts in the file
		}
		b, err := p.raw(name)
		if err != nil {
			return nil, err
		}
		for _, g := range read.FindAllSubmatch(b, -1) {
			want[string(g[2])] = strings.ReplaceAll(strings.Trim(html.UnescapeString(string(g[1])), "'"), "''", "'")
		}
	}
	sheets := map[string]int{}
	for i, tag := range sheetTag.FindAll(wb, -1) {
		n, _ := tagAttr(tag, "name")
		sheets[strings.ToLower(html.UnescapeString(n))] = i
	}
	out := chartNameEl.ReplaceAll(wb, nil)
	pre := ""
	if g := namesAfter.FindSubmatch(wb); g != nil {
		pre = string(g[1])
	}
	names := make([]string, 0, len(want))
	for n := range want {
		names = append(names, n)
	}
	slices.Sort(names)
	var add strings.Builder
	for _, n := range names {
		f := set[n]
		if f == "" {
			f = had[nameKey(want[n], n)]
		}
		at, ok := sheets[strings.ToLower(want[n])]
		if f == "" || !ok {
			continue
		}
		fmt.Fprintf(&add, `<%sdefinedName name="%s" localSheetId="%d" hidden="1">%s</%sdefinedName>`, pre, n, at, xmlEscape(f), pre)
	}
	if add.Len() > 0 {
		// openpyxl leaves an empty list; two of them, and Excel does not open the file.
		out = namesEmpty.ReplaceAll(out, nil)
		if at := namesClosed.FindIndex(out); at != nil {
			out = slices.Concat(out[:at[0]], []byte(add.String()), out[at[0]:])
		} else if all := namesAfter.FindAllIndex(out, -1); all != nil {
			at := all[len(all)-1][1]
			out = slices.Concat(out[:at], []byte("<"+pre+"definedNames>"+add.String()+"</"+pre+"definedNames>"), out[at:])
		}
	}
	out = namesEmpty.ReplaceAll(out, nil)
	if bytes.Equal(out, wb) {
		return data, nil
	}
	parts := map[string][]byte{strings.ToLower(wbPart): out}
	if st := p.stamped(); st != nil {
		if err := p.restamp(parts, st.unsure); err != nil {
			return nil, err
		}
	}
	return p.repack(data, parts)
}
