package xlsx

import (
	"regexp"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"github.com/eemax/sheets/internal/grid"
)

// A table made a range again keeps its look: Excel writes what the table's
// style showed into the cells, under what each cell has of its own. These are
// the 60 styles Excel comes with, as desktop Excel wrote them
// (testdata/table-looks.txt): 18 patterns, most of them once for each of the
// theme's six accents.

// themed is a colour of the theme: "1" a text or background colour by number,
// "A" the style's accent, "B" the one after it, with a tint in hundredths
// after it ("A+80").
type themed string

// line is a border: its style, as excelize numbers them, and its colour.
type line struct {
	style int
	color themed
}

const (
	thin   = 1
	medium = 2
	thick  = 5
	double = 6
)

// tablePattern is how a table's style looks: fonts, fills and borders by the
// row, an empty one meaning none.
type tablePattern struct {
	headFont, headFill, font, fill, stripe, totalFont, totalFill themed
	headPlain, totalPlain                                        bool // not bold
	// The top borders of the header, the first row under it, the others and
	// the total row; the bottom one of the last row; and the sides.
	head, first, row, total, bottom, left, inner, right line
	// lined: the rows' borders are the stripes', and go with them.
	lined bool
	// A first or last column that stands out: bold, and these where given;
	// under the header and, with emphTotal, in the total row too.
	emphFont, emphFill themed
	emphTotal          bool
	// noEmph: Excel does more to such a column than is written here.
	noEmph bool
}

// boxed gives a pattern the same thin line all around, and between the rows.
func boxed(c themed, p tablePattern) tablePattern {
	l := line{thin, c}
	p.head, p.first, p.row, p.bottom, p.left, p.right = l, l, l, l, l, l
	return p
}

var tablePatterns = map[string]tablePattern{
	"Light1": {headFont: "1", font: "1", stripe: "0-15", totalFont: "1",
		head: line{thin, "1"}, first: line{thin, "1"}, total: line{thin, "1"}, bottom: line{thin, "1"}},
	"Light2": {headFont: "A-25", font: "A-25", stripe: "A+80", totalFont: "A-25",
		head: line{thin, "A"}, first: line{thin, "A"}, total: line{thin, "A"}, bottom: line{thin, "A"}},
	"Light8":  boxed("1", tablePattern{headFont: "0", headFill: "1", font: "1", totalFont: "1", total: line{double, "1"}, lined: true}),
	"Light9":  boxed("A", tablePattern{headFont: "0", headFill: "A", font: "1", totalFont: "1", total: line{double, "A"}, lined: true}),
	"Light15": gridded("1", tablePattern{headFont: "1", font: "1", stripe: "0-15", totalFont: "1", first: line{medium, "1"}, total: line{double, "1"}}),
	"Light16": gridded("A", tablePattern{headFont: "1", font: "1", stripe: "A+80", totalFont: "1", first: line{medium, "A"}, total: line{double, "A"}}),
	"Medium1": boxed("1", tablePattern{headFont: "0", headFill: "1", font: "1", stripe: "0-15", totalFont: "1", total: line{double, "1"}}),
	"Medium2": boxed("A+40", tablePattern{headFont: "0", headFill: "A", font: "1", stripe: "A+80", totalFont: "1", total: line{double, "A"}}),
	"Medium8": {headFont: "0", headFill: "1", font: "1", fill: "0-15", stripe: "0-35", totalFont: "0", totalFill: "1",
		first: line{thick, "0"}, row: line{thin, "0"}, total: line{thick, "0"}, inner: line{thin, "0"}, emphFont: "0", emphFill: "1"},
	"Medium9": {headFont: "0", headFill: "A", font: "1", fill: "A+80", stripe: "A+60", totalFont: "0", totalFill: "A",
		first: line{thick, "0"}, row: line{thin, "0"}, total: line{thick, "0"}, inner: line{thin, "0"}, emphFont: "0", emphFill: "A"},
	"Medium15": gridded("1", tablePattern{headFont: "0", headFill: "1", font: "1", stripe: "0-15", totalFont: "1", totalPlain: true,
		head: line{medium, "1"}, first: line{medium, "1"}, total: line{double, "1"}, bottom: line{medium, "1"}, emphFont: "0", emphFill: "1", emphTotal: true}),
	"Medium16": {headFont: "0", headFill: "A", font: "1", stripe: "0-15", totalFont: "1", totalPlain: true,
		head: line{medium, "1"}, first: line{medium, "1"}, total: line{double, "1"}, bottom: line{medium, "1"}, emphFont: "0", emphFill: "A", emphTotal: true},
	"Medium22": gridded("1", tablePattern{headFont: "1", headFill: "0-15", font: "1", fill: "0-15", stripe: "0-35", totalFont: "1", totalFill: "0-15", total: line{medium, "1"}}),
	"Medium23": gridded("A+40", tablePattern{headFont: "1", headFill: "A+80", font: "1", fill: "A+80", stripe: "A+60", totalFont: "1", totalFill: "A+80", total: line{medium, "A"}}),
	"Dark1": {headFont: "0", headFill: "1", font: "0", fill: "1+45", stripe: "1+25", totalFont: "0", totalFill: "1+15",
		first: line{medium, "0"}, total: line{medium, "0"}, noEmph: true},
	"Dark2": {headFont: "0", headFill: "1", font: "0", fill: "A", stripe: "A-25", totalFont: "0", totalFill: "A-50",
		first: line{medium, "0"}, total: line{medium, "0"}, noEmph: true},
	"Dark8": {headFont: "0", headFill: "1", headPlain: true, font: "1", fill: "0-15", stripe: "0-35", totalFont: "1", totalFill: "0-15",
		total: line{double, "1"}, noEmph: true},
	"Dark9": {headFont: "0", headFill: "B", headPlain: true, font: "1", fill: "A+80", stripe: "A+60", totalFont: "1", totalFill: "A+80",
		total: line{double, "1"}, noEmph: true},
}

// gridded gives a pattern the same thin line around every cell, but where it
// says another.
func gridded(c themed, p tablePattern) tablePattern {
	l := line{thin, c}
	for _, at := range []*line{&p.head, &p.first, &p.row, &p.bottom, &p.left, &p.inner, &p.right} {
		if at.style == 0 {
			*at = l
		}
	}
	return p
}

var builtinStyle = regexp.MustCompile(`^TableStyle(Light|Medium|Dark)(\d+)$`)

// patternOf finds the pattern of a style Excel comes with, and its accent
// (1 to 6).
func patternOf(style string) (p tablePattern, accent int, ok bool) {
	g := builtinStyle.FindStringSubmatch(style)
	if g == nil {
		return p, 0, false
	}
	n, _ := strconv.Atoi(g[2])
	most := map[string]int{"Light": 21, "Medium": 28, "Dark": 11}[g[1]]
	if n < 1 || n > most {
		return p, 0, false
	}
	base := (n-1)/7*7 + 1
	accent = (n - 1) % 7
	if g[1] == "Dark" && n > 8 {
		accent = (n-9)*2 + 1 // two accents each
	}
	if accent > 0 {
		base++
	}
	p, ok = tablePatterns[g[1]+strconv.Itoa(base)]
	return p, accent, ok
}

// tints are the tints Excel writes, by hundredths.
var tints = map[string]float64{"": 0, "-15": -0.14999847407452621, "-25": -0.249977111117893, "-35": -0.34998626667073579, "-50": -0.499984740745262,
	"+15": 0.14999847407452621, "+25": 0.249977111117893, "+40": 0.39997558519241921, "+45": 0.44999542222357858, "+60": 0.59999389629810485, "+80": 0.79998168889431442}

func (c themed) theme(accent int) (int, float64) {
	n := int(c[0] - '0')
	switch c[0] {
	case 'A':
		n = 3 + accent
	case 'B':
		n = 4 + accent
	}
	return n, tints[string(c[1:])]
}

// tableBake writes a table's look into cells.
type tableBake struct {
	e      *Editor
	accent int
	styles map[int]*excelize.Style
	made   map[bakeKey]int
	base   *excelize.Font // the workbook's own font
}

// cellBake is what a table's style gives one cell.
type cellBake struct {
	font, fill               themed
	bold                     bool
	left, right, top, bottom line
}

// tableLaid is a pattern laid over a table.
type tableLaid struct {
	pattern              tablePattern
	ref                  grid.Range
	headers, totals      int
	stripes, first, last bool // banded rows; a first or last column that stands out
}

// at is what the pattern gives a cell of the table.
func (t *tableLaid) at(row, col int) cellBake {
	p, r := &t.pattern, t.ref
	l := cellBake{font: p.font, fill: p.fill, top: p.row}
	data := row - r.R1 - t.headers // from 0
	total := t.totals > 0 && row == r.R2
	switch {
	case data < 0:
		l = cellBake{font: p.headFont, fill: p.headFill, bold: !p.headPlain, top: p.head}
	case total:
		l = cellBake{font: p.totalFont, fill: p.totalFill, bold: !p.totalPlain, top: p.total}
	default:
		if data == 0 {
			l.top = p.first
		}
		if !t.stripes && p.lined {
			l.top = line{}
		}
		if t.stripes && data%2 == 0 && p.stripe != "" {
			l.fill = p.stripe
		}
	}
	if row == r.R2 {
		l.bottom = p.bottom
	}
	l.left = p.inner
	if col == r.C1 {
		l.left = p.left
	}
	if col == r.C2 {
		l.right = p.right
	}
	if data >= 0 && (col == r.C1 && t.first || col == r.C2 && t.last) && (!total || p.emphTotal) {
		l.bold = true
		if p.emphFont != "" {
			l.font, l.fill = p.emphFont, p.emphFill
		}
	}
	return l
}

type bakeKey struct {
	style int
	look  cellBake
}

func (b *tableBake) rgb(c themed) string {
	n, tint := c.theme(b.accent)
	return strings.TrimPrefix(excelize.ThemeColor(b.e.f.beside().GetBaseColor("", 0, &n), tint), "FF")
}

func (b *tableBake) styleOf(sheet string, row, col int) (int, *excelize.Style, error) {
	id, err := b.e.f.GetCellStyle(sheet, grid.CellName(row, col))
	if err != nil {
		return 0, nil, err
	}
	if s, ok := b.styles[id]; ok {
		return id, s, nil
	}
	s, err := CellStyle(b.e.f.beside(), id)
	if err == nil {
		b.styles[id] = s
	}
	return id, s, err
}

func ownBorder(s *excelize.Style, side string) bool {
	for _, x := range s.Border {
		if x.Type == side && x.Style > 0 {
			return true
		}
	}
	return false
}

// ownColor tells whether a font has a colour that is not the workbook's own.
func (b *tableBake) ownColor(f *excelize.Font) bool {
	if f == nil {
		return false
	}
	same := func(x, y *int) bool { return x == nil && y == nil || x != nil && y != nil && *x == *y }
	return f.Color != b.base.Color || !same(f.ColorTheme, b.base.ColorTheme) || f.ColorTint != b.base.ColorTint || f.ColorIndexed != b.base.ColorIndexed
}

// laid gives the format of a cell with the table's look under its own.
func (b *tableBake) laid(id int, l cellBake) (int, error) {
	key := bakeKey{id, l}
	if made, ok := b.made[key]; ok {
		return made, nil
	}
	s, err := CellStyle(b.e.f.beside(), id) // a copy to change
	if err != nil {
		return 0, err
	}
	if s.Font == nil {
		font := *b.base
		s.Font = &font
	}
	if n, tint := l.font.theme(b.accent); !b.ownColor(s.Font) {
		s.Font.Color, s.Font.ColorIndexed, s.Font.ColorTheme, s.Font.ColorTint = "", 0, &n, tint
	}
	s.Font.Bold = s.Font.Bold || l.bold
	if l.fill != "" && !filled(s) {
		s.Fill = excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{b.rgb(l.fill)}}
	}
	normalizeFill(s)
	for _, x := range []struct {
		side string
		line line
	}{{"left", l.left}, {"right", l.right}, {"top", l.top}, {"bottom", l.bottom}} {
		if x.line.style > 0 && !ownBorder(s, x.side) {
			s.Border = append(s.Border, excelize.Border{Type: x.side, Color: b.rgb(x.line.color), Style: x.line.style})
		}
	}
	made, err := b.e.f.NewStyle(s)
	if err == nil {
		b.made[key] = made
	}
	return made, err
}

func filled(s *excelize.Style) bool {
	return s.Fill.Type == "gradient" || s.Fill.Type == "pattern" && s.Fill.Pattern > 0
}

// bakeLook writes the look a table's style gives into its cells, as Excel
// does when the table is made a range. It says what it could not write.
func (e *Editor) bakeLook(t tableNow) (note string, err error) {
	_, note, err = e.bakeRows(t, t.ref.R1, t.ref.R2)
	return note, err
}

// TableLooks gives the workbook with the looks of a sheet's table styles
// written into the cells of rows r1..r2, for a picture of it: to look at, never
// to save. It names the tables whose style it does not know.
func TableLooks(data []byte, sheet string, r1, r2 int) (f *excelize.File, left []string, err error) {
	e, err := OpenEditorData("book.xlsx", data)
	if err != nil {
		return nil, nil, err
	}
	for _, t := range e.tablesOn(sheet) {
		if t.ref.R2 < r1 || t.ref.R1 > r2 {
			continue
		}
		ok, _, err := e.bakeRows(t, r1, r2)
		if err != nil {
			return nil, nil, err
		}
		if !ok {
			left = append(left, t.name)
		}
	}
	return e.f.beside(), left, nil
}

// bakeRows is bakeLook for the rows of r1..r2 the table has. done is false
// where sheets does not know the style.
func (e *Editor) bakeRows(t tableNow, r1, r2 int) (done bool, note string, err error) {
	style := tableStyleName(t.xml)
	if style == "" {
		return true, "", nil
	}
	info := styleInfoEl.Find(t.xml)
	on := func(name string) bool { return truthy(tagText(info, " "+name)) }
	p, accent, ok := patternOf(style)
	emph := on("showFirstColumn") || on("showLastColumn")
	if !ok || t.headers == 0 || on("showColumnStripes") || emph && p.noEmph {
		return false, "its look (" + style + ") went with it, which Excel leaves in the cells (sheets fmt or style gives them one)", nil
	}
	b := &tableBake{e: e, accent: accent, styles: map[int]*excelize.Style{}, made: map[bakeKey]int{}}
	normal, err := CellStyle(e.f.beside(), 0)
	if err != nil {
		return false, "", err
	}
	b.base = normal.Font
	if b.base == nil {
		b.base = &excelize.Font{}
	}
	r := t.ref
	// Every format is worked out before any is written: a border of a cell
	// beside is seen as it was.
	type run struct{ row, c1, c2, id int }
	var runs []run
	laid := tableLaid{pattern: p, ref: r, headers: t.headers, totals: t.totals, stripes: on("showRowStripes"), first: on("showFirstColumn"), last: on("showLastColumn")}
	for row := max(r.R1, r1); row <= min(r.R2, r2); row++ {
		for col := r.C1; col <= r.C2; col++ {
			c := laid.at(row, col)
			// A border the cell beside has of its own stands in for the table's.
			for _, x := range []struct {
				at       *line
				row, col int
				side     string
			}{{&c.top, row - 1, col, "bottom"}, {&c.bottom, row + 1, col, "top"}, {&c.left, row, col - 1, "right"}, {&c.right, row, col + 1, "left"}} {
				if x.at.style == 0 || x.row < 1 || x.col < 1 || x.row > excelize.TotalRows || x.col > excelize.MaxColumns {
					continue
				}
				_, s, err := b.styleOf(t.sheet, x.row, x.col)
				if err != nil {
					return false, "", err
				}
				if ownBorder(s, x.side) {
					*x.at = line{}
				}
			}
			id, _, err := b.styleOf(t.sheet, row, col)
			if err != nil {
				return false, "", err
			}
			if id, err = b.laid(id, c); err != nil {
				return false, "", err
			}
			if k := len(runs) - 1; k >= 0 && runs[k].row == row && runs[k].id == id {
				runs[k].c2 = col
			} else {
				runs = append(runs, run{row, col, col, id})
			}
		}
	}
	for _, x := range runs {
		if err := e.f.SetCellStyle(t.sheet, grid.CellName(x.row, x.c1), grid.CellName(x.row, x.c2), x.id); err != nil {
			return false, "", err
		}
	}
	return true, "its look (" + style + ") is its cells' own now", nil
}
