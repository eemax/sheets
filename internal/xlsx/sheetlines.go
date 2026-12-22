package xlsx

import (
	"bytes"
	"html"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// A saved sheet read a line at a time: what stands next to a few new cells is
// a few rows, on a sheet of any size.

type lineCell struct {
	style   int
	kind    grid.Kind
	text    string // of a text cell, and the formula's result as text
	num     float64
	formula string // "=" for one shared with another cell
	shared  string // which, and the cell that has it knows too
}

func (c lineCell) blank() bool { return c.kind == grid.Empty && c.formula == "" }

// vertical tells whether a formula adds up cells above or beside it over
// more than one line: a total's.
func (c lineCell) sums(cols bool) bool {
	u := strings.ToUpper(c.formula)
	if !strings.Contains(u, "SUM(") && !strings.Contains(u, "SUBTOTAL(") && !strings.Contains(u, "AVERAGE(") {
		return false
	}
	for _, r := range formula.Refs(c.formula) {
		if r.Sheet == "" && (cols && r.Range.Cols() > 1 && r.Range.Rows() == 1 || !cols && r.Range.Rows() > 1 && r.Range.Cols() == 1) {
			return true
		}
	}
	return false
}

// formulaAt is a cell's formula written out; "" where that is not known.
func (s *sheetLines) formulaAt(row, col int) string {
	c := s.cell(row, col)
	if c.formula != "=" {
		return c.formula
	}
	for back := 1; back < 200; back++ {
		for _, at := range [][2]int{{row, col - back}, {row - back, col}} {
			if m := s.cell(at[0], at[1]); at[0] > 0 && at[1] > 0 && m.formula != "=" && m.formula != "" && m.shared == c.shared {
				return formula.Shift(m.formula, row-at[0], col-at[1])
			}
		}
	}
	return ""
}

type lineRow struct {
	style int
	cells map[int]lineCell
	last  int
}

type sheetLines struct {
	name  string
	head  []byte // the part up to its cells
	b     []byte // its cells
	cols  []colLook
	tail  []byte // what follows the cells
	rows  map[int]*lineRow
	final int // the last row there is

	// cross says where a cell stood, for a sheet of the file before read by
	// places of the one now.
	cross func(row, col int) (int, int, bool)

	merges     []grid.Range
	mergesRead bool
	book       *linesBook
}

// linesBook is a saved workbook read so.
type linesBook struct {
	p      *pkg
	parts  map[string]string
	x      *xfs
	sheets map[string]*sheetLines
	sst    []string
	sstOK  bool
	close  func()
}

func readLines(data []byte) (*linesBook, error) {
	p, parts, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	sb, err := p.styleBook()
	if err != nil {
		return nil, err
	}
	return &linesBook{p: p, parts: parts, x: sb.x, sheets: map[string]*sheetLines{}, close: sb.close}, nil
}

func (l *linesBook) sheet(name string) *sheetLines {
	k := strings.ToLower(name)
	if s, ok := l.sheets[k]; ok {
		return s
	}
	l.sheets[k] = nil
	for n, part := range l.parts {
		if !strings.EqualFold(n, name) {
			continue
		}
		b, err := l.p.readSized(part)
		if err != nil {
			return nil
		}
		at := bytes.Index(b, []byte("<sheetData"))
		end := bytes.LastIndex(b, []byte("</sheetData>"))
		if at < 0 || end < 0 {
			return nil // empty, or written with a prefix
		}
		s := &sheetLines{name: n, head: b[:at], b: b[at:end], tail: b[end:], rows: map[int]*lineRow{}, book: l}
		for _, m := range colEl.FindAll(b[:at], -1) {
			s.cols = append(s.cols, colLook{tagNumber(m, " min"), tagNumber(m, " max"), tagNumber(m, " style")})
		}
		if i := bytes.LastIndex(s.b, []byte("<row ")); i >= 0 {
			s.final = tagNumber(s.b[i:i+max(0, bytes.IndexByte(s.b[i:], '>'))+1], " r")
		}
		l.sheets[k] = s
		return s
	}
	return nil
}

// merged are the sheet's merged cells.
func (s *sheetLines) merged() []grid.Range {
	if !s.mergesRead {
		s.mergesRead = true
		for _, m := range mergeCellEl.FindAll(s.tail, -1) {
			s.merges = append(s.merges, sqrefRanges(tagText(m, " ref"))...)
		}
	}
	return s.merges
}

func (l *linesBook) strings() []string {
	if !l.sstOK {
		l.sstOK = true
		for name := range l.p.files {
			if strings.HasSuffix(name, "/sharedstrings.xml") {
				l.sst, _ = l.p.sharedStrings(name)
			}
		}
	}
	return l.sst
}

var lineFormula = regexp.MustCompile(`(?s)<f\b([^>]*?)(?:/>|>(.*?)</f>)`)
var lineValue = regexp.MustCompile(`(?s)<v[^>]*>(.*?)</v>`)
var lineText = regexp.MustCompile(`(?s)<t(?:\s[^>]*)?>(.*?)</t>`)

// find gives where a row begins, by halving the part: its rows are in order.
// -1 for none.
func (s *sheetLines) find(n int) int {
	if n > s.final && s.final > 0 {
		return -1
	}
	number := func(at int) int {
		return tagNumber(s.b[at:at+max(0, bytes.IndexByte(s.b[at:], '>'))+1], " r")
	}
	lo, hi := 0, len(s.b)
	for hi-lo > 1<<14 {
		mid := (lo + hi) / 2
		i := bytes.Index(s.b[mid:hi], []byte("<row "))
		if i < 0 {
			hi = mid
		} else if at := mid + i; number(at) <= n {
			lo = at
		} else {
			hi = at
		}
	}
	hi = min(len(s.b), hi+len("<row ")) // it may begin just before
	for at := lo; ; at++ {
		i := bytes.Index(s.b[at:hi], []byte("<row "))
		if i < 0 {
			return -1
		}
		if at += i; number(at) == n {
			return at
		}
	}
}

// line reads a row; an empty one where there is none.
func (s *sheetLines) line(n int) *lineRow {
	if s == nil || n < 1 {
		return &lineRow{}
	}
	if r, ok := s.rows[n]; ok {
		return r
	}
	r := &lineRow{}
	s.rows[n] = r
	i := s.find(n)
	if i < 0 {
		return r
	}
	end := i + bytes.IndexByte(s.b[i:], '>')
	tag := s.b[i : end+1]
	if v := tagText(tag, " customFormat"); v == "1" || v == "true" {
		r.style = tagNumber(tag, " s")
	}
	if s.b[end-1] == '/' {
		return r
	}
	stop := bytes.Index(s.b[end:], []byte("</row>"))
	if stop < 0 {
		return r
	}
	body := s.b[end+1 : end+stop]
	r.cells = map[int]lineCell{}
	col := 0
	for {
		k := bytes.Index(body, []byte("<c"))
		if k < 0 {
			return r
		}
		body = body[k:]
		e := bytes.IndexByte(body, '>')
		if e < 0 {
			return r
		}
		tag := body[:e+1]
		col++
		if _, c, ok := grid.ParseCell(tagText(tag, " r")); ok {
			col = c
		}
		c := lineCell{style: tagNumber(tag, " s")}
		body = body[e+1:]
		if tag[len(tag)-2] != '/' {
			j := bytes.Index(body, []byte("</c>"))
			if j < 0 {
				return r
			}
			s.content(&c, tagText(tag, " t"), body[:j])
			body = body[j+4:]
		}
		r.cells[col] = c
		r.last = max(r.last, col)
	}
}

func (s *sheetLines) content(c *lineCell, typ string, b []byte) {
	if g := lineFormula.FindSubmatch(b); g != nil {
		c.shared = attrsOf("<f " + string(g[1]) + ">")["si"]
		if c.formula = html.UnescapeString(string(g[2])); c.formula == "" {
			c.formula = "="
		}
	}
	v := ""
	if g := lineValue.FindSubmatch(b); g != nil {
		v = html.UnescapeString(string(g[1]))
	}
	switch typ {
	case "s":
		if n, err := strconv.Atoi(v); err == nil && n < len(s.book.strings()) {
			c.text = s.book.strings()[n]
		}
		c.kind = grid.Text
	case "str":
		c.text, c.kind = v, grid.Text
	case "inlineStr":
		for _, g := range lineText.FindAllSubmatch(b, -1) {
			c.text += html.UnescapeString(string(g[1]))
		}
		c.kind = grid.Text
	case "b":
		c.kind = grid.Bool
	case "e":
		c.kind = grid.Error
	default:
		if f, err := strconv.ParseFloat(v, 64); err == nil {
			c.kind, c.num = grid.Number, f
		}
	}
	if c.kind == grid.Text && c.text == "" && c.formula == "" {
		c.kind = grid.Empty
	}
}

// cell is a cell with the style it shows.
func (s *sheetLines) cell(row, col int) lineCell {
	if s != nil && s.cross != nil {
		var ok bool
		if row, col, ok = s.cross(row, col); !ok {
			return lineCell{}
		}
	}
	r := s.line(row)
	if c, ok := r.cells[col]; ok {
		return c
	}
	c := lineCell{style: r.style}
	if c.style == 0 && s != nil {
		for _, l := range s.cols {
			if col >= l.min && col <= l.max {
				c.style = l.style
			}
		}
	}
	return c
}

// lineSides are the borders a format draws: top, bottom, left, right.
type lineSides [4]string

func (x *xfs) lines(id int) lineSides {
	var out lineSides
	if !x.ok(id) || x.f.Styles.Borders == nil {
		return out
	}
	b := x.f.Styles.CellXfs.Xf[id].BorderID
	if b == nil || *b >= len(x.f.Styles.Borders.Border) {
		return out
	}
	d := x.f.Styles.Borders.Border[*b]
	if d.Top != nil {
		out[0] = noLine(d.Top.Style)
	}
	if d.Bottom != nil {
		out[1] = noLine(d.Bottom.Style)
	}
	if d.Left != nil {
		out[2] = noLine(d.Left.Style)
	}
	if d.Right != nil {
		out[3] = noLine(d.Right.Style)
	}
	return out
}

func noLine(s string) string {
	if s == "none" {
		return ""
	}
	return s
}

var lineWeight = map[string]int{"": 0, "hair": 1, "dotted": 2, "dashDotDot": 3, "dashDot": 4, "dashed": 5, "thin": 6, "mediumDashDotDot": 7, "slantDashDot": 8, "mediumDashDot": 9, "mediumDashed": 10, "medium": 11, "double": 12, "thick": 13}

// heavier is the line seen where two cells meet.
func heavier(a, b string) string {
	if lineWeight[b] > lineWeight[a] {
		return b
	}
	return a
}
