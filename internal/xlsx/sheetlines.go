package xlsx

import (
	"archive/zip"
	"bytes"
	"html"
	"regexp"
	"runtime"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/fault"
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

// sums tells whether a formula on a line adds up cells of others, more than
// one: a total's. One that reads its own line too is a running total, which
// every line of a list may have.
func (c lineCell) sums(cols bool, line int) bool {
	u := strings.ToUpper(c.formula)
	if !strings.Contains(u, "SUM(") && !strings.Contains(u, "SUBTOTAL(") && !strings.Contains(u, "AVERAGE(") {
		return false
	}
	for _, r := range formula.Refs(c.formula) {
		if r.Sheet == "" && (cols && r.Range.Cols() > 1 && r.Range.Rows() == 1 && (line < r.Range.C1 || line > r.Range.C2) || !cols && r.Range.Rows() > 1 && r.Range.Cols() == 1 && (line < r.Range.R1 || line > r.Range.R2)) {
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

// eachFormula gives the formulas of a sheet with a range that ends on a line
// ends takes (a row, or with cols a column), each written out for its cell.
// block is what an array formula entered over several cells covers; array says
// it is kept as an array's, a dynamic one too.
func (s *sheetLines) eachFormula(ends func(line int, cols bool) bool, fn func(row, col int, f, block string, array bool)) {
	s.walk(func(body []byte) bool { return rangeEnds(body, ends) }, ends, fn)
}

// eachUse gives the formulas whose text has takes, written out for their cells.
func (s *sheetLines) eachUse(has func(text []byte) bool, fn func(row, col int, f string)) {
	s.walk(has, nil, func(row, col int, f, _ string, _ bool) { fn(row, col, f) })
}

// walk gives the formulas whose text wants takes. With ends, one shared goes
// by where its ranges end in each cell.
func (s *sheetLines) walk(wants func(body []byte) bool, ends func(line int, cols bool) bool, fn func(row, col int, f, block string, array bool)) {
	type end struct {
		row, col   int
		rows, cols bool // they move with the cell
	}
	type master struct {
		f        string
		row, col int
		ends     []end
		wanted   bool
	}
	shared := map[string]master{}
	for at := 0; ; {
		i := bytes.Index(s.b[at:], []byte("<f"))
		if i < 0 {
			return
		}
		at += i
		close := bytes.IndexByte(s.b[at:], '>')
		if close < 0 {
			return
		}
		tag, body := s.b[at:at+close+1], []byte(nil)
		c := bytes.LastIndex(s.b[:at], []byte("<c "))
		if at += close + 1; tag[len(tag)-2] != '/' {
			n := bytes.Index(s.b[at:], []byte("</f>"))
			if n < 0 {
				return
			}
			body = s.b[at : at+n]
			at += n
		}
		if c < 0 || len(tag) > 3 && tag[2] != ' ' && tag[2] != '/' || len(tag) == 3 && !wants(body) {
			continue
		}
		here := func() (row, col int, ok bool) {
			row, col, ok = grid.ParseCell(tagText(s.b[c:c+bytes.IndexByte(s.b[c:], '>')+1], " r"))
			return
		}
		block := ""
		switch id := tagText(tag, " si"); tagText(tag, " t") {
		case "shared":
			row, col, ok := here()
			if !ok {
				continue
			}
			m, known := shared[id]
			if len(body) > 0 {
				m = master{f: html.UnescapeString(string(body)), row: row, col: col, wanted: ends == nil && wants(body)}
				formula.MapRanges(m.f, "", func(r formula.CellRange) grid.Range {
					m.ends = append(m.ends, end{r.R2, r.C2, !r.FixedRow, !r.FixedCol})
					return r.Range
				})
				shared[id] = m
			} else if !known {
				continue
			}
			if m.wanted {
				fn(row, col, formula.Shift(m.f, row-m.row, col-m.col), "", false)
			}
			for _, e := range m.ends {
				if ends == nil {
					break
				}
				if e.rows {
					e.row += row - m.row
				}
				if e.cols {
					e.col += col - m.col
				}
				if ends(e.row, false) || ends(e.col, true) {
					fn(row, col, formula.Shift(m.f, row-m.row, col-m.col), "", false)
					break
				}
			}
			continue
		case "dataTable":
			continue
		case "array":
			r, err := grid.ParseRange(tagText(tag, " ref"))
			one := err == nil && r.Rows()*r.Cols() == 1
			// One cell's, entered as an array: typed anew it would spill.
			spills := c >= 0 && tagText(s.b[c:c+bytes.IndexByte(s.b[c:], '>')+1], " cm") == "" &&
				engine.Spills(formula.TableShapes(html.UnescapeString(string(body))))
			if err == nil && (!one || spills) {
				block = r.String()
			}
		}
		if !wants(body) {
			continue
		}
		if row, col, ok := here(); ok {
			fn(row, col, html.UnescapeString(string(body)), block, tagText(tag, " t") == "array")
		}
	}
}

// rangeEnds tells whether a formula as the file has it may hold a range that
// ends on one of the lines.
func rangeEnds(b []byte, ends func(line int, cols bool) bool) bool {
	for {
		i := bytes.IndexByte(b, ':')
		if i < 0 {
			return false
		}
		b = b[i+1:]
		if j := bytes.IndexByte(b, '!'); j > 0 && j < 40 { // A1:Sheet!B2
			if k := bytes.IndexAny(b, ",() "); k < 0 || j < k {
				b = b[j+1:]
			}
		}
		k, row, col := 0, 0, 0
		skip := func() {
			if k < len(b) && b[k] == '$' {
				k++
			}
		}
		for skip(); k < len(b) && (b[k]|0x20) >= 'a' && (b[k]|0x20) <= 'z' && col < 1<<20; k++ {
			col = col*26 + int(b[k]|0x20-'a') + 1
		}
		for skip(); k < len(b) && b[k] >= '0' && b[k] <= '9' && row < 1<<24; k++ {
			row = row*10 + int(b[k]-'0')
		}
		if row > 0 && col > 0 && (ends(row, false) || ends(col, true)) {
			return true
		}
	}
}

type lineRow struct {
	style int
	cols  []int // in order, mostly
	cells []lineCell
	last  int
}

func (r *lineRow) at(col int) (lineCell, bool) {
	if i := col - 1; i >= 0 && i < len(r.cols) && r.cols[i] == col {
		return r.cells[i], true
	}
	if col > r.last {
		return lineCell{}, false
	}
	for i, c := range r.cols {
		if c == col {
			return r.cells[i], true
		}
	}
	return lineCell{}, false
}

type sheetLines struct {
	name  string
	head  []byte // the part up to its cells
	b     []byte // its cells
	cols  []colLook
	tail  []byte // what follows the cells
	rows  map[int]*lineRow
	final int // the last row there is

	// The row read last and where it ended: the next is there, mostly.
	readRow, readEnd int

	// cross says where a cell stood, for a sheet of the file before read by
	// places of the one now.
	cross func(row, col int) (int, int, bool)

	merges     []grid.Range
	mergesRead bool
	book       *linesBook
}

// linesBook is a saved workbook read so.
type linesBook struct {
	data   []byte // the file
	size   int    // of its sheets' XML
	asked  *bool  // what current told
	p      *pkg
	parts  map[string]string
	x      *xfs
	sheets map[string]*sheetLines
	sst    []string
	sstOK  bool
	close  func()
	epoch  epoch
	drawn  map[int]lineSides // by format
	unread []string          // sheets there are that could not be read so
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
	l := &linesBook{data: data, p: p, parts: parts, x: sb.x, sheets: map[string]*sheetLines{}, close: sb.close}
	if wb, _, _, err := p.workbookParts(); err == nil {
		if b, err := p.raw(wb); err == nil && date1904El.Match(b) {
			l.epoch = 1462
		}
	}
	return l, nil
}

// current tells whether the results stored are those the formulas give: not in
// a file that says to compute them anew, unless sheets vouches for them all.
func (l *linesBook) current() bool {
	if l.asked == nil {
		ok := l.vouched()
		l.asked = &ok
	}
	return *l.asked
}

func (l *linesBook) vouched() bool {
	if st := l.p.stamped(); st != nil {
		return st.unsure == ""
	}
	at, _, _, err := l.p.workbookParts()
	if err != nil {
		return false
	}
	wb, err := l.p.raw(at)
	return err == nil && !calcAnew.Match(wb)
}

var calcAnew = regexp.MustCompile(`\bfullCalcOnLoad="(?:1|true)"`)

// sheetBytes is how much XML the sheets are.
func (l *linesBook) sheetBytes() int {
	if l.size == 0 {
		if zr, err := zip.NewReader(bytes.NewReader(l.data), int64(len(l.data))); err == nil {
			for _, f := range zr.File {
				if strings.HasPrefix(strings.ToLower(f.Name), "xl/worksheets/") {
					l.size += int(f.UncompressedSize64)
				}
			}
		}
		l.size = max(l.size, 1)
	}
	return l.size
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
			l.unread = append(l.unread, n)
			return nil
		}
		at := bytes.Index(b, []byte("<sheetData"))
		end := bytes.LastIndex(b, []byte("</sheetData>"))
		if at < 0 || end < 0 {
			if bytes.Contains(b, []byte(":sheetData>")) {
				l.unread = append(l.unread, n) // written with a prefix
			}
			return nil // or empty
		}
		s := &sheetLines{name: n, head: b[:at:at], b: b[at:end:end], tail: b[end:], rows: map[int]*lineRow{}, book: l}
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

// textAt is what the cell a reference names shows, "" where it names more
// than one line of cells or none.
func (l *linesBook) textAt(ref string) string {
	name, r, ok := chartArea(ref)
	if !ok || r.Rows() > 1 && r.Cols() > 1 {
		return ""
	}
	s := l.sheet(name)
	if s == nil {
		return ""
	}
	var out []string
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			switch c := s.cell(row, col); c.kind {
			case grid.Text:
				out = append(out, c.text)
			case grid.Number:
				out = append(out, num(c.num))
			}
		}
	}
	return strings.Join(out, " ") // as Excel joins them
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

var date1904El = regexp.MustCompile(`<(?:\w+:)?workbookPr\b[^>]*\bdate1904="(?:1|true)"`)
var lineFormula = regexp.MustCompile(`(?s)<f\b([^>]*?)(?:/>|>(.*?)</f>)`)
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
	if s.readRow > 0 && n > s.readRow && n <= s.readRow+3 {
		for at := s.readEnd; ; at++ {
			i := bytes.Index(s.b[at:], []byte("<row "))
			if i < 0 {
				return -1
			}
			if at += i; number(at) >= n {
				if number(at) > n {
					return -1
				}
				return at
			}
		}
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
	if i := s.find(n); i >= 0 {
		var end int
		if r, end = s.parse(i); end > i {
			s.readRow, s.readEnd = n, end
		}
	}
	s.rows[n] = r
	return r
}

// readAll reads all rows at once, for an edit down much of the sheet.
func (s *sheetLines) readAll() {
	type part struct {
		n []int
		r []*lineRow
	}
	parts := make([]part, max(1, min(runtime.GOMAXPROCS(0), len(s.b)>>20)))
	var wg fault.Group
	for i := range parts {
		wg.Go("reading lines", func() {
			size := len(s.b)/len(parts) + 1
			for at, stop := i*size, min((i+1)*size, len(s.b)); ; {
				k := bytes.Index(s.b[at:], []byte("<row "))
				if k < 0 || at+k >= stop {
					return
				}
				at += k
				n := tagNumber(s.b[at:at+max(0, bytes.IndexByte(s.b[at:], '>'))+1], " r")
				r, end := s.parse(at)
				parts[i].n, parts[i].r = append(parts[i].n, n), append(parts[i].r, r)
				at = max(at+1, end)
			}
		})
	}
	wg.Wait()
	s.rows = make(map[int]*lineRow, s.final)
	for _, p := range parts {
		for i, n := range p.n {
			s.rows[n] = p.r[i]
		}
	}
}

// parse reads the row that begins at i, and tells where it ends.
func (s *sheetLines) parse(i int) (*lineRow, int) {
	r := &lineRow{}
	end := i + bytes.IndexByte(s.b[i:], '>')
	tag := s.b[i : end+1]
	if v := tagText(tag, " customFormat"); v == "1" || v == "true" {
		r.style = tagNumber(tag, " s")
	}
	if s.b[end-1] == '/' {
		return r, end
	}
	stop := bytes.Index(s.b[end:], []byte("</row>"))
	if stop < 0 {
		return r, i
	}
	body := s.b[end+1 : end+stop]
	n := bytes.Count(body, []byte("<c "))
	r.cols, r.cells = make([]int, 0, n), make([]lineCell, 0, n)
	col := 0
	for {
		k := bytes.Index(body, []byte("<c"))
		if k < 0 {
			break
		}
		body = body[k:]
		e := bytes.IndexByte(body, '>')
		if e < 0 {
			break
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
				break
			}
			s.content(&c, tagText(tag, " t"), body[:j])
			body = body[j+4:]
		}
		r.cols, r.cells = append(r.cols, col), append(r.cells, c)
		r.last = max(r.last, col)
	}
	return r, end + stop
}

func (s *sheetLines) content(c *lineCell, typ string, b []byte) {
	if bytes.Contains(b, []byte("<f")) {
		var text []byte
		if end := bytes.Index(b, []byte("</f>")); end > 0 && bytes.HasPrefix(b, []byte("<f>")) {
			text = b[len("<f>"):end] // most of them: a formula of its own
		} else {
			g := lineFormula.FindSubmatch(b)
			if g == nil {
				return
			}
			c.shared, text = attrsOf("<f " + string(g[1]) + ">")["si"], g[2]
		}
		if c.formula = html.UnescapeString(string(text)); c.formula == "" {
			c.formula = "="
		}
	}
	v := ""
	if i := bytes.Index(b, []byte("<v")); i >= 0 {
		b := b[i:]
		if from, to := bytes.IndexByte(b, '>')+1, bytes.Index(b, []byte("</v>")); from > 0 && to >= from {
			v = html.UnescapeString(string(b[from:to]))
		}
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
		if c.kind = grid.Bool; v == "1" || v == "true" {
			c.num = 1
		}
	case "e":
		c.kind, c.text = grid.Error, v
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
	if c, ok := r.at(col); ok {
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
