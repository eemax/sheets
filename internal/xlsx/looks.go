package xlsx

import (
	"bytes"
	"encoding/json"
	"io"
	"reflect"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/style"
	"github.com/xuri/excelize/v2"
)

// What a new row, column or cell takes from its neighbours, as Excel gives
// it. The rules were recorded from Excel (scripts/edits_oracle.py, and its
// recordings in testdata/edits): both editors work them out here, so they
// cannot differ.
//
//   - A row or column inserted takes the look of the line before it
//     (above, or left): number format, font, fill, alignment, protection,
//     and its height or width. Just below a header that is the header's look.
//   - Of its borders, each side is kept only where the lines on both sides
//     of the insert have the same one.
//   - Conditional formats and validations of the line before it take it in
//     (see lineEdit.stretch).
//   - A row added at the end of an Excel table takes its last row's look in
//     the same way, without its height.
//   - A cell typed just below a plain range takes the look its column's last
//     rows share, without its borders; under five rows alike with the left
//     and right ones (inheritLook). That is Excel's "Extend
//     data range formats and formulas". Excel driven by a program does not do
//     it: it was measured with rows typed by hand in desktop Excel
//     (docs/excel-findings.md, "Typed below a plain range", has the table).
//   - A value typed over a number format keeps it, or gives its own: see
//     kept.go.

// xfs reads and makes cell formats in a workbook's styles. Formats made
// copy the one they come from whole: only what changes is new.
type xfs struct {
	f       *excelize.File
	shaved  map[[2]int]int
	coded   map[string]int
	keys    map[int]string
	faces   map[int]string
	hiding  map[int]hidingCode // what each format does to a plain number (kept.go)
	changed bool
}

func newXfs(f *excelize.File) *xfs {
	return &xfs{f: f, shaved: map[[2]int]int{}, coded: map[string]int{}, keys: map[int]string{}, faces: map[int]string{}}
}

func (x *xfs) ok(id int) bool {
	if x.f.Styles == nil {
		_, _ = CellStyle(x.f, 0) // reads the part
	}
	return x.f.Styles != nil && x.f.Styles.CellXfs != nil && id >= 0 && id < len(x.f.Styles.CellXfs.Xf)
}

// code is a format's number format code, "General" for none.
func (x *xfs) code(id int) string {
	_, c := x.numFmt(id)
	return plainCode(c)
}

// numFmt is a format's number format: its id, and its code as the file has
// it ("" for General).
func (x *xfs) numFmt(id int) (int, string) {
	if !x.ok(id) || x.f.Styles.CellXfs.Xf[id].NumFmtID == nil {
		return 0, ""
	}
	n := *x.f.Styles.CellXfs.Xf[id].NumFmtID
	if n == 0 {
		return 0, ""
	}
	if nf := x.f.Styles.NumFmts; nf != nil {
		for _, c := range nf.NumFmt {
			if c.NumFmtID == n {
				return n, c.FormatCode
			}
		}
	}
	c, _ := grid.BuiltinFormatCode(n)
	return n, c
}

// plainCode drops the backslashes Excel writes before characters that need
// none (yyyy\-mm\-dd), so that codes compare.
func plainCode(c string) string {
	if c == "" || strings.EqualFold(c, "General") {
		return "General"
	}
	for _, ch := range []string{"-", " ", "$", ",", "(", ")", "/"} {
		c = strings.ReplaceAll(c, `\`+ch, ch)
	}
	return strings.ReplaceAll(c, `"$"`, "$")
}

// key tells formats apart by what they say, not by their number.
func (x *xfs) key(id int) string { return x.keyOf(id, true) }

// faceKey is key without the borders.
func (x *xfs) faceKey(id int) string { return x.keyOf(id, false) }

func (x *xfs) keyOf(id int, borders bool) string {
	at := id
	if !borders {
		at = -1 - id
	}
	if k, ok := x.keys[at]; ok {
		return k
	}
	k := strconv.Itoa(id)
	if x.ok(id) {
		xf := x.f.Styles.CellXfs.Xf[id]
		xf.NumFmtID, xf.XfID = nil, nil
		xf.ApplyNumberFormat, xf.ApplyFont, xf.ApplyFill, xf.ApplyBorder, xf.ApplyAlignment, xf.ApplyProtection = nil, nil, nil, nil, nil, nil
		// What it says: a file may hold the same font, fill or borders
		// twice, or borders with no line.
		b := []byte(x.parts(xf.FontID, xf.FillID, xf.BorderID, borders))
		xf.FontID, xf.FillID, xf.BorderID, xf.PivotButton = nil, nil, nil, nil
		if xf.QuotePrefix != nil && !*xf.QuotePrefix {
			xf.QuotePrefix = nil
		}
		if xf.Alignment != nil && reflect.ValueOf(*xf.Alignment).IsZero() {
			xf.Alignment = nil
		}
		rest, _ := json.Marshal(xf)
		b = append(b, rest...)
		k = x.code(id) + "|" + string(b)
	}
	x.keys[at] = k
	return k
}

// parts writes what a format's font, fill and, if asked, borders say.
func (x *xfs) parts(fontID, fillID, borderID *int, borders bool) string {
	at := func(p *int) int {
		if p == nil {
			return 0
		}
		return *p
	}
	var font, fill, lines []byte
	if s := x.f.Styles.Fonts; s != nil && at(fontID) < len(s.Font) {
		font, _ = json.Marshal(s.Font[at(fontID)])
	}
	if s := x.f.Styles.Fills; s != nil && at(fillID) < len(s.Fill) {
		if p := s.Fill[at(fillID)]; p.GradientFill != nil || p.PatternFill != nil && p.PatternFill.PatternType != "" && p.PatternFill.PatternType != "none" {
			fill, _ = json.Marshal(p)
		}
	}
	if s := x.f.Styles.Borders; borders && s != nil && at(borderID) < len(s.Border) {
		b := *s.Border[at(borderID)]
		if b.Left != nil && b.Left.Style == "" {
			b.Left = nil
		}
		if b.Right != nil && b.Right.Style == "" {
			b.Right = nil
		}
		if b.Top != nil && b.Top.Style == "" {
			b.Top = nil
		}
		if b.Bottom != nil && b.Bottom.Style == "" {
			b.Bottom = nil
		}
		if b.Diagonal != nil && b.Diagonal.Style == "" {
			b.Diagonal, b.DiagonalUp, b.DiagonalDown = nil, false, false
		}
		b.Outline = false
		lines, _ = json.Marshal(b)
	}
	return string(font) + string(fill) + string(lines)
}

// noEnds, given shave as with, leaves the left and right borders alone.
const noEnds = -1

// shave is format id with only the borders format with has too, side by
// side.
func (x *xfs) shave(id, with int) int {
	if id == with || !x.ok(id) {
		return id
	}
	k := [2]int{id, with}
	if n, ok := x.shaved[k]; ok {
		return n
	}
	out := id
	borders := x.f.Styles.Borders
	xf := x.f.Styles.CellXfs.Xf[id]
	if xf.BorderID != nil && *xf.BorderID > 0 && borders != nil && *xf.BorderID < len(borders.Border) {
		mine := *borders.Border[*xf.BorderID]
		theirs := *borders.Border[0]
		if with == noEnds {
			theirs = mine
			theirs.Top, theirs.Bottom = nil, nil
		} else if x.ok(with) {
			if b := x.f.Styles.CellXfs.Xf[with].BorderID; b != nil && *b < len(borders.Border) {
				theirs = *borders.Border[*b]
			}
		}
		kept := mine
		changed := false
		if mine.Left != nil && mine.Left.Style != "" && !reflect.DeepEqual(mine.Left, theirs.Left) {
			kept.Left, changed = nil, true
		}
		if mine.Right != nil && mine.Right.Style != "" && !reflect.DeepEqual(mine.Right, theirs.Right) {
			kept.Right, changed = nil, true
		}
		if mine.Top != nil && mine.Top.Style != "" && !reflect.DeepEqual(mine.Top, theirs.Top) {
			kept.Top, changed = nil, true
		}
		if mine.Bottom != nil && mine.Bottom.Style != "" && !reflect.DeepEqual(mine.Bottom, theirs.Bottom) {
			kept.Bottom, changed = nil, true
		}
		if changed {
			at := -1
			for i, b := range borders.Border {
				if reflect.DeepEqual(*b, kept) {
					at = i
					break
				}
			}
			if at < 0 {
				at = len(borders.Border)
				borders.Border = append(borders.Border, &kept)
				borders.Count = len(borders.Border)
			}
			cp := xf
			cp.BorderID = &at
			out = x.add(func() { x.f.Styles.CellXfs.Xf = append(x.f.Styles.CellXfs.Xf, cp) })
		}
	}
	x.shaved[k] = out
	return out
}

// bordered is format id with the borders of format like.
func (x *xfs) bordered(id, like int) int {
	if !x.ok(id) || !x.ok(like) || x.lines(id) == x.lines(like) {
		return id
	}
	cp := x.f.Styles.CellXfs.Xf[id]
	b, yes := 0, true
	if p := x.f.Styles.CellXfs.Xf[like].BorderID; p != nil {
		b = *p
	}
	cp.BorderID, cp.ApplyBorder = &b, &yes
	return x.add(func() { x.f.Styles.CellXfs.Xf = append(x.f.Styles.CellXfs.Xf, cp) })
}

// dressed is format id in the look of format like: its font, fill, borders and
// alignment, and its number format where id has none of its own.
func (x *xfs) dressed(id, like int) int {
	if !x.ok(id) || !x.ok(like) || id == like {
		return id
	}
	own, cp := x.f.Styles.CellXfs.Xf[id], x.f.Styles.CellXfs.Xf[like]
	if x.code(id) != "General" {
		yes := true
		cp.NumFmtID, cp.ApplyNumberFormat = own.NumFmtID, &yes
	}
	cp.QuotePrefix = own.QuotePrefix
	return x.add(func() { x.f.Styles.CellXfs.Xf = append(x.f.Styles.CellXfs.Xf, cp) })
}

// add appends a format, unless one saying the same is there.
func (x *xfs) add(put func()) int {
	put()
	cx := x.f.Styles.CellXfs
	last := len(cx.Xf) - 1
	for i, xf := range cx.Xf[:last] {
		if reflect.DeepEqual(xf, cx.Xf[last]) {
			cx.Xf = cx.Xf[:last]
			return i
		}
	}
	cx.Count = len(cx.Xf)
	x.changed = true
	return last
}

// plain is the default format under a number of its own: a cell excelize
// holds with format 0 takes its row's or column's on.
func (x *xfs) plain() int {
	if !x.ok(0) {
		return 0
	}
	cx := x.f.Styles.CellXfs
	for i, xf := range cx.Xf[1:] {
		if reflect.DeepEqual(xf, cx.Xf[0]) {
			return i + 1
		}
	}
	cx.Xf = append(cx.Xf, cx.Xf[0])
	cx.Count, x.changed = len(cx.Xf), true
	return len(cx.Xf) - 1
}

// isPlain tells whether a format says what the default one does.
func (x *xfs) isPlain(id int) bool { return id == 0 || x.ok(id) && x.key(id) == x.key(0) }

// coding is the default format with number format like's.
func (x *xfs) coding(like int) int {
	k := x.code(like)
	if id, ok := x.coded[k]; ok {
		return id
	}
	id := 0
	if x.ok(like) && x.ok(0) && k != "General" {
		cp := x.f.Styles.CellXfs.Xf[0]
		n, yes := *x.f.Styles.CellXfs.Xf[like].NumFmtID, true
		cp.NumFmtID, cp.ApplyNumberFormat = &n, &yes
		id = x.add(func() { x.f.Styles.CellXfs.Xf = append(x.f.Styles.CellXfs.Xf, cp) })
	}
	x.coded[k] = id
	return id
}

// typed is the format a cell takes with a typed value whose own format is
// typed: the cell's (cur), or cur with the value's number format. date1904
// and the like do not matter here.
func (x *xfs) typed(cur int, typed grid.Format, with func(cur int, code string) (int, error)) (int, error) {
	if x.keeps(cur, typed) {
		return cur, nil
	}
	return with(cur, style.NumFmt(typed, false))
}

// above is a cell of a column, going up from a new one.
type above struct {
	style int
	// blank: no content, where a block of cells ends. data: its row holds
	// a number or formula somewhere, as a header's does not. empty: its row
	// holds nothing. formula: it holds one itself.
	blank, data, empty, formula bool
}

// inheritRows is how far up Excel looks; inheritRun rows right above a cell
// must agree, or inheritMost of them all (three rows of five with others in
// between do not do).
const (
	inheritRows = 5
	inheritRun  = 3
	inheritMost = 4
)

// column gives the rows of data next to a new cell, nearest first: up to
// five, a header left out; headed says there was one. For a row appended
// (few), a blank cell in a row with others is the column's too: with the look it
// has, or passed over when it has none.
func column(few bool, at func(k int) (above, bool)) (body []above, headed bool) {
	for k := 1; k <= inheritRows; k++ {
		a, ok := at(k)
		if !ok || a.blank && (!few || a.empty) {
			break
		}
		if a.blank && a.style == 0 {
			continue
		}
		body = append(body, a)
	}
	n := len(body)
	for n > 0 && !body[n-1].data {
		n--
	}
	if n == 0 {
		return body, false // text alone: a header, or a list of names
	}
	return body[:n], n < len(body)
}

// inheritLook is the format a cell written just below others takes: the
// one the last three rows share, or four of the last five, the row directly
// above among them (a total row under them has not); without its borders, but
// for the left and right ones five rows share.
// Where their looks differ (rows banded by hand) but not their number
// format, it takes that alone. So does a formula written under values (a
// total): only one that goes on a column of formulas is of the data. few is
// for a row appended to the table, which is of the data whatever it holds:
// fewer rows than three do, when all agree, and it has the borders its last
// rows share. 0 is none. beyond says what of it Excel would not give.
func (x *xfs) inheritLook(few, formula bool, at func(k int) (above, bool)) (look int, beyond ApartKind) {
	body, _ := column(few, at)
	if len(body) == 0 || x.isPlain(body[0].style) {
		return 0, ""
	}
	run := inheritRun
	if few {
		run = min(run, len(body))
	}
	// enough tells whether run rows right above, or four of five, are alike.
	enough := func(run int, same func(id int) bool) bool {
		n, first := 0, true
		for i, a := range body {
			if !same(a.style) {
				first = false
				continue
			}
			if n++; first && i+1 == run {
				return true
			}
		}
		return n >= inheritMost
	}
	first := body[0].style
	face := func(id int) bool { return x.faceKey(id) == x.faceKey(first) }
	code := func(id int) bool { return x.code(id) == x.code(first) }
	five := len(body) == inheritRows
	for _, a := range body {
		five = five && face(a.style) && x.sides(a.style) == x.sides(first)
	}
	switch {
	case (few || !formula || body[0].formula) && enough(run, face):
		look = first
		switch {
		case !few && five:
			look = x.shave(first, noEnds)
		case !few:
			look = x.shave(first, 0)
		case len(body) > 1:
			look = x.shave(first, body[1].style) // not the line under the table
		}
		sides, ends := x.lined(look)
		switch {
		case x.isPlain(look):
		case formula && !(few && body[0].formula): // typed, not filled down
			if !x.bare(look) || sides || ends {
				beyond = ApartFormula
			}
		case !enough(inheritRun, face):
			beyond = ApartFew
		case ends || sides && !five:
			beyond = ApartBorders
		}
		return look, beyond
	case enough(run, code):
		if look = x.coding(first); look != 0 && !formula {
			beyond = ApartCode
		}
		return look, beyond
	}
	return 0, ""
}

// under is what a cell takes from one written above it in the same session,
// which took look: a formula under a value its number format alone.
func (x *xfs) under(look int, formula, underFormula bool) int {
	if formula && !underFormula && look != 0 {
		return x.coding(look)
	}
	return look
}

// underApart is what is beyond Excel in what under gives.
func underApart(beyond ApartKind, formula, underFormula bool) ApartKind {
	if formula && !underFormula {
		return ""
	}
	return beyond
}

// A lineInsert is lines inserted: what the conditional formats, validations
// and recorded styling next to them do.
type lineInsert struct {
	cols  bool
	at, n int
	// top: at is the first data row of an Excel table over columns c1..c2,
	// whose rules take in a row inserted there; last is its last one.
	top          bool
	c1, c2, last int
	// r1, r2: columns inserted in these rows alone (a table's column).
	r1, r2 int
}

// stretch takes a range as it was, and where its cells went, to where a
// rule over it applies: one ending at the line before the new ones takes
// them in, as they take that line's look. lift is how many rows above its
// first cell it now begins.
func (in lineInsert) stretch(was, now grid.Range) (r grid.Range, lift int) {
	switch {
	case in.r2 > 0 && (was.R1 < in.r1 || was.R2 > in.r2):
	case in.cols && was.C2 == in.at-1:
		now.C2 = min(now.C2+in.n, grid.MaxCols)
	case !in.cols && was.R2 == in.at-1:
		now.R2 = min(now.R2+in.n, grid.MaxRows)
	case in.top && was.R1 == in.at && was.C1 >= in.c1 && was.C2 <= in.c2:
		now.R1 -= in.n
		return now, in.n
	}
	return now, 0
}

// grown takes rows inserted at the first data row of a table into what
// reads its columns whole: cells' formulas, charts and conditional formats
// do so in Excel, names and validations do not.
func (in lineInsert) grown(f, home, sheet string) string {
	if !in.top {
		return f
	}
	return formula.GrowUp(f, home, sheet, in.at, in.n, in.last, in.c1, in.c2)
}

// into gives a lineEdit that moves rules past an insert what the insert
// does to the ranges next to it.
func (in lineInsert) into(le lineEdit) lineEdit {
	place := le.place
	le.place = func(r grid.Range) (grid.Range, bool) {
		m, ok := place(r)
		if ok {
			m, _ = in.stretch(r, m)
		}
		return m, ok
	}
	if in.top {
		le.lift = func(r grid.Range) int { _, n := in.stretch(r, r); return n }
	}
	plain := le
	plain.lift = nil
	plain.place = func(r grid.Range) (grid.Range, bool) {
		m, ok := place(r)
		if s, lift := in.stretch(r, m); ok && lift == 0 {
			m = s
		}
		return m, ok
	}
	le.plain = &plain
	return le
}

// record moves a record of styling or of a conditional format past the
// insert, as the cells' looks and the rule itself go. ref is its ranges as
// text, already moved with the cells; was, before.
func (in lineInsert) record(rec Record, was, ref string) (string, []string) {
	if rec.Kind != "style" && rec.Kind != "cond" {
		return ref, rec.Args
	}
	sheet, before, ok1 := parseAreas(was)
	_, now, ok2 := parseAreas(ref)
	if !ok1 || !ok2 || len(before) != len(now) {
		return ref, rec.Args
	}
	args, changed := rec.Args, false
	for i := range now {
		r, lift := in.stretch(before[i], now[i])
		if r == now[i] {
			continue
		}
		if rec.Kind == "style" {
			// A header's look is not its data's: only a block grows.
			b := before[i]
			if lift > 0 || in.cols && b.C1 == b.C2 || !in.cols && b.R1 == b.R2 {
				continue
			}
		}
		if lift > 0 {
			up := condFormulas(args, func(f string) string { return formula.Shift(f, -lift, 0) })
			if strings.Contains(strings.Join(up, " "), "#REF!") {
				continue // as moveRule leaves the rule
			}
			args = up
		}
		now[i], changed = r, true
	}
	if !changed {
		return ref, args
	}
	return areasRef(sheet, now), args
}

// rowLook is how a row of a sheet part looks: its own style and height, and
// its cells' styles.
type rowLook struct {
	style  int    // -1: none
	height string // as written; "" when it is not set by hand
	cells  map[int]int
}

// colLook is a run of columns' style and width.
type colLook struct {
	min, max, style int
}

// partLooks are the looks read from a sheet part.
type partLooks struct {
	cols []colLook
	rows map[int]*rowLook
}

// at is the style a cell shows: its own, else its row's, else its
// column's.
func (p *partLooks) at(row, col int) int {
	if rl := p.rows[row]; rl != nil {
		if s, ok := rl.cells[col]; ok {
			return s // 0 too: a cell without a style shows none
		}
		if rl.style > 0 {
			return rl.style
		}
	}
	return p.col(col)
}

func (p *partLooks) col(col int) int {
	for _, c := range p.cols {
		if col >= c.min && col <= c.max {
			return c.style
		}
	}
	return 0
}

// tagText reads an attribute of a start tag; name has a space before it.
func tagText(tag []byte, name string) string {
	i := bytes.Index(tag, []byte(name+`="`))
	if i < 0 {
		return ""
	}
	v := tag[i+len(name)+2:]
	if j := bytes.IndexByte(v, '"'); j >= 0 {
		return string(v[:j])
	}
	return ""
}

func tagNumber(tag []byte, name string) int {
	n, _ := strconv.Atoi(tagText(tag, name))
	return n
}

// readLooks reads the looks of the rows wanted (all of them, when want is
// nil: rows with a look of their own only, without their cells) from a
// sheet part, no further than the last of them.
func readLooks(r io.Reader, want map[int]bool) (*partLooks, error) {
	return scanLooks(r, want, nil)
}

// eachLook gives every row of a sheet part to fn, with its cells' styles by
// column (-1: no cell there; the slice is used again for the next row), and
// returns the columns'.
func eachLook(r io.Reader, fn func(row int, rl *rowLook, cells []int32)) ([]colLook, error) {
	out, err := scanLooks(r, nil, fn)
	return out.cols, err
}

func scanLooks(r io.Reader, want map[int]bool, each func(row int, rl *rowLook, cells []int32)) (*partLooks, error) {
	out := &partLooks{rows: map[int]*rowLook{}}
	var line []int32
	last := 0
	for row := range want {
		last = max(last, row)
	}
	w := newWindow(r)
	at := w.find("<sheetData", 0)
	if at < 0 {
		return out, w.err
	}
	for _, m := range colEl.FindAll(w.buf[:at], -1) {
		out.cols = append(out.cols, colLook{tagNumber(m, " min"), tagNumber(m, " max"), tagNumber(m, " style")})
	}
	if w.pos = w.find(">", at); w.pos < 0 || w.buf[w.pos-1] == '/' {
		return out, w.err
	}
	row := 0
	for {
		w.compact()
		i := w.find("<", w.pos)
		if i < 0 {
			return out, w.err
		}
		w.pos = i
		if !w.need(5) || !bytes.HasPrefix(w.buf[i:], []byte("<row")) {
			return out, w.err // the end of the rows
		}
		end := w.find(">", i)
		if end < 0 {
			return out, w.err
		}
		tag := w.buf[i : end+1]
		if n := tagNumber(tag, " r"); n > 0 {
			row = n
		} else {
			row++
		}
		if want != nil && row > last {
			return out, w.err
		}
		var rl *rowLook
		if want == nil || want[row] {
			rl = &rowLook{style: -1}
			if v := tagText(tag, " customFormat"); v == "1" || v == "true" {
				rl.style = tagNumber(tag, " s")
			}
			if v := tagText(tag, " customHeight"); v == "1" || v == "true" {
				rl.height = tagText(tag, " ht")
			}
			if each == nil && (want != nil || rl.style > 0 || rl.height != "") {
				out.rows[row] = rl
			}
		}
		w.pos = end + 1
		if w.buf[end-1] == '/' {
			if each != nil {
				each(row, rl, nil)
			}
			continue
		}
		start := end + 1
		stop := w.find("</row>", start)
		if stop < 0 {
			return out, w.err
		}
		w.pos = stop + len("</row>")
		if want == nil && each == nil || rl == nil {
			continue
		}
		rl.cells, line = map[int]int{}, line[:0]
		col := 0
		for body := w.buf[start:stop]; ; {
			k := bytes.Index(body, []byte("<c"))
			if k < 0 {
				break
			}
			body = body[k+2:]
			if len(body) == 0 || body[0] != ' ' && body[0] != '>' && body[0] != '/' {
				continue
			}
			e := bytes.IndexByte(body, '>')
			if e < 0 {
				break
			}
			tag := body[:e+1]
			col++
			if _, c, ok := grid.ParseCell(tagText(tag, " r")); ok {
				col = c
			}
			if each != nil {
				for len(line) < col {
					line = append(line, -1)
				}
				line[col-1] = int32(tagNumber(tag, " s"))
			} else {
				rl.cells[col] = tagNumber(tag, " s")
			}
			body = body[e+1:]
		}
		if each != nil {
			each(row, rl, line)
		}
	}
}

// columnsOf lists a row's columns with cells of their own, in order.
func (rl *rowLook) columns() []int {
	if rl == nil {
		return nil
	}
	out := make([]int, 0, len(rl.cells))
	for c := range rl.cells {
		out = append(out, c)
	}
	sort.Ints(out)
	return out
}

const (
	rowEmptyKind = iota
	rowText
	rowData
)

// rowKind says whether a row holds data (a number, date or formula), text
// alone, or nothing.
func rowKind(s *grid.Sheet, row, c2 int) int {
	if s == nil || row < 1 {
		return rowEmptyKind
	}
	kind := rowEmptyKind
	s.Each(grid.Range{R1: row, C1: 1, R2: row, C2: c2}, func(_, _ int, c *grid.Cell) {
		switch {
		case c.Formula != "" || c.Kind == grid.Number || c.Kind == grid.Bool:
			kind = rowData
		case kind == rowEmptyKind:
			kind = rowText
		}
	})
	return kind
}
