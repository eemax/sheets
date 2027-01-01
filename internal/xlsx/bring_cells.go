package xlsx

import (
	"bytes"
	"fmt"
	"html"
	"path"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// The rows of a sheet brought from another workbook, gone through once by their
// tags: a sheet can be hundreds of megabytes.

// cutSheet takes a sheet's part apart: what stands before its rows, the rows,
// and what stands after.
func cutSheet(b []byte) (head, rows, tail []byte, err error) {
	i := bytes.Index(b, []byte("<sheetData"))
	if i < 0 {
		return nil, nil, nil, fmt.Errorf("its part has no rows in it")
	}
	k := bytes.IndexByte(b[i:], '>')
	if k < 0 {
		return nil, nil, nil, fmt.Errorf("its XML breaks off")
	}
	from := i + k + 1
	if b[from-2] == '/' {
		return b[:i], nil, b[from:], nil
	}
	j := bytes.LastIndex(b, []byte("</sheetData"))
	if j < from {
		return nil, nil, nil, fmt.Errorf("its XML breaks off")
	}
	end := j + bytes.IndexByte(b[j:], '>') + 1
	return b[:i], b[from:j], b[end:], nil
}

// rawTag is a tag taken apart: its attributes as written.
type rawTag struct {
	names, values [][]byte
	closed        bool // <c/>
}

func (t *rawTag) read(b []byte, i int) (next int) {
	t.names, t.values = t.names[:0], t.values[:0]
	for {
		name, v, at, more, closed := sightAttr(b, i)
		if i = at; !more {
			t.closed = closed
			return i
		}
		t.names, t.values = append(t.names, name), append(t.values, v)
	}
}

func (t *rawTag) get(name string) string {
	for i, n := range t.names {
		if string(n) == name {
			return string(t.values[i])
		}
	}
	return ""
}

// attrTo writes an attribute as it was written, in double quotes.
func attrTo(out *bytes.Buffer, name string, v []byte) {
	out.WriteString(" " + name + `="`)
	if bytes.IndexByte(v, '"') >= 0 {
		v = bytes.ReplaceAll(v, []byte(`"`), []byte("&quot;"))
	}
	out.Write(v)
	out.WriteByte('"')
}

type cellOut struct {
	col  int
	text []byte
}

// tagNamed tells whether a tag of a name opens at b[i], where '<' is.
func tagNamed(b []byte, i int, name string) bool {
	rest := b[i+1:]
	return bytes.HasPrefix(rest, []byte(name)) && len(rest) > len(name) && bytes.IndexByte([]byte(" >/\t\r\n"), rest[len(name)]) >= 0
}

// cells writes the rows as this workbook has them.
func (b *bringing) cells(rows []byte) ([]byte, error) {
	apart := b.unshared(rows)
	var out bytes.Buffer
	out.Grow(len(rows) + len(rows)/8)
	last := 0 // the row written last
	// The rows and columns a table's look is written into, there or not.
	need := func(row int) (cols []int) {
		for _, t := range b.tables {
			if t.plain && row >= t.ref.R1 && row <= t.ref.R2 {
				for c := t.ref.C1; c <= t.ref.C2; c++ {
					cols = append(cols, c)
				}
			}
		}
		return cols
	}
	lowest := 0
	for _, t := range b.tables {
		if t.plain {
			lowest = max(lowest, t.ref.R2)
		}
	}
	var line []cellOut
	fill := func(row int) {
		n := len(line)
		for _, c := range need(row) {
			if !slices.ContainsFunc(line[:n], func(x cellOut) bool { return x.col == c }) {
				line = append(line, cellOut{c, fmt.Appendf(nil, `<c r="%s" s="%d"/>`, grid.CellName(row, c), b.styleAt(row, c, b.look.Styles(b.own).At(row, c)))})
			}
		}
		if len(line) > n {
			slices.SortStableFunc(line, func(x, y cellOut) int { return x.col - y.col })
		}
	}
	gap := func(to int) {
		for r := last + 1; r < min(to, lowest+1); r++ {
			if line = line[:0]; len(need(r)) == 0 {
				continue
			}
			fill(r)
			fmt.Fprintf(&out, `<row r="%d">`, r)
			for _, c := range line {
				out.Write(c.text)
			}
			out.WriteString("</row>")
		}
	}
	var tag rawTag
	row := 0
	for i := 0; ; {
		k := bytes.IndexByte(rows[i:], '<')
		if k < 0 {
			break
		}
		if i += k; !tagNamed(rows, i, "row") {
			i++
			continue
		}
		at := tag.read(rows, i+len("<row"))
		row++
		if n, err := strconv.Atoi(tag.get("r")); err == nil {
			row = n
		}
		if row <= last {
			return nil, fmt.Errorf("its rows are not in order")
		}
		gap(row)
		last = row
		fmt.Fprintf(&out, `<row r="%d"`, row)
		for j, name := range tag.names {
			switch string(name) {
			case "r", "spans":
			case "s":
				if truthy(tag.get("customFormat")) {
					n, _ := strconv.Atoi(string(tag.values[j]))
					fmt.Fprintf(&out, ` s="%d"`, b.styles.cell(n))
				}
			default:
				attrTo(&out, string(name), tag.values[j])
			}
		}
		out.WriteByte('>')
		line = line[:0]
		if i = at; !tag.closed {
			end := bytes.Index(rows[i:], []byte("</row"))
			if end < 0 {
				return nil, fmt.Errorf("its XML breaks off")
			}
			var err error
			if line, err = b.line(rows[i:i+end], row, line, apart); err != nil {
				return nil, err
			}
			i += end
		}
		fill(row)
		for _, c := range line {
			out.Write(c.text)
		}
		out.WriteString("</row>")
	}
	gap(lowest + 1)
	return out.Bytes(), nil
}

// line writes the cells of a row.
func (b *bringing) line(row []byte, r int, line []cellOut, apart map[string]bool) ([]cellOut, error) {
	var tag rawTag
	col := 0
	for i := 0; ; {
		k := bytes.IndexByte(row[i:], '<')
		if k < 0 {
			return line, nil
		}
		if i += k; !tagNamed(row, i, "c") {
			i++
			continue
		}
		i = tag.read(row, i+len("<c"))
		col++
		if _, c, ok := grid.ParseCell(tag.get("r")); ok {
			col = c
		}
		var inner []byte
		if !tag.closed {
			end := bytes.Index(row[i:], []byte("</c>"))
			if end < 0 {
				return nil, fmt.Errorf("its XML breaks off")
			}
			inner = row[i : i+end]
			i += end + len("</c>")
		}
		var out bytes.Buffer
		if err := b.cell(&out, &tag, inner, r, col, apart); err != nil {
			return nil, err
		}
		line = append(line, cellOut{col, out.Bytes()})
	}
}

// styleAt is the format here of a cell of the sheet with format was.
func (b *bringing) styleAt(row, col, was int) int {
	if b.look != nil {
		for _, t := range b.tables {
			if t.plain && t.ref.Contains(row, col) {
				return b.styles.under(was, b.look.LookAt(b.own, row, col))
			}
		}
	}
	return b.styles.cell(was)
}

// cell writes a cell.
func (b *bringing) cell(out *bytes.Buffer, tag *rawTag, inner []byte, row, col int, apart map[string]bool) error {
	// Metadata indexes are local to a workbook. Dynamic arrays and rich
	// errors have their own handling below; don't drop an unfamiliar kind.
	if cm, vm := tag.get("cm"), tag.get("vm"); cm != "" && cm != "0" && !formulaEl.Match(inner) || vm != "" && vm != "0" && tag.get("t") != "e" {
		return fmt.Errorf("%s has metadata that cannot be carried to another workbook; copy the sheet in Excel", grid.CellName(row, col))
	}
	was, _ := strconv.Atoi(tag.get("s"))
	style := b.styleAt(row, col, was)
	// The style merge drops workbook-local extensions, including the
	// connection to the check box in the source feature property bag.
	if b.styles.src.boxes[was] && !b.styles.dst.boxes[style] {
		b.boxes.leftCell(row, col)
	}
	open := func(typ string) {
		out.WriteString(`<c r="` + grid.CellName(row, col) + `"`)
		if ph := tag.get("ph"); ph != "" {
			attrTo(out, "ph", []byte(ph))
		}
		if style != 0 {
			fmt.Fprintf(out, ` s="%d"`, style)
		}
		if typ != "" {
			out.WriteString(` t="` + typ + `"`)
		}
	}
	typ := tag.get("t")
	if len(inner) == 0 {
		if typ != "inlineStr" { // openpyxl's empty text, which is one there too
			typ = ""
		}
		open(typ)
		out.WriteString("/>")
		return nil
	}
	c := b.sheet.At(row, col)
	if c != nil && c.Kind == grid.Text {
		if err := checkText(c.Text); err != nil {
			return fmt.Errorf("%s: %w", grid.CellName(row, col), err)
		}
	}
	f := formulaEl.Find(inner)
	if c != nil && c.Formula != "" {
		if what, ok := b.stays[[2]int{row, col}]; ok {
			return b.value(open, out, row, col, what)
		}
	} else if f == nil {
		switch {
		case typ == "s":
			open(typ)
			i := bytes.Index(inner, []byte("<v"))
			if i < 0 {
				out.WriteString("/>")
				return nil
			}
			n, err := strconv.Atoi(strings.TrimSpace(valueText(inner)))
			if err != nil {
				return fmt.Errorf("%s has a text that is not there", grid.CellName(row, col))
			}
			at, ok := b.texts.moved(n)
			if !ok {
				return fmt.Errorf("%s has a text that is not there", grid.CellName(row, col))
			}
			fmt.Fprintf(out, `><v>%d</v></c>`, at)
			return nil
		case typ == "inlineStr":
			text, err := b.texts.run(inner)
			if err != nil {
				return err
			}
			open(typ)
			out.WriteString(">" + text + "</c>")
			return nil
		case b.days != 0 && c != nil && c.Kind == grid.Number && typ != "d" && b.dated(c):
			n := c.Num + b.days
			if n < 0 {
				return fmt.Errorf("%s has a day before 1904, where this workbook begins to count", grid.CellName(row, col))
			}
			open("")
			out.WriteString("><v>" + strconv.FormatFloat(n, 'f', -1, 64) + "</v></c>")
			return nil
		case c != nil && c.Kind == grid.Picture:
			b.richLost(richPicture, grid.CellName(row, col))
			open("e")
			out.WriteString("><v>#VALUE!</v></c>")
			return nil
		case typ == "e" && c != nil && c.Kind == grid.Error:
			if vm := tag.get("vm"); vm != "" {
				b.richCell(vm, grid.CellName(row, col))
			}
			open(typ)
			out.WriteString("><v>" + string(xmlEscape(c.Text)) + "</v></c>")
			return nil
		}
		open(typ)
		out.WriteByte('>')
		out.Write(inner)
		out.WriteString("</c>")
		return nil
	}

	// A formula that comes, or what a data table worked out.
	res, typed := bytes.Replace(inner, f, nil, 1), typ
	if c != nil && c.Formula != "" {
		now := b.from.Value(b.sheet, row, col)
		wasRead := b.from.AsRead(b.sheet, row, col, now)
		switch {
		case b.ofBook(c.Formula):
			b.again = append(b.again, [2]int{row, col})
			res, typed = nil, ""
		case now.Pending, now.Kind == grid.Empty:
			res, typed = nil, ""
		case wasRead.Pending || tag.get("vm") != "":
			typed, res = resultOf(now)
			b.known[[2]int{row, col}] = true
		default:
			b.known[[2]int{row, col}] = true
		}
		if b.days != 0 && b.dated(now) && now.Kind == grid.Number && res != nil {
			typed, res = resultOf(&grid.Cell{Kind: grid.Number, Num: now.Num + b.days})
		}
	}
	open(typed)
	if tag.get("cm") != "" && c != nil && c.Formula != "" {
		if cm := b.dynamicMark(); cm != "" {
			out.WriteString(` cm="` + cm + `"`)
		}
	}
	out.WriteByte('>')
	out.Write(b.formulaTag(f, c, apart))
	out.Write(res)
	out.WriteString("</c>")
	return nil
}

var valueIn = regexp.MustCompile(`(?s)<v(?:\s[^>]*)?>(.*?)</v>`)

func valueText(inner []byte) string {
	if m := valueIn.FindSubmatch(inner); m != nil {
		return html.UnescapeString(string(m[1]))
	}
	return ""
}

// resultOf is a formula's result as a file has it: the cell's type and value.
func resultOf(c *grid.Cell) (typ string, v []byte) {
	text := ""
	switch c.Kind {
	case grid.Number:
		text = strconv.FormatFloat(c.Num, 'g', -1, 64)
	case grid.Text:
		typ, text = "str", grid.EscapedText(c.Text)
	case grid.Bool:
		typ, text = "b", map[bool]string{true: "1", false: "0"}[c.Bool]
	case grid.Error:
		typ, text = "e", c.Text
	}
	return typ, []byte("<v>" + string(xmlEscape(text)) + "</v>")
}

// value writes a formula that cannot come as what it shows; one that shows
// nothing known, as #N/A, which is what it means and what reads it then says.
func (b *bringing) value(open func(string), out *bytes.Buffer, row, col int, what string) error {
	c := b.from.Value(b.sheet, row, col)
	at := grid.CellName(row, col)
	if c.Pending || c.Kind == grid.Empty {
		b.lose(lostUnknown, what, at)
		open("e")
		out.WriteString("><v>#N/A</v></c>")
		return nil
	}
	b.lose(lostFormula, what, at)
	switch c.Kind {
	case grid.Text:
		open("s")
		fmt.Fprintf(out, "><v>%d</v></c>", b.texts.plain(c.Text))
		return nil
	case grid.Number:
		if b.dated(c) {
			c = &grid.Cell{Kind: grid.Number, Num: c.Num + b.days}
			if c.Num < 0 {
				return fmt.Errorf("%s has a day before 1904, where this workbook begins to count", at)
			}
		}
	}
	typ, v := resultOf(c)
	open(typ)
	out.WriteString(">" + string(v) + "</c>")
	return nil
}

var sharedIndex = regexp.MustCompile(`\ssi="(\d+)"`)

// unshared are the groups of filled-down formulas, by number, of which some
// cannot come: the others are then written out one by one.
func (b *bringing) unshared(rows []byte) map[string]bool {
	apart := map[string]bool{}
	if len(b.stays) == 0 {
		return apart
	}
	rewriteCells(rows, func(ref string) bool {
		r, c, _ := grid.ParseCell(ref)
		_, ok := b.stays[[2]int{r, c}]
		return ok
	}, func(m []byte, _ string) []byte {
		if g := sharedIndex.FindSubmatch(formulaEl.Find(m)); g != nil {
			apart[string(g[1])] = true
		}
		return m
	})
	return apart
}

// formulaTag is a formula's element as the copy has it.
func (b *bringing) formulaTag(f []byte, c *grid.Cell, apart map[string]bool) []byte {
	if c == nil || c.Formula == "" {
		return f // a data table's: it names cells of its own sheet
	}
	if g := sharedIndex.FindSubmatch(f[:bytes.IndexByte(f, '>')+1]); g != nil && apart[string(g[1])] {
		return []byte("<f>" + string(xmlEscape(b.renamed(formula.ToFile(c.Formula)))) + "</f>")
	}
	return rewriteFormulas(f, b.renamed)
}

// dynamicMark is the mark of a formula that spills, made where this workbook
// has none.
func (b *bringing) dynamicMark() string {
	if b.cm == nil {
		list, byName := b.dst.list, map[string]int{}
		for i, zp := range list {
			byName[zp.name] = i
		}
		n := len(list)
		cm, err := ensureMetadata(b.dst.p, &list, byName, b.dst.wbPath, b.dst.rels)
		if err != nil {
			cm = ""
		}
		for i, zp := range list {
			if i >= n || strings.HasSuffix(zp.name, ".rels") || zp.name == "[Content_Types].xml" {
				b.dst.put(zp.name, zp.data)
			}
		}
		b.cm = &cm
	}
	return *b.cm
}

// textMerge adds the texts of a sheet to those a workbook's cells share.
type textMerge struct {
	b     *bringing
	part  string // of this workbook; "" where it has none yet
	items [][]byte
	data  []byte
	here  map[string]int // what this workbook has, by what it says
	n     int            // how many it has, with those added
	more  []byte         // those
	made  map[int]int    // where the other workbook's went
}

var sharedItem = regexp.MustCompile(`(?s)<si\s*/>|<si(?:\s[^>]*)?>.*?</si>`)

func textsOf(p *bookParts) (part string, data []byte, items [][]byte, err error) {
	if part = p.rel("/sharedStrings"); part == "" {
		return "", nil, nil, nil
	}
	if data, err = p.p.readSized(part); err != nil {
		return "", nil, nil, fmt.Errorf("reading shared strings: %w", err)
	}
	data, ok := unprefix(plainTags(data))
	if !ok {
		return "", nil, nil, fmt.Errorf("its shared strings are written in a way sheets does not read")
	}
	return part, data, sharedItem.FindAll(data, -1), nil
}

func newTextMerge(b *bringing) (*textMerge, error) {
	t := &textMerge{b: b, here: map[string]int{}, made: map[int]int{}}
	var err error
	if _, _, t.items, err = textsOf(b.src); err != nil {
		return nil, err
	}
	var own [][]byte
	if t.part, t.data, own, err = textsOf(b.dst); err != nil {
		return nil, err
	}
	for i, si := range own {
		k := textSaid(si)
		if _, ok := t.here[k]; !ok {
			t.here[k] = i
		}
	}
	t.n = len(own)
	return t, nil
}

var plainItem = regexp.MustCompile(`(?s)^<si>\s*<t(?:\s[^>]*)?>([^<]*)</t>\s*</si>$`)

// textSaid is what a shared text says, however it is written.
func textSaid(si []byte) string {
	if m := plainItem.FindSubmatch(si); m != nil {
		return "t" + html.UnescapeString(string(m[1]))
	}
	if n, err := readNode(si); err == nil {
		n.each(func(k *node) {
			k.drop("xml:space")
			if !k.is("rPr") {
				return
			}
			for _, p := range k.kids {
				if v := p.get("val"); (v == "1" || v == "true") && !p.is("family") && !p.is("charset") && !p.is("sz") {
					p.drop("val")
				}
			}
			slices.SortStableFunc(k.kids, func(x, y *node) int { return strings.Compare(local(x.name), local(y.name)) })
		})
		return n.String()
	}
	return string(si)
}

func (t *textMerge) add(si []byte) int {
	k := textSaid(si)
	if i, ok := t.here[k]; ok {
		return i
	}
	t.more = append(t.more, si...)
	t.here[k] = t.n
	t.n++
	return t.n - 1
}

// moved is where a text of the other workbook is here.
func (t *textMerge) moved(n int) (int, bool) {
	if at, ok := t.made[n]; ok {
		return at, true
	}
	if n < 0 || n >= len(t.items) {
		return 0, false
	}
	si := t.items[n]
	if !plainItem.Match(si) {
		if text, err := t.run(si); err == nil {
			si = []byte(text)
		}
	}
	at := t.add(si)
	t.made[n] = at
	return at, true
}

// plain is where a text without looks of its own is here.
func (t *textMerge) plain(text string) int {
	return t.add([]byte(`<si><t xml:space="preserve">` + string(escapeOOXML(text)) + `</t></si>`))
}

// run gives a text in several looks (its fonts and colours) as it shows here.
func (t *textMerge) run(b []byte) (string, error) {
	n, err := readNode(b)
	if err != nil {
		return "", err
	}
	n.each(func(k *node) {
		if k.is("rPr") {
			t.b.styles.face(k, false)
		}
		if k.is("phoneticPr") {
			id, _ := strconv.Atoi(k.get("fontId"))
			k.set("fontId", strconv.Itoa(t.b.styles.font(id)))
		}
	})
	return n.String(), nil
}

// write puts the texts added into this workbook.
func (t *textMerge) write() error {
	if len(t.more) == 0 {
		return nil
	}
	dst := t.b.dst
	if t.part == "" {
		t.part = path.Join(path.Dir(dst.wbPath), "sharedStrings.xml")
		if dst.has(t.part) {
			t.part = dst.free(t.part)
		}
		t.data = []byte(xmlHead + `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"></sst>`)
		dst.typed(t.part, "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml")
		dst.addRel(dst.wbPath, docRelNS+"/sharedStrings", relativeTo(dst.wbPath, t.part))
	}
	b := beforeEnd(t.data, "sst", string(t.more))
	if i := bytes.Index(b, []byte("<sst")); i >= 0 {
		end := i + bytes.IndexByte(b[i:], '>') + 1
		b = slices.Concat(b[:i], []byte(setAttr(setAttr(string(b[i:end]), "count", ""), "uniqueCount", "")), b[end:])
	}
	dst.put(t.part, b)
	return nil
}
