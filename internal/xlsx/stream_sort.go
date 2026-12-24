package xlsx

import (
	"bytes"
	"cmp"
	"maps"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Sorting rows in the streaming editor. What is refused, the order and what is
// said of it are worked out as for the full editor (see sorting.plan). Then the
// sheet's part is put in the new order as it is written, cell by cell, and the
// cells as read with it: what is computed and saved after that goes by those, as
// for any other edit.
//
// A sort is a session's first edit here, and its last: what comes before or
// after it goes to the full editor, and so does a sort that would move anything
// but cells (notes, links, groups, arrays).

// rowsSorted is a sort made.
type rowsSorted struct {
	sheet string
	r     grid.Range
	to    []int          // to[i]: where the row at offset i of r went
	wb    *grid.Workbook // as opened
	thin  *thinSort      // without the file: then neither of these
	// part is the sheet's part with the rows in their new order, was as the
	// file has it.
	part, was []byte
}

// in tells whether a cell is among those sorted.
func (o *rowsSorted) in(sheet string, row, col int) bool {
	return o != nil && strings.EqualFold(o.sheet, sheet) && o.r.Contains(row, col)
}

// SortRange is Editor.SortRange.
func (s *StreamEditor) SortRange(sheet string, r grid.Range, keys []SortKey) (SortResult, error) {
	none := SortResult{}
	sh := s.wb.Sheet(sheet)
	if sh == nil || s.sorted != nil || s.filtered != nil || len(s.ops) > 0 || s.changed.Len() > 0 || len(s.edits) > 0 {
		return none, errUpgrade
	}
	if s.anySpills() || s.anyLegacy() || s.anyWhatIf() {
		return none, errUpgrade // arrays, whose results may move or be laid out anew
	}
	sheet = sh.Name
	used := sh.Used()
	if used.Empty() {
		return none, errUpgrade
	}
	var lay *layout
	if r.R2 == grid.MaxRows || r.C2 == grid.MaxCols {
		lay = s.laid()[sheet]
	}
	r = stretched(r, used, lay, sh)
	// What a sort carries beside cells.
	if s.p.sheetParts(s.parts[sheet]).threads != "" ||
		slices.ContainsFunc(sh.Notes, func(n grid.Note) bool { return r.Contains(n.Row, n.Col) }) ||
		slices.ContainsFunc(sh.Links, func(l grid.Link) bool { return l.Row <= r.R2 && l.Col <= r.C2 }) || // it may be over a range
		slices.ContainsFunc(sh.Arrays, func(a grid.Range) bool { return !a.Intersect(r).Empty() }) {
		return none, errUpgrade
	}
	g := &sorting{wb: s.wb, s: sh, r: r, keys: keys, merges: s.mergesNow(sheet), tables: s.tablesNow(sheet),
		whatIf: func() (grid.Range, bool) { return grid.Range{}, false },
		names:  s.resolver,
		all:    func() (calcResult, error) { return calcResult{}, errUpgrade },
		value:  func(int, int) (grid.Cell, bool, error) { return grid.Cell{}, false, errUpgrade },
		units: func() ([]sortUnit, *lines, error) {
			out := make([]sortUnit, r.Rows())
			for i := range out {
				if out[i] = (sortUnit{i, i, i}); sh.Outline.LevelOf(false, r.R1+i) != sh.Outline.LevelOf(false, r.R1) {
					return nil, nil, errUpgrade // groups, which go whole
				}
			}
			return out, nil, nil
		}}
	p, err := g.plan()
	if err != nil {
		return p.res, err
	}
	if p.res.Moved == 0 {
		for _, sh := range s.wb.Sheets {
			missing := false
			sh.Each(sh.Used(), func(_, _ int, c *grid.Cell) { missing = missing || c.Pending || c.Computed })
			if missing {
				return none, errUpgrade // saving works out the results the file lacks: the full editor, all of them
			}
		}
		return p.res, nil
	}
	odd := false
	sh.Each(used, func(_, _ int, c *grid.Cell) {
		// Computed here for the order, or stored without the prefix Excel
		// needs, which the full editor gives it.
		odd = odd || c.Computed || c.Unprefixed
	})
	if odd {
		return none, errUpgrade
	}

	// The cells as they stand after it.
	now := sh.Share()
	var made grid.Own
	carried := map[cellKey]carryKind{}
	for i, from := range p.perm {
		src := sh.Row(r.R1 + from)
		if r.C1 == 1 && len(src) <= r.C2 && sh.RowLen(r.R1+i) <= r.C2 && !slices.ContainsFunc(src, func(c grid.Cell) bool { return c.Formula != "" }) {
			now.PutRow(r.R1+i, src) // the row itself
			continue
		}
		now.OwnRowOf(&made, r.R1+i, max(min(len(src), r.C2), sh.RowLen(r.R1+i)))
		for col := r.C1; col <= r.C2; col++ {
			was := sh.At(r.R1+from, col)
			if was == nil && sh.At(r.R1+i, col) == nil {
				break // past the end of both rows
			}
			c := grid.Cell{}
			if was != nil {
				c = *was
			}
			if c.Formula != "" {
				if kind := carriedAs(c); kind != carryNothing {
					carried[keyOf(sheet, r.R1+i, col)] = kind
				}
				text := qualified(g.tables, formula.Shift(c.Formula, i-from, 0), r.R1+i, col)
				c = grid.Cell{Formula: text, Pending: true, Fmt: c.Fmt}
			}
			now.Set(r.R1+i, col, c)
		}
	}
	var read, part []byte
	thin, touched, ok, err := s.sortRows(sheet, r, used, p.perm)
	if err != nil {
		return none, err
	}
	if thin == nil && ok {
		if err := s.settle(); err != nil { // the sheet's part is read here
			return none, err
		}
		if read, err = s.p.read(s.parts[sheet]); err != nil {
			return none, err
		}
		part, touched, ok = sortPart(read, r, used, p.perm, func(row, col int) string { return now.Get(row, col).Formula })
	}
	if !ok || s.restyles(sheet, sh, touched) {
		return none, errUpgrade
	}

	before := *s
	before.changed, before.extent, before.expand = s.changed.clone(), maps.Clone(s.extent), maps.Clone(s.expand)
	s.sorted = &rowsSorted{sheet: sheet, r: r, to: p.to, wb: s.wb, thin: thin, part: part, was: read}
	wb := *s.wb
	wb.Sheets = slices.Clone(wb.Sheets)
	wb.Sheets[slices.Index(wb.Sheets, sh)] = now
	s.wb, s.carried, s.known = &wb, carried, nil
	k := strings.ToLower(sheet)
	s.changed.JoinSheet(k, sheet, touched)
	s.extent[k] = used.Union(now.Used()) // rows may have come above the first there was
	s.expand[k] = hasShared(sh)
	// The results, now: where they need more of the workbook than is read
	// here, the full editor sorts it instead.
	res, err := computeResults(s.calcState())
	if err != nil || s.partial {
		*s = before
		return none, cmp.Or(err, errUpgrade)
	}
	s.computed = &res
	return p.res, nil
}

// carriedAs is what a formula carried showed where it came from.
func carriedAs(c grid.Cell) carryKind {
	switch {
	case c.Pending || c.Kind == grid.Empty:
		return carryNone
	case c.Kind == grid.Error:
		return carryError
	}
	return carryNothing
}

// qualified is a formula put into a cell, as qualifyWritten leaves it.
func qualified(ts []tableNow, text string, row, col int) string {
	for _, t := range ts {
		if strings.Contains(text, "[") && t.ref.Contains(row, col) && !t.asColumn(text, row, col) {
			text = formula.QualifyTable(text, t.name)
		}
	}
	return text
}

// restyles tells whether recorded styling is over a cell the sort reached that
// was empty: it is laid over it anew (see Editor.restyleWritten).
func (s *StreamEditor) restyles(sheet string, sh *grid.Sheet, touched *CellSet) bool {
	recs, _, err := rawRecords(s.data)
	if err != nil {
		return true
	}
	for _, rec := range recs {
		if rec.Kind != "style" || !strings.EqualFold(rec.Sheet, sheet) {
			continue
		}
		for row, col := range touched.All() {
			if c := sh.At(row, col); (c == nil || c.IsEmpty()) &&
				slices.ContainsFunc(rec.Areas, func(a grid.Range) bool { return a.Contains(row, col) }) {
				return true
			}
		}
	}
	return false
}

// partRow is a row of a sheet's part: its opening tag, and its cells.
type partRow struct {
	tag   []byte
	cells []partCell
}

type partCell struct {
	col int
	xml []byte
	tag int // how long its opening tag is
}

// sortPart puts the cells of r in a worksheet part in a new order: at row
// offset i go those of row perm[i], a formula with the text it has there and
// without its result. It gives the cells reached too, where content or a look
// went or came from. False when the part holds something a sort does not carry
// this way.
func sortPart(b []byte, r, used grid.Range, perm []int, text func(row, col int) string) ([]byte, *CellSet, bool) {
	at := bytes.Index(b, []byte("<sheetData>"))
	if at < 0 {
		return nil, nil, false
	}
	at += len("<sheetData>")
	touched := &CellSet{}
	columnsReached(touched, b[:at], r, used)
	rows := make([]partRow, r.Rows())
	from, to, before := -1, at, 0 // where the rows of r are in b
	for i := at; ; {
		for i < len(b) && (b[i] == ' ' || b[i] == '\n' || b[i] == '\r' || b[i] == '\t') {
			i++
		}
		if bytes.HasPrefix(b[i:], []byte("</sheetData>")) {
			break
		}
		if !bytes.HasPrefix(b[i:], []byte("<row ")) {
			return nil, nil, false
		}
		te := bytes.IndexByte(b[i:], '>')
		if te < 0 {
			return nil, nil, false
		}
		te += i + 1
		end := te
		if b[te-2] != '/' {
			x := bytes.Index(b[te:], []byte("</row>"))
			if x < 0 {
				return nil, nil, false
			}
			end = te + x + len("</row>")
		}
		v, _, _, ok := attrIn(b[i:te], "r")
		n, err := strconv.Atoi(string(v))
		if !ok || err != nil || n <= before {
			return nil, nil, false
		}
		before = n
		if n > r.R2 {
			break
		}
		if n >= r.R1 {
			row, ok := readRow(b[i:end], te-i)
			if !ok {
				return nil, nil, false
			}
			if rows[n-r.R1] = row; from < 0 {
				from = i
			}
		} else {
			from = -1
		}
		i, to = end, end
	}
	if from < 0 {
		return nil, nil, false
	}
	type madeRow struct {
		xml   []byte
		looks [][2]int // cells whose look went
		ok    bool
	}
	made := make([]madeRow, len(perm))
	sideBySideIn(len(perm), 64, func(first, last int) {
		for i := first; i < last; i++ {
			made[i].xml, made[i].looks, made[i].ok = sortedRow(rows, r, i, perm[i], text)
		}
	})
	out := make([]byte, 0, len(b)+len(b)/16)
	out = append(out, b[:from]...)
	for _, m := range made {
		if !m.ok {
			return nil, nil, false
		}
		for _, at := range m.looks {
			touched.Add(at[0], at[1])
		}
		out = append(out, m.xml...)
	}
	return append(out, b[to:]...), touched, true
}

// columnsReached adds the cells of r in columns that have a look: every cell there
// shows it, or has one of its own.
func columnsReached(touched *CellSet, head []byte, r, used grid.Range) {
	for _, c := range colStyles(head) {
		for col := max(c[0], r.C1); col <= min(c[1], r.C2); col++ {
			last := r.R2
			if r.Rows() > 10000 {
				last = min(last, used.R2)
			}
			for row := r.R1; row <= last; row++ {
				touched.Add(row, col)
			}
		}
	}
}

// sortedRow is the i-th row of those sorted, which was the p-th; ok is false
// when its cells hold what the full editor has to move.
func sortedRow(rows []partRow, r grid.Range, i, p int, text func(row, col int) string) (out []byte, touched [][2]int, ok bool) {
	row, own, src := r.R1+i, rows[i], rows[p]
	inside := func(c partCell) bool { return c.col >= r.C1 && c.col <= r.C2 }
	cells := make([]partCell, 0, max(len(own.cells), len(src.cells)))
	for _, c := range own.cells {
		if c.col < r.C1 {
			cells = append(cells, c)
		}
	}
	for _, c := range src.cells {
		if inside(c) {
			xml, tag, looks, ok := movedCell(c, row, text(row, c.col))
			if !ok {
				return nil, nil, false
			}
			if looks {
				touched = append(touched, [2]int{row, c.col}, [2]int{r.R1 + p, c.col})
			}
			cells = append(cells, partCell{c.col, xml, tag})
		}
	}
	for _, c := range own.cells {
		if c.col > r.C2 {
			cells = append(cells, c)
		}
	}
	if own.tag == nil {
		if len(cells) == 0 {
			return nil, nil, true
		}
		own.tag = []byte(`<row r="` + strconv.Itoa(row) + `">`)
	}
	tag := own.tag
	if p != i { // it is said to help reading, and may not hold now
		tag = spansAttr.ReplaceAll(tag, nil)
	}
	if len(cells) == 0 {
		if out = append(out, tag...); tag[len(tag)-2] != '/' {
			out = append(out, "</row>"...)
		}
		return out, touched, true
	}
	if tag[len(tag)-2] == '/' {
		out = append(append(out, tag[:len(tag)-2]...), '>')
	} else {
		out = append(out, tag...)
	}
	for _, c := range cells {
		out = append(out, c.xml...)
	}
	return append(out, "</row>"...), touched, true
}

// readRow takes a row apart into its cells; false when it holds more than
// those, or a look of its own, which its cells would show or not by where they
// are.
func readRow(b []byte, tag int) (partRow, bool) {
	row := partRow{tag: b[:tag]}
	if own, _, _, _ := attrIn(row.tag, "customFormat"); truthy(string(own)) {
		return row, false
	}
	if tag == len(b) {
		return row, true
	}
	body, before := b[tag:len(b)-len("</row>")], 0
	for i := 0; i < len(body); {
		if c := body[i]; c == ' ' || c == '\n' || c == '\r' || c == '\t' {
			i++
			continue
		}
		te := bytes.IndexByte(body[i:], '>')
		if !bytes.HasPrefix(body[i:], []byte("<c ")) || te < 0 {
			return row, false
		}
		te += i + 1
		end := te
		if body[te-2] != '/' {
			x := bytes.Index(body[te:], []byte("</c>"))
			if x < 0 {
				return row, false
			}
			end = te + x + len("</c>")
		}
		ref, _, _, ok := attrIn(body[i:te], "r")
		_, col, valid := grid.ParseCell(string(ref))
		if !ok || !valid || col <= before {
			return row, false
		}
		before = col
		row.cells = append(row.cells, partCell{col, body[i:end], te - i})
		i = end
	}
	return row, true
}

// movedCell is a cell of a part at another row, with a formula's text there and
// without its result; looks tells whether it holds something, or has a look.
func movedCell(c partCell, row int, text string) (xml []byte, tag int, looks, ok bool) {
	head, body := c.xml[:c.tag], c.xml[c.tag:]
	for _, name := range []string{"cm", "vm"} { // what it says of the value is kept elsewhere
		if _, _, _, has := attrIn(head, name); has {
			return nil, 0, false, false
		}
	}
	_, from, to, _ := attrIn(head, "r")
	style, _, _, styled := attrIn(head, "s")
	f := formulaEl.Find(body)
	if (f != nil) != (text != "") || bytes.Contains(body, []byte("<!")) {
		return nil, 0, false, false
	}
	out := make([]byte, 0, len(c.xml)+len(text)+8)
	out = strconv.AppendInt(append(append(out, head[:from]...), grid.ColName(c.col)...), int64(row), 10)
	if out = append(out, head[to:]...); f == nil {
		return append(out, body...), len(out), len(body) > 0 || styled && string(style) != "0", true
	}
	if len(bytes.TrimSpace(valueElem.ReplaceAll(bytes.Replace(body[:len(body)-len("</c>")], f, nil, 1), nil))) > 0 {
		return nil, 0, false, false
	}
	open := f[:bytes.IndexByte(f, '>')+1]
	if kind, _, _, has := attrIn(open, "t"); has && string(kind) != "shared" && string(kind) != "normal" {
		return nil, 0, false, false
	}
	out = typeAttr.ReplaceAll(out, nil)
	tag = len(out)
	out = append(out, "<f"...)
	if ca, _, _, has := attrIn(open, "ca"); has {
		out = append(append(append(out, ` ca="`...), ca...), '"')
	}
	out = append(append(append(out, '>'), xmlEscape(formula.ToFile(text))...), "</f></c>"...)
	return out, tag, true, true
}

// attrIn is an attribute's value in a tag, and where it is.
func attrIn(tag []byte, name string) (v []byte, from, to int, ok bool) {
	i := bytes.Index(tag, []byte(" "+name+`="`))
	if i < 0 {
		return nil, 0, 0, false
	}
	from = i + len(name) + 3
	n := bytes.IndexByte(tag[from:], '"')
	if n < 0 {
		return nil, 0, 0, false
	}
	return tag[from : from+n], from, from + n, true
}
