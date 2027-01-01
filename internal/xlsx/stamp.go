package xlsx

import (
	"bytes"
	"crypto/sha256"
	"encoding/hex"
	"encoding/xml"
	"html"
	"math"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// A file sheets saved tells Excel to recalculate on open, which also marks
// its stored results as possibly stale to sheets' own reader. The stamp
// vouches for them instead: a document property holding a fingerprint of
// the parts results are computed from. A tool that edits the file without
// keeping results current changes those parts, and the stamp no longer
// matches; Excel drops the recalculate flag when it saves.
//
// It names the results it does not vouch for: those of formulas that read
// another workbook, kept though they were out of date (see external.go).
const stampName = "sheets.values"

// stampNow says which parts the stamp covers: all of valueParts. The first
// stamps ("v1 ") left out tables and other workbooks' values, and are held to
// what they cover.
// Only from v3 on does the writer account for Excel's calculation modes.
const stampNow = "v3 "

// A change that does not examine results may renew their stamp, but
// cannot add a guarantee about calculation modes.
func stampVersion(legacy bool) string {
	if legacy {
		return "v2 "
	}
	return stampNow
}

// stamp is a stamp that matches its file.
type stamp struct {
	unsure      string // the results it does not vouch for, as unsureText writes them
	legacyModes bool
	early       bool // one of the first ("v1 ")
}

// A matching stamp can also tell the next edit to leave missing results
// alone. Keep this word with the list so edits that only renew the stamp
// carry it along. It names no cell, so older readers ignore it. Leave "*"
// alone: no result there can be trusted without a fresh calculation.
func (r *calcResult) stampNote() string {
	note := unsureText(r.unsure)
	if r.late && note != "*" {
		return strings.TrimSpace("late " + note)
	}
	return note
}

func (s *stamp) late() bool {
	return s != nil && (s.unsure == "late" || strings.HasPrefix(s.unsure, "late "))
}

// unsureRef is one range of unsureText: Sheet1!C4:C200, 'My data'!B2.
var unsureRef = regexp.MustCompile(`('(?:[^']|\'\')*'|[^\s!']+)!([A-Z]+[0-9]+(?::[A-Z]+[0-9]+)?)`)

// unsureMost is how long the list may be: with the fingerprint before it, a
// document property holds 255 characters.
const unsureMost = 180

// unsureText lists cells for the stamp, as ranges. A list too long takes in
// more than it must, each sheet's from its first to its last, or everything
// ("*"): a result not vouched for is computed again, and none is lost.
func unsureText(cells map[cellKey]bool) string {
	if len(cells) == 0 {
		return ""
	}
	keys := make([]cellKey, 0, len(cells))
	for k := range cells {
		keys = append(keys, k)
	}
	sort.Slice(keys, func(i, j int) bool {
		a, b := keys[i], keys[j]
		if a.sheet != b.sheet {
			return a.sheet < b.sheet
		}
		if a.col != b.col {
			return a.col < b.col
		}
		return a.row < b.row
	})
	list := func(joins func(rg grid.Range, k cellKey) bool) string {
		var out []string
		rg, sheet := grid.Range{}, ""
		flush := func() {
			if sheet != "" {
				out = append(out, grid.FormatRef(sheet, rg))
			}
		}
		for _, k := range keys {
			if k.sheet == sheet && joins(rg, k) {
				rg = grid.Range{R1: min(rg.R1, k.row), C1: min(rg.C1, k.col), R2: max(rg.R2, k.row), C2: max(rg.C2, k.col)}
				continue
			}
			flush()
			sheet, rg = k.sheet, grid.Range{R1: k.row, C1: k.col, R2: k.row, C2: k.col}
		}
		flush()
		return strings.Join(out, " ")
	}
	for _, joins := range []func(grid.Range, cellKey) bool{
		func(rg grid.Range, k cellKey) bool { return k.col == rg.C2 && k.row == rg.R2+1 },
		func(grid.Range, cellKey) bool { return true },
	} {
		if s := list(joins); len(s) <= unsureMost {
			return s
		}
	}
	return "*"
}

// doubts tells whether the stamp leaves out a cell of a sheet; nil where it
// vouches for all of them.
func (s *stamp) doubts(sheet string) func(row, col int) bool {
	if s.unsure == "*" {
		return func(int, int) bool { return true }
	}
	var rgs []grid.Range
	for _, m := range unsureRef.FindAllStringSubmatch(s.unsure, -1) {
		name := m[1]
		if strings.HasPrefix(name, "'") {
			name = strings.ReplaceAll(name[1:len(name)-1], "''", "'")
		}
		if rg, err := grid.ParseRange(m[2]); err == nil && strings.ToLower(name) == strings.ToLower(sheet) {
			rgs = append(rgs, rg)
		}
	}
	if rgs == nil {
		return nil
	}
	return func(row, col int) bool {
		for _, rg := range rgs {
			if rg.Contains(row, col) {
				return true
			}
		}
		return false
	}
}

// doubtHidden marks as out of date what the sheets of the first stamps got
// wrong and vouched for: SUBTOTAL and AGGREGATE where rows are hidden, by
// themselves or through a name. It tells whether there are any.
func doubtHidden(wb *grid.Workbook) bool {
	hidden := false
	for _, s := range wb.Sheets {
		hidden = hidden || len(s.HiddenRows) > 0
	}
	if !hidden {
		return false
	}
	rs, any := wbResolver(wb), false
	for _, s := range wb.Sheets {
		s.Each(s.Used(), func(row, col int, c *grid.Cell) {
			if c.Formula != "" && !c.Pending && rs.subtotals(&formulaAt{sheet: s.Name, row: row, col: col, text: c.Formula}) {
				c.Pending, any = true, true
			}
		})
	}
	return any
}

var stampPlaceholder = strings.Repeat("0", 64)

// valueParts lists the parts formula results depend on: the workbook (its
// names), the worksheets and their tables, the shared strings, and the values
// kept of other workbooks. early leaves out the tables and those values.
func (p *pkg) valueParts(early bool) ([]string, error) {
	wbPath, relsPath, sheets, err := p.workbookParts()
	if err != nil {
		return nil, err
	}
	names := []string{wbPath}
	for _, part := range sheets {
		names = append(names, part)
		if early {
			continue
		}
		if rels, err := p.rels(pathDir(part)+"/_rels/"+part[strings.LastIndex(part, "/")+1:]+".rels", pathDir(part)); err == nil {
			for _, r := range rels {
				if strings.HasSuffix(r.Type, "/table") {
					names = append(names, r.Target)
				}
			}
		}
	}
	if rels, err := p.rels(relsPath, pathDir(wbPath)); err == nil {
		for _, r := range rels {
			if strings.HasSuffix(r.Type, "/sharedStrings") || !early && strings.HasSuffix(r.Type, "/externalLink") {
				names = append(names, r.Target)
			}
		}
	}
	return names, nil
}

func pathDir(p string) string {
	if i := strings.LastIndex(p, "/"); i >= 0 {
		return p[:i]
	}
	return ""
}

// fingerprint hashes the given parts, read through read.
func fingerprint(names []string, read func(name string) []byte) string {
	return fingerprintOf(names, func(n string) [sha256.Size]byte { return sha256.Sum256(read(n)) })
}

func fingerprintOf(names []string, sumOf func(name string) [sha256.Size]byte) string {
	sorted := make([]string, len(names))
	for i, n := range names {
		sorted[i] = strings.ToLower(strings.TrimPrefix(n, "/"))
	}
	sort.Strings(sorted)
	h := sha256.New()
	for i, n := range sorted {
		if i > 0 && n == sorted[i-1] {
			continue
		}
		sum := sumOf(n)
		h.Write([]byte(n))
		h.Write([]byte{0})
		h.Write(sum[:])
	}
	return hex.EncodeToString(h.Sum(nil))
}

// stamped is the stamp a package carries, nil when it has none that matches
// its parts.
func (p *pkg) stamped() *stamp {
	if v := p.stampOn(); v != nil && p.vouches(v) {
		return &stamp{unsure: v.unsure, early: v.early, legacyModes: v.legacyModes}
	}
	return nil
}

// stampOn is the stamp a package carries, whether or not it matches.
func (p *pkg) stampOn() *carried {
	rels, err := p.rels("_rels/.rels", "")
	if err != nil {
		return nil
	}
	var props string
	for _, r := range rels {
		if strings.HasSuffix(r.Type, "/custom-properties") {
			props = r.Target
		}
	}
	if props == "" {
		return nil
	}
	var x struct {
		Props []struct {
			Name  string `xml:"name,attr"`
			Value string `xml:"lpwstr"`
		} `xml:"property"`
	}
	if err := p.decode(props, &x); err != nil {
		return nil
	}
	want, unsure, early, second := "", "", false, false
	for _, pr := range x.Props {
		if pr.Name == stampName {
			var v string
			v, early = strings.CutPrefix(pr.Value, "v1 ")
			v, second = strings.CutPrefix(v, "v2 ")
			want, unsure, _ = strings.Cut(strings.TrimPrefix(v, stampNow), " ")
		}
	}
	if len(want) != 64 {
		return nil
	}
	return &carried{want: want, unsure: unsure, early: early, legacyModes: early || second}
}

// carried is a stamp as the file has it: want is the fingerprint it is for.
type carried struct {
	want, unsure       string
	early, legacyModes bool
}

// vouches tells whether a stamp is that of the package's parts.
func (p *pkg) vouches(v *carried) bool {
	names, err := p.valueParts(v.early)
	return err == nil && fingerprintOf(names, p.sumOf) == v.want
}

// restamp renews the stamp for a package whose parts change and whose results
// still hold: parts, by lower-cased name, gets the properties that carry it.
func (p *pkg) restamp(parts map[string][]byte, unsure string) error {
	names, err := p.valueParts(false)
	if err != nil {
		return err
	}
	stamp := fingerprint(names, func(n string) []byte {
		if b, ok := parts[strings.ToLower(n)]; ok {
			return b
		}
		b, _ := p.raw(n)
		return b
	})
	rels, _ := p.rels("_rels/.rels", "")
	for _, r := range rels {
		if strings.HasSuffix(r.Type, "/custom-properties") {
			b, err := p.read(r.Target)
			if err != nil {
				return err
			}
			old := p.stampOn()
			parts[strings.ToLower(r.Target)] = stampWith(b, stamp, unsure, stampVersion(old != nil && old.legacyModes))
		}
	}
	return nil
}

var (
	inlineResult = regexp.MustCompile(`(?s)<is\b[^>]*/>|<is\b[^>]*>.*?</is>`)
	valueElem    = regexp.MustCompile(`(?s)<v\s*/>|<v(?:\s[^>]*)?>.*?</v>`)
	typeAttr     = regexp.MustCompile(`\st="[^"]*"`)
	formulaEl    = regexp.MustCompile(`(?s)<f\b[^>]*/>|<f\b[^>]*>.*?</f>`)
	arrayType    = regexp.MustCompile(`^<f\b[^>]*\st="(?:array|dataTable)"`)
	refOfF       = regexp.MustCompile(`^<f\b[^>]*\sref="([^"]+)"`)
)

// rewriteCells passes the cells of a worksheet part that want selects, by
// reference, through fn. It scans the part once, without a regular
// expression: sheets can run to hundreds of megabytes.
func rewriteCells(b []byte, want func(ref string) bool, fn func(cell []byte, ref string) []byte) []byte {
	var out []byte
	last, i := 0, 0
	var place cellCounter
	for {
		j := bytes.Index(b[i:], []byte("<c"))
		if j < 0 {
			break
		}
		start := i + j
		i = start + 2
		if i >= len(b) || b[i] != ' ' && b[i] != '>' && b[i] != '\t' && b[i] != '\n' && b[i] != '\r' {
			continue // <col>, <cfRule>, ...
		}
		k := bytes.IndexByte(b[i:], '>')
		if k < 0 {
			break
		}
		tagEnd := i + k + 1
		tag := b[start:tagEnd]
		if tag[len(tag)-2] == '/' {
			i = tagEnd
			continue // empty cell
		}
		ref := ""
		if a := bytes.Index(tag, []byte(` r="`)); a >= 0 {
			if z := bytes.IndexByte(tag[a+4:], '"'); z >= 0 {
				ref = string(tag[a+4 : a+4+z])
			}
		} else {
			ref = place.of(b, start)
		}
		close := bytes.Index(b[tagEnd:], []byte("</c>"))
		if close < 0 {
			break
		}
		end := tagEnd + close + len("</c>")
		i = end
		if ref == "" || !want(ref) {
			continue
		}
		out = append(out, b[last:start]...)
		out = append(out, fn(b[start:end], ref)...)
		last = end
	}
	if out == nil {
		return b
	}
	return append(out, b[last:]...)
}

// rewriteAside is rewriteCells for a large sheet too, its rows in pieces side by
// side: want and fn are called from several at once.
func rewriteAside(b []byte, want func(ref string) bool, fn func(cell []byte, ref string) []byte) []byte {
	if len(b) < 4*rowsPiece || bytes.Contains(b, []byte("<!")) {
		return rewriteCells(b, want, fn)
	}
	cuts := []int{0}
	for at := rowsPiece; at < len(b); at += rowsPiece {
		j := bytes.Index(b[at:], []byte("<row "))
		if j < 0 {
			break
		}
		at += j
		// Cells that do not say their row take it from the row's own number.
		if e := bytes.IndexByte(b[at:], '>'); e < 0 || !bytes.Contains(b[at:at+e], []byte(` r="`)) {
			return rewriteCells(b, want, fn)
		}
		cuts = append(cuts, at)
	}
	out := make([][]byte, len(cuts))
	inTurn(len(cuts), func(i int) {
		end := len(b)
		if i+1 < len(cuts) {
			end = cuts[i+1]
		}
		out[i] = rewriteCells(b[cuts[i]:end:end], want, fn)
	})
	return bytes.Join(out, nil)
}

// cellCounter gives the place of cells that do not say theirs: next to the
// one before, in the row after the one before, as Excel counts them.
type cellCounter struct{ at, row, col int }

// of is the place of the cell whose tag opens at start, past those asked
// before.
func (p *cellCounter) of(b []byte, start int) string {
	for p.at <= start {
		k := bytes.IndexByte(b[p.at:], '<')
		if k < 0 {
			break
		}
		p.at += k
		e := bytes.IndexByte(b[p.at:], '>')
		if e < 0 {
			break
		}
		tag := b[p.at : p.at+e+1]
		p.at += e + 1
		if len(tag) < 3 {
			continue
		}
		switch at, says := tagAttr(tag, "r"); {
		case bytes.HasPrefix(tag, []byte("<row")) && (len(tag) == 5 || !isLetter(tag[4])):
			p.row, p.col = p.row+1, 0
			if n, err := strconv.Atoi(at); says && err == nil {
				p.row = n
			}
		case tag[1] == 'c' && !isLetter(tag[2]):
			p.col++
			if _, c, ok := grid.ParseCell(at); says && ok {
				p.col = c
			}
		}
	}
	return grid.CellName(p.row, p.col)
}

func isLetter(c byte) bool { return c|0x20 >= 'a' && c|0x20 <= 'z' }

// clearResult keeps the cell, its style and extensions, but not
// an array or data table's cached value (which can be inline text).
func clearResult(head, body []byte) []byte {
	if bytes.Contains(body, []byte("<is")) {
		body = inlineResult.ReplaceAll(body, nil)
	}
	return append(append(vmAttr.ReplaceAll(typeAttr.ReplaceAll(head, nil), nil), valueElem.ReplaceAll(body, nil)...), "</c>"...)
}

// excelize omits empty values on serialization. Restore just the
// cached value, leaving the formula, its metadata and any spill intact.
func restoreBlanks(b []byte, blanks map[string]grid.Kind) []byte {
	return rewriteAside(b, func(ref string) bool { _, ok := blanks[ref]; return ok }, func(m []byte, ref string) []byte {
		loc := formulaEl.FindIndex(m)
		if loc == nil || valueElem.Match(m) {
			return m
		}
		head := m[:bytes.IndexByte(m, '>')]
		out := typeAttr.ReplaceAll(head, nil)
		if blanks[ref] == grid.Text {
			out = append(out, ` t="str"`...)
		}
		out = append(out, m[len(head):loc[1]]...)
		out = append(out, "<v></v>"...)
		return append(out, m[loc[1]:]...)
	})
}

// storeResults writes formula results into a worksheet part: res maps a
// cell to its result, an Empty one meaning none. The other cells of an
// array formula given a result (the rest of its spill range) hold values
// of the old result, and lose them. A result marked Computed is the one
// stored already, written again (see storeAgain): the rest of its
// array holds.)
func storeResults(b []byte, res map[string]grid.Cell) []byte {
	var arrays []grid.Range
	var mu sync.Mutex
	b = rewriteAside(b, func(ref string) bool { _, ok := res[ref]; return ok }, func(m []byte, ref string) []byte {
		out, array := storeResult(m, res[ref])
		if array != nil && !res[ref].Computed {
			mu.Lock()
			arrays = append(arrays, *array)
			mu.Unlock()
		}
		return out
	})
	if len(arrays) == 0 {
		return b
	}
	index := newArrayIndex(arrays)
	inArray := func(ref string) bool {
		if _, ok := res[ref]; ok {
			return false // a spilled value just written
		}
		r, c, _ := grid.ParseCell(ref)
		_, in := index.at(r, c)
		return in
	}
	return rewriteCells(b, inArray, func(m []byte, _ string) []byte {
		if formulaEl.Match(m) {
			return m
		}
		head := m[:bytes.IndexByte(m, '>')+1]
		body := m[len(head) : len(m)-len("</c>")]
		return clearResult(head, body)
	})
}

// storeResult stores v as the result of the formula cell m (a whole <c>
// element); an Empty v removes its result. A multi-cell array formula's
// range comes back too (nil for others): the stored values of its other
// cells no longer hold.
func storeResult(m []byte, v grid.Cell) ([]byte, *grid.Range) {
	head := m[:bytes.IndexByte(m, '>')+1]
	if head[len(head)-2] == '/' {
		return m, nil // no formula in an empty cell
	}
	body := m[len(head) : len(m)-len("</c>")]
	f, rest := plainFormula(body)
	if f == nil {
		if f = formulaEl.Find(body); f == nil {
			return m, nil // no longer a formula
		}
		rest = valueElem.ReplaceAll(bytes.Replace(body, f, nil, 1), nil)
	}
	var array *grid.Range
	if bytes.HasPrefix(f, []byte("<f>")) {
		// one of its own cell
	} else if a := refOfF.FindSubmatch(f); a != nil && arrayType.Match(f) {
		if rg, err := grid.ParseRange(string(a[1])); err == nil && (rg.Rows() > 1 || rg.Cols() > 1) {
			array = &rg
		}
	}
	if bytes.Contains(head, []byte(`t="`)) {
		head = typeAttr.ReplaceAll(head, nil)
	}
	if bytes.Contains(head, []byte(`vm="`)) {
		head = vmAttr.ReplaceAll(head, nil)
	}
	typ, val := "", ""
	switch v.Kind {
	case grid.Number:
		if math.IsNaN(v.Num) || math.IsInf(v.Num, 0) {
			typ, val = "e", "#NUM!"
		} else {
			val = strconv.FormatFloat(v.Num, 'g', -1, 64)
		}
	case grid.Text:
		typ, val = "str", grid.EscapedText(v.Text)
	case grid.Bool:
		typ, val = "b", "0"
		if v.Bool {
			val = "1"
		}
	case grid.Error:
		typ, val = "e", v.Text
	}
	var out bytes.Buffer
	out.Grow(len(head) + len(f) + len(val) + len(rest) + 32)
	if typ != "" {
		out.Write(head[:len(head)-1])
		out.WriteString(` t="` + typ + `">`)
	} else {
		out.Write(head)
	}
	out.Write(f)
	if v.Kind != grid.Empty {
		out.WriteString("<v>")
		xml.EscapeText(&out, []byte(val))
		out.WriteString("</v>")
	}
	out.Write(rest)
	out.WriteString("</c>")
	return out.Bytes(), array
}

// plainFormula is the formula in a cell of nothing but <f>…</f> and <v>…</v>, as nearly all
// are; nil where the formula is to be looked for. rest is what is there besides both: nothing.
func plainFormula(body []byte) (f, rest []byte) {
	if !bytes.HasPrefix(body, []byte("<f>")) {
		return nil, nil
	}
	end := bytes.Index(body, []byte("</f>"))
	if end < 0 {
		return nil, nil
	}
	end += len("</f>")
	v := body[end:]
	if len(v) == 0 {
		return body, nil
	}
	if !bytes.HasPrefix(v, []byte("<v>")) || bytes.Index(v, []byte("</v>")) != len(v)-len("</v>") {
		return nil, nil
	}
	return body[:end], nil
}

var (
	// With or without a namespace prefix: openpyxl writes none.
	// Last, a formula of its own: a newer kind of chart's (chartEx) data.
	chartRef = regexp.MustCompile(`(?s)<(?:\w+:)?(?:numRef|strRef|multiLvlStrRef|datalabelsRange)>.*?</(?:\w+:)?(?:numRef|strRef|multiLvlStrRef|datalabelsRange)>` +
		`|<(?:\w+:)?f(?:\s[^>]*)?>[^<]*</(?:\w+:)?f>`)
	// f, and what Excel 2013 keeps beside it: the cells of a series filtered
	// out, or of the whole of one filtered in part (c15:sqref).
	chartF     = regexp.MustCompile(`(<(?:\w+:)?(?:f|sqref)(?:\s[^>]*)?>)([^<]*)(</(?:\w+:)?(?:f|sqref)>)`)
	chartCache = regexp.MustCompile(`(?s)<(?:\w+:)?(?:numCache|strCache|multiLvlStrCache|dlblRangeCache)\b(?:[^>]*/>|.*?</(?:\w+:)?(?:numCache|strCache|multiLvlStrCache|dlblRangeCache)>)`)
)

// freshCaches brings a chart's data references up to date: their ranges
// follow moved rows and columns, and a reference whose range moved or
// takes in a changed cell loses its cached copy of the data, which Excel
// rebuilds on open, rather than show old numbers.
func freshCaches(b []byte, rewrites []func(string) string, touched *Marks) []byte {
	return chartRef.ReplaceAllFunc(b, func(m []byte) []byte {
		stale := false
		m = chartF.ReplaceAllFunc(m, func(el []byte) []byte {
			g := chartF.FindSubmatch(el)
			f := html.UnescapeString(string(g[2]))
			moved := f
			for _, fn := range rewrites {
				moved = fn(moved)
			}
			for _, r := range formula.Refs(moved) {
				if cells := touched.On(strings.ToLower(r.Sheet)); cells != nil && cells.AnyIn(r.Range) {
					stale = true
				}
			}
			if moved == f {
				return el
			}
			stale = true
			return append(append(append([]byte{}, g[1]...), xmlEscape(moved)...), g[3]...)
		})
		if stale {
			m = chartCache.ReplaceAll(m, nil)
		}
		return m
	})
}
