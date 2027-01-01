package xlsx

import (
	"archive/zip"
	"bytes"
	"cmp"
	"encoding/xml"
	"fmt"
	"html"
	"path"
	"regexp"
	"runtime"
	"slices"
	"strconv"
	"strings"
	"unicode/utf16"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Excel refuses a whole workbook for one thing in it: a formula it cannot
// load, an error stored in a form it does not know, a cell out of order.
// Refusals finds what desktop Excel was seen to refuse (docs/excel-findings.md,
// part 1; scripts/oracle/excel/refusals.go), in any program's file, and
// guard, which every save passes (writeAtomic), keeps sheets from adding any
// of it, whatever command made the file.

// Refusal is something in a file Excel refuses the file for.
type Refusal struct {
	Sheet    string `json:"sheet,omitempty"`
	Row, Col int    `json:"-"` // 0: not a cell
	Where    string `json:"where"`
	Why      string `json:"why"`
	Do       string `json:"do"`
	kind     string // of refusal, and what it is about: how two versions of a file compare
	what     string
	part     string
	code     string // an error stored as it is
	formula  bool   // the cell holds a formula
}

// Fixable tells whether the file can be given another form of the same
// content, which Excel opens.
func (r Refusal) Fixable() bool {
	return r.kind == "chain" || r.kind == "packing" || r.code != "" && (r.formula || errorTypes[r.code] != 0)
}

// Packing tells whether it is about how the file is packed, and nothing it holds.
func (r Refusal) Packing() bool { return r.kind == "packing" }

func (r Refusal) String() string { return r.Where + ": " + r.Why }

// classicErrors are the errors Excel stores as they are.
var classicErrors = map[string]bool{"#NULL!": true, "#DIV/0!": true, "#VALUE!": true, "#REF!": true, "#NAME?": true, "#NUM!": true, "#N/A": true, "#GETTING_DATA": true, "#BUSY!": true}

// opening is a package looked through for what Excel refuses.
type opening struct {
	p      *pkg
	zr     *zip.Reader
	sheets map[string]string // name → part
	wbPath string
	rels   []xRel // the workbook's
	early  map[string]chan []byte
	known  map[uint32][]byte // parts at hand, by CRC
	// noChain passes the calculation chain by: it takes a look at every cell.
	noChain bool
}

// unpackedSize is how much room a part takes. Its size is the file's word, taken as far as
// what is packed can hold: no more than 1032 times itself. (Room found too small is made twice
// as large, and for a while there are both.)
func unpackedSize(f *zip.File) uint64 {
	if f.CompressedSize64 >= 1<<40 {
		return min(f.UncompressedSize64, 1<<28)
	}
	return min(f.UncompressedSize64, f.CompressedSize64*1032+64)
}

// inflate is a part's content, nil when it cannot be read.
func inflate(f *zip.File) []byte {
	r, err := f.Open()
	if err != nil {
		return nil
	}
	defer r.Close()
	buf := bytes.NewBuffer(make([]byte, 0, unpackedSize(f)+bytes.MinRead))
	if _, err := buf.ReadFrom(r); err != nil {
		return nil
	}
	return buf.Bytes()
}

// readEarly starts to read the largest sheet that is not the same in another
// version of the file, while that one is looked through.
func (o *opening) readEarly(other *opening) {
	var big *zip.File
	for _, part := range o.sheets {
		f, g := o.file(part), other.file(part)
		if f != nil && (g == nil || f.CRC32 != g.CRC32) && (big == nil || f.UncompressedSize64 > big.UncompressedSize64) {
			big = f
		}
	}
	if big == nil || big.UncompressedSize64 < 1<<20 {
		return
	}
	if o.known[big.CRC32] != nil {
		return
	}
	c := make(chan []byte, 1)
	o.early = map[string]chan []byte{strings.ToLower(big.Name): c}
	fault.Go("unpacking the largest sheet", func() { c <- inflate(big) }, func(*fault.Fault) { close(c) })
}

func openPackage(data []byte) (*opening, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	o := &opening{zr: zr, p: &pkg{files: map[string]*zip.File{}}}
	for _, f := range zr.File {
		o.p.files[strings.ToLower(f.Name)] = f
	}
	var relsPath string
	if o.wbPath, relsPath, o.sheets, err = o.p.workbookParts(); err != nil {
		return nil, err
	}
	o.rels, err = o.p.rels(relsPath, path.Dir(o.wbPath))
	return o, err
}

// rel is the workbook's part of a relationship type, by the type's end.
func (o *opening) rel(suffix string) string {
	for _, r := range o.rels {
		if strings.HasSuffix(r.Type, suffix) {
			return r.Target
		}
	}
	return ""
}

func (o *opening) file(part string) *zip.File {
	return o.p.files[strings.ToLower(strings.TrimPrefix(part, "/"))]
}

// seenPart is what was found in a part of another version of the file, which
// a part the same to the byte need not be read again for.
type seenPart struct {
	crc  uint32
	size uint64
	ctx  string
	list []Refusal
	data []byte // a sheet, for differing
}

// Refusals lists what Excel would refuse a file for, as far as it was seen
// to: an empty list is no promise that it opens.
func Refusals(data []byte) ([]Refusal, error) {
	o, err := openPackage(data)
	if err != nil {
		return nil, err
	}
	return o.refusals(map[string]seenPart{}), nil
}

// counts are how many styles and pieces of metadata a cell can name; styles is
// -1 where that is not known.
func (o *opening) counts() (styles, metas int) {
	styles = -1
	if b, err := o.p.read(o.rel("/styles")); err == nil {
		b, _ = unprefix(b)
		styles = countIn(b, "cellXfs", "xf")
	}
	if b, err := o.p.read(o.rel("/sheetMetadata")); err == nil {
		b, _ = unprefix(b)
		metas = max(0, countIn(b, "valueMetadata", "bk"))
	}
	return styles, metas
}

func (o *opening) refusals(seen map[string]seenPart) []Refusal {
	var out []Refusal
	for _, f := range o.zr.File {
		if versionless(&f.FileHeader) && !isFolder(f.Name) {
			out = append(out, Refusal{Where: f.Name, kind: "packing", part: f.Name,
				Why: "it does not say which version of zip unpacks it",
				Do:  "any change with sheets packs it as it should be"})
			break
		}
	}
	each := func(part, ctx string, find func([]byte) []Refusal) {
		f := o.file(part)
		if f == nil {
			return
		}
		key := strings.ToLower(f.Name)
		if s, ok := seen[key]; ok && s.crc == f.CRC32 && s.size == f.UncompressedSize64 && s.ctx == ctx {
			out = append(out, s.list...)
			return
		}
		var b []byte
		if known := o.known[f.CRC32]; uint64(len(known)) == f.UncompressedSize64 {
			b = known
		}
		if b != nil {
		} else if early, ok := o.early[key]; ok {
			if b = <-early; b == nil {
				b = inflate(f)
			}
		} else {
			b = inflate(f)
		}
		if b == nil {
			return
		}
		b, _ = unprefix(b)
		var list []Refusal
		if s, ok := seen[key]; ok && len(s.list) == 0 {
			list = find(differing(b, s.data))
		} else {
			list = find(b)
		}
		seen[key] = seenPart{f.CRC32, f.UncompressedSize64, ctx, list, b}
		out = append(out, list...)
	}
	styles, metas := o.counts()
	names := make([]string, 0, len(o.sheets))
	for n := range o.sheets {
		names = append(names, n)
	}
	slices.Sort(names)
	for _, name := range names {
		part := o.sheets[name]
		each(part, fmt.Sprint(name, styles, metas), func(b []byte) []Refusal {
			s := &sheetScan{sheet: name, part: part, styles: styles, metas: metas}
			s.scan(b)
			return s.out
		})
		for _, t := range o.p.sheetParts(part).tables {
			each(t.part, name, func([]byte) []Refusal {
				if _, _, cell := grid.ParseCell(t.name); !cell {
					return nil
				}
				return []Refusal{{Sheet: name, Where: "table " + t.name, kind: "table", what: t.name, part: t.part,
					Why: "a table's name cannot read as a cell's address", Do: "rename the table"}}
			})
		}
	}
	each(o.wbPath, "", func(b []byte) []Refusal {
		var list []Refusal
		for _, m := range definedNameEl.FindAllSubmatch(plainTags(b), -1) { // a record's comment can hold a bare >
			name, text := html.UnescapeString(string(m[2])), html.UnescapeString(string(m[3]))
			if err := formula.Loadable(text); err != nil {
				list = append(list, Refusal{Where: "name " + name, kind: "formula", what: text, part: o.wbPath,
					Why: "Excel cannot load =" + brief(text) + ": " + err.Error(), Do: "define the name again or delete it"})
			}
		}
		return list
	})
	if f := o.file(o.wbPath); f != nil {
		if b, _ := unprefix(seen[strings.ToLower(f.Name)].data); len(namesOpened.FindAllIndex(b, 2)) > 1 {
			out = append(out, Refusal{Where: "the workbook's names", kind: "names", part: o.wbPath,
				Why: "it has two lists of names", Do: "make them one <definedNames> in " + o.wbPath})
		}
	}
	if !o.noChain {
		out = append(out, o.chain(func(part string) []byte {
			if f := o.file(part); f != nil {
				return seen[strings.ToLower(f.Name)].data
			}
			return nil
		})...)
	}
	return out
}

// unprefix gives a part whose elements are written with a prefix
// (<x:worksheet xmlns:x="…">) as Excel writes it, without: what looks through a
// part, or changes it, reads it so. Another part comes back as it is. ok is
// false when the part gives names without a prefix a meaning of their own:
// then this is one to look at, not to store.
func unprefix(b []byte) (out []byte, ok bool) {
	for i := 0; ; {
		k := bytes.IndexByte(b[i:], '<')
		if k < 0 || i+k+1 >= len(b) {
			return b, true
		}
		i += k
		if b[i+1] == '?' || b[i+1] == '!' {
			i++
			continue
		}
		end := bytes.IndexByte(b[i:], '>')
		if end < 0 {
			return b, true
		}
		root := b[i : i+end+1]
		name := root[1 : 1+bytes.IndexAny(root[1:], " \t\r\n/>")]
		p, _, prefixed := bytes.Cut(name, []byte(":"))
		if !prefixed {
			return b, true
		}
		_, own := tagAttr(root, "xmlns")
		prefix := string(p) + ":"
		head := bytes.Replace(root, []byte("xmlns:"+string(p)+"="), []byte("xmlns="), 1)
		out = append(append(bytes.Clone(b[:i]), head...), b[i+end+1:]...)
		out = bytes.ReplaceAll(bytes.ReplaceAll(out, []byte("<"+prefix), []byte("<")), []byte("</"+prefix), []byte("</"))
		return out, !own
	}
}

// countIn counts the items of a list element, -1 without one.
func countIn(b []byte, list, item string) int {
	i := bytes.Index(b, []byte("<"+list))
	if i < 0 {
		return -1
	}
	b = b[i:]
	if j := bytes.Index(b, []byte("</"+list)); j >= 0 {
		b = b[:j]
	} else {
		return 0
	}
	n := 0
	for _, end := range []string{" ", ">", "/"} {
		n += bytes.Count(b, []byte("<"+item+end))
	}
	return n
}

func brief(f string) string {
	if r := []rune(f); len(r) > 60 {
		return string(r[:57]) + "..."
	}
	return f
}

// sheetScan looks through a worksheet part once, without decoding the XML:
// it runs on every save.
type sheetScan struct {
	sheet, part   string
	styles, metas int
	row, col      int
	first, last   int // rows seen: the first, and the furthest
	end           int // where it stopped
	out           []Refusal
}

func (s *sheetScan) add(r Refusal) {
	r.Sheet, r.part = s.sheet, s.part
	if r.Row > 0 {
		r.Where = grid.FormatRef(s.sheet, grid.Range{R1: r.Row, C1: r.Col, R2: r.Row, C2: r.Col})
	} else if r.Where != "" {
		r.Where = grid.QuoteSheet(s.sheet) + "!" + r.Where
	} else {
		r.Where = "sheet " + s.sheet
	}
	s.out = append(s.out, r)
}

func tagAttr(tag []byte, name string) (string, bool) {
	for i := 0; ; {
		j := bytes.Index(tag[i:], []byte(name))
		if j < 0 {
			return "", false
		}
		i += j + len(name)
		if tag[i-len(name)-1] != ' ' && tag[i-len(name)-1] != '\n' && tag[i-len(name)-1] != '\t' || i+1 >= len(tag) || tag[i] != '=' {
			continue
		}
		q := tag[i+1]
		k := bytes.IndexByte(tag[i+2:], q)
		if k < 0 {
			return "", false
		}
		return string(tag[i+2 : i+2+k]), true
	}
}

func (s *sheetScan) scan(b []byte) {
	i := bytes.Index(b, []byte("<sheetData"))
	if i < 0 {
		return
	}
	// The rows of a large sheet, in parts side by side.
	cuts := []int{i}
	if n := min(runtime.GOMAXPROCS(0), 8); len(b) > 4<<20 {
		for k := 1; k < n; k++ {
			at := i + (len(b)-i)/n*k
			j := bytes.Index(b[at:min(len(b), at+1<<20)], []byte("<row "))
			if j < 0 || at+j <= cuts[len(cuts)-1] {
				break
			}
			// A row that does not say its number is counted from the first.
			at += j
			if e := bytes.IndexByte(b[at:], '>'); e < 0 || !bytes.Contains(b[at:at+e], []byte(` r="`)) {
				break
			}
			cuts = append(cuts, at)
		}
	}
	parts := make([]*sheetScan, len(cuts))
	var wg fault.Group
	for k := range cuts {
		to := len(b)
		if k+1 < len(cuts) {
			to = cuts[k+1]
		}
		parts[k] = &sheetScan{sheet: s.sheet, part: s.part, styles: s.styles, metas: s.metas}
		wg.Go("checking rows", func() { parts[k].rows(b[:to], cuts[k]) })
	}
	wg.Wait()
	last, end := 0, len(b)
	for _, p := range parts {
		if p.first > 0 && p.first < last {
			p.add(outOfOrder(p.first, last))
		}
		s.out = append(s.out, p.out...)
		last, end = max(last, p.last), p.end
	}
	s.tail(b[min(end, len(b)):])
}

func outOfOrder(row, last int) Refusal {
	return Refusal{Where: fmt.Sprintf("%d:%d", row, row), kind: "order",
		Why: fmt.Sprintf("row %d is stored after row %d", row, last), Do: "write the rows in order"}
}

// rows looks through b's rows from i on.
func (s *sheetScan) rows(b []byte, i int) {
	defer func() { s.end = i }()
	for i < len(b) {
		k := bytes.IndexByte(b[i:], '<')
		if k < 0 || i+k+4 >= len(b) {
			break
		}
		i += k
		t := b[i:]
		if t[1] == '/' && bytes.HasPrefix(t, []byte("</sheetData")) {
			break
		}
		e := bytes.IndexByte(t, '>')
		if e < 0 {
			return
		}
		tag := t[:e+1]
		i += e + 1
		switch {
		case bytes.HasPrefix(tag, []byte("<row")):
			s.row, s.col = s.row+1, 0
			if v, ok := tagAttr(tag, "r"); ok {
				s.row, _ = strconv.Atoi(v)
			}
			if s.row > grid.MaxRows {
				s.add(Refusal{Where: fmt.Sprintf("%d:%d", s.row, s.row), kind: "beyond", Why: "a sheet ends at row 1,048,576", Do: "make room at the end of the sheet first"})
			}
			if s.row < s.last {
				s.add(outOfOrder(s.row, s.last))
			}
			if s.first == 0 {
				s.first = s.row
			}
			s.last = max(s.last, s.row)
		case tag[1] == 'c' && (tag[2] == ' ' || tag[2] == '>' || tag[2] == '/' || tag[2] == '\n'):
			var body []byte
			if tag[len(tag)-2] != '/' {
				z := bytes.Index(b[i:], []byte("</c>"))
				if z < 0 {
					return
				}
				body = b[i : i+z]
				i += z + 4
			}
			s.cell(tag, body)
		}
	}
}

func (s *sheetScan) cell(tag, body []byte) {
	before := s.col
	s.col++
	var typ, vm string
	// The attributes, in one pass.
	for i := 2; i < len(tag); {
		for i < len(tag) && (tag[i] == ' ' || tag[i] == '\n' || tag[i] == '\t' || tag[i] == '\r') {
			i++
		}
		q := bytes.IndexByte(tag[i:], '=')
		if q < 0 || i+q+2 > len(tag) {
			break
		}
		name := tag[i : i+q]
		i += q + 1
		end := bytes.IndexByte(tag[i+1:], tag[i])
		if end < 0 {
			break
		}
		v := tag[i+1 : i+1+end]
		i += end + 2
		switch string(name) {
		case "r":
			if r, c, ok := grid.ParseCell(string(v)); ok {
				if r == s.row && c <= before {
					s.add(Refusal{Row: r, Col: c, kind: "order", Why: "the cell is stored twice, or after one to its right", Do: "write each row's cells once, in order"})
				}
				s.col = c
			} else if v = bytes.TrimLeft(v, "ABCDEFGHIJKLMNOPQRSTUVWXYZ"); len(v) > 0 && s.row <= grid.MaxRows {
				s.add(Refusal{Where: fmt.Sprintf("%d:%d", s.row, s.row), kind: "beyond", Why: "it has a cell past column XFD, the last", Do: "make room at the end of the sheet first"})
			}
		case "s":
			if n, err := strconv.Atoi(string(v)); s.styles >= 0 && (err != nil || n >= s.styles) {
				s.add(Refusal{Row: s.row, Col: s.col, kind: "style", what: string(v), Why: "its style, " + string(v) + ", is not in the workbook", Do: "give the cell a style the workbook has"})
			}
		case "t":
			typ = string(v)
		case "vm":
			vm = string(v)
		}
	}
	if vm != "" && !inList(vm, s.metas) {
		s.add(Refusal{Row: s.row, Col: s.col, kind: "metadata", Why: "its value metadata, " + vm + ", is not in the workbook", Do: "remove the vm attribute, or enter the cell again"})
	}
	if len(body) == 0 {
		return
	}
	var f []byte
	if i := bytes.Index(body, []byte("<f")); i >= 0 {
		if e := bytes.IndexByte(body[i:], '>'); e > 0 && body[i+e-1] != '/' {
			f = body[i+e+1:]
			if z := bytes.Index(f, []byte("</f>")); z >= 0 {
				f = f[:z]
			}
		}
	}
	if len(f) > 0 {
		text := string(f)
		if bytes.IndexByte(f, '&') >= 0 {
			text = html.UnescapeString(text)
		}
		if err := formula.Loadable(text); err != nil {
			s.add(Refusal{Row: s.row, Col: s.col, kind: "formula", what: text, formula: true,
				Why: "Excel cannot load =" + brief(formula.ShowAt(formula.FromFile(text))) + ": " + err.Error(), Do: "enter another formula there, or clear the cell"})
		}
	}
	if typ == "inlineStr" {
		if len(body) > maxCellText {
			var is struct {
				T []string `xml:"t"`
				R []string `xml:"r>t"`
			}
			xml.Unmarshal([]byte("<is>"+string(bytes.TrimSuffix(bytes.TrimPrefix(body, []byte("<is>")), []byte("</is>")))+"</is>"), &is)
			if n := len(utf16.Encode([]rune(grid.UnescapedText(strings.Join(append(is.T, is.R...), ""))))); n > maxCellText {
				s.add(Refusal{Row: s.row, Col: s.col, kind: "text", Why: fmt.Sprintf("its text has %d characters, above the 32,767 a cell can hold", n), Do: "shorten it, or split it over cells"})
			}
		}
		return
	}
	i := bytes.Index(body, []byte("<v"))
	if i < 0 {
		return
	}
	v := body[i:]
	e := bytes.IndexByte(v, '>')
	if e < 0 || v[e-1] == '/' {
		return
	}
	v = v[e+1:]
	if z := bytes.Index(v, []byte("</v>")); z >= 0 {
		v = v[:z]
	}
	v = bytes.TrimSpace(v)
	bad := func(kind, why, do string) {
		s.add(Refusal{Row: s.row, Col: s.col, kind: kind, what: string(v), Why: why, Do: do})
	}
	switch typ {
	case "e":
		if code := string(v); code != "" && !classicErrors[code] {
			s.add(Refusal{Row: s.row, Col: s.col, kind: "error", what: code, code: code, formula: bytes.Contains(body, []byte("<f")),
				Why: code + " is stored as it is, where Excel stores #VALUE! and keeps the error beside it",
				Do:  "sheets check --fix, which stores it as Excel does"})
			if r := &s.out[len(s.out)-1]; !r.Fixable() {
				r.Do = "enter the cell again"
			}
		}
	case "b":
		if x := string(v); x != "" && x != "0" && x != "1" && x != "true" && x != "false" {
			bad("value", "it stores the boolean "+brief(x)+", which is neither 0 nor 1", "enter TRUE or FALSE")
		}
	case "", "n":
		for _, c := range v {
			if c >= '0' && c <= '9' || c == '.' || c == '-' || c == '+' || c == 'E' || c == 'e' {
				continue
			}
			bad("value", "it stores the number "+brief(string(v))+", which is none", "enter a number, or text as text")
			break
		}
	}
}

// inList tells whether an index from 1 stands in a list of n (0: none).
func inList(v string, n int) bool {
	i, err := strconv.Atoi(v)
	return err != nil || i <= n
}

const maxCellText = 32767

// checkText refuses a text longer than a cell can hold.
func checkText(s string) error {
	if len(s) <= maxCellText {
		return nil
	}
	if n := len(utf16.Encode([]rune(s))); n > maxCellText {
		return fmt.Errorf("the text has %s characters, above the 32,767 a cell can hold: shorten it, or split it over cells", grid.FormatNumber(float64(n)))
	}
	return nil
}

var ruleFormula = regexp.MustCompile(`<(formula|formula1|formula2)>([^<]*)</`)

// tail looks through what follows the cells: merges, conditional formats
// and validations.
func (s *sheetScan) tail(b []byte) {
	var ms []grid.Range
	for i := 0; ; {
		j := bytes.Index(b[i:], []byte("<mergeCell "))
		if j < 0 {
			break
		}
		i += j + 10
		e := bytes.IndexByte(b[i:], '>')
		if e < 0 {
			break
		}
		if v, ok := tagAttr(b[i:i+e], "ref"); ok {
			if r, err := grid.ParseRange(v); err != nil || r.R2 > grid.MaxRows || r.C2 > grid.MaxCols {
				s.add(Refusal{Where: v, kind: "beyond", what: v, Why: "merged cells go past the end of the sheet", Do: "make room at the end of the sheet first"})
			} else {
				ms = append(ms, r)
			}
		}
	}
	slices.SortFunc(ms, func(x, y grid.Range) int { return cmp.Or(cmp.Compare(x.R1, y.R1), cmp.Compare(x.C1, y.C1)) })
	var open []grid.Range
	for _, m := range ms {
		open = slices.DeleteFunc(open, func(o grid.Range) bool { return o.R2 < m.R1 })
		for _, o := range open {
			if o.C1 <= m.C2 && m.C1 <= o.C2 {
				s.add(Refusal{Where: m.String(), kind: "merge", what: m.String(), Why: "the merged cells " + o.String() + " and " + m.String() + " overlap", Do: "unmerge one of them"})
				break
			}
		}
		open = append(open, m)
	}
	for i := 0; ; {
		j := bytes.Index(b[i:], []byte("<formula"))
		if j < 0 {
			return
		}
		i += j
		m := ruleFormula.FindSubmatch(b[i:min(len(b), i+40000)])
		at := i
		i += 8
		if m == nil {
			continue
		}
		text := html.UnescapeString(string(m[2]))
		err := formula.Loadable(text)
		if err == nil || bytes.HasPrefix(b[at:], m[0]) == false {
			continue
		}
		kind, el := "conditional format", "<conditionalFormatting"
		if string(m[1]) != "formula" {
			kind, el = "validation", "<dataValidation "
		}
		where := ""
		if k := bytes.LastIndex(b[:at], []byte(el)); k >= 0 {
			if e := bytes.IndexByte(b[k:], '>'); e > 0 {
				where, _ = tagAttr(b[k:k+e], "sqref")
			}
		}
		s.add(Refusal{Where: where, kind: "formula", what: text,
			Why: "Excel cannot load the " + kind + "'s formula =" + brief(formula.ShowAt(formula.FromFile(text))) + ": " + err.Error(), Do: "write the " + kind + " again, or clear it"})
	}
}

// Guard is what every save passes, for who holds a workbook: the file to keep,
// and a note on what Excel already refused before.
func Guard(before, after []byte) (out []byte, note string, err error) {
	out, _, err = guardSaying("", before, after, nil, false, func(_, s string) { note = s })
	return out, note, err
}

// Guarded is Guard for two versions of a held workbook, before nil for a new
// one. What is found stays known of them, so that the next version is looked
// through only where it is another.
func Guarded(before, after *State) (out *State, note string, err error) {
	var was []byte
	if before != nil {
		if was, err = before.now(); err != nil {
			return nil, "", err
		}
	}
	now, err := after.now()
	if err != nil {
		return nil, "", err
	}
	fault.Go("reading the cells next", func() { _ = after.ahead() }, func(*fault.Fault) {}) // the program asks for them next, and waits the less; Grid says what is wrong
	known := looseParts(now)
	fixed, clean, err := guardSaying("", was, now, known, before.isSound(), func(_, s string) { note = s })
	if err != nil {
		return nil, "", err
	}
	if !sameBytes(fixed, now) {
		return newLoose(fixed), note, nil
	}
	if clean {
		after.mu.Lock()
		after.sound = true
		after.mu.Unlock()
	}
	return after, note, nil
}

func (st *State) isSound() bool {
	if st == nil {
		return false
	}
	st.mu.Lock()
	defer st.mu.Unlock()
	return st.sound
}

// Opening, when set, is told what a save did about what Excel refuses in a
// file that held some of it before. The CLI warns with it.
var Opening func(path, note string)

// guard passes a file on its way to disk, before being what stands there
// (nil for a new file). An error stored as it is gets the form Excel gives
// it. What else Excel refuses, and the file did not hold before, stops the
// save, and the file stays as it was.
//
// known are parts of either whose content the caller has at hand, by their
// CRC: a sheet of 150,000 rows takes longer to inflate than to look through.
func guard(name string, before, after []byte, known map[uint32][]byte) ([]byte, error) {
	out, _, err := guardSaying(name, before, after, known, false, Opening)
	return out, err
}

// guardSaying is guard; sound, where before is known to hold nothing Excel
// refuses. clean tells that of after.
func guardSaying(name string, before, after []byte, known map[uint32][]byte, sound bool, say func(path, note string)) (out []byte, clean bool, err error) {
	switch strings.ToLower(path.Ext(name)) {
	case ".csv", ".tsv":
		return after, false, nil
	}
	out, clean, err = guardParts(name, before, after, known, sound, say, true)
	if err == nil {
		err = verifyChange(before, out, func(note string) {
			if say != nil {
				say(name, note)
			}
		})
	}
	if err != nil {
		return nil, false, err
	}
	return out, clean, nil
}

// A rowless workbook cannot tell us which shared strings are still in use.
func guardParts(name string, before, after []byte, known map[uint32][]byte, sound bool, say func(path, note string), complete bool) (out []byte, clean bool, err error) {
	o, err := openPackage(after)
	if err != nil {
		return after, false, nil // no workbook: not for this to say
	}
	if complete && !sameBytes(before, after) {
		original := after
		after, err = o.cleanDeleted(before, after, func(note string) {
			if say != nil {
				say(name, note)
			}
		})
		if err != nil {
			return nil, false, err
		}
		if !sameBytes(after, original) {
			o, err = openPackage(after)
			if err != nil {
				return nil, false, err
			}
		}
	}
	o.known = known
	var had []Refusal
	var was *opening
	if before != nil {
		if was, err = openPackage(before); err == nil {
			was.known = known
			// It is left out of what is saved, right or wrong. Saying that it
			// was wrong takes a fifth longer, so a large file goes without.
			was.noChain = o.rel(chainRel) == "" && len(before) > 1<<20
			if !sound {
				was.readEarly(o)
			}
		} else {
			was = nil
		}
	}
	seen := map[string]seenPart{}
	if was != nil && sound {
		o.passOver(was, seen)
		was = nil
	}
	has := o.refusals(seen)
	if was != nil {
		had = was.refusals(seen)
	}
	if len(has) == 0 {
		if len(had) > 0 && say != nil {
			say(name, "Excel would not open this file before this change: "+had[0].String()+". Nothing it is known to refuse is left in it")
		}
		return after, true, nil
	}
	fixed, left, err := storeErrors(after, o, has, seen)
	if err != nil {
		return nil, false, err
	}
	if added := newRefusals(had, left); len(added) > 0 {
		r := added[0]
		more := ""
		if len(added) > 1 {
			more = fmt.Sprintf(" (and %d more)", len(added)-1)
		}
		return nil, false, fmt.Errorf("Excel would not open the file this would save: %s%s. Nothing was saved, and the file is as it was. What to do: %s", r, more, r.Do)
	}
	if len(had) > 0 && say != nil {
		if len(left) > 0 {
			say(name, fmt.Sprintf("Excel would not open this file before this change, and still will not: %s. What to do: %s%s", left[0], left[0].Do,
				map[bool]string{true: fmt.Sprintf(" (and %d more: sheets check lists them)", len(left)-1)}[len(left) > 1]))
		} else {
			say(name, "Excel would not open this file before this change: "+had[0].String()+". Nothing it is known to refuse is left in it")
		}
	}
	return fixed, false, nil
}

// passOver notes the parts a sound version of the file has too: nothing is to
// be found in them. A sheet's cells may use fewer styles than there are now, not
// more.
func (o *opening) passOver(was *opening, seen map[string]seenPart) {
	if o.rel(chainRel) != "" {
		return // it is held against the cells of every sheet
	}
	s0, m0 := was.counts()
	s1, m1 := o.counts()
	if s1 < s0 || m1 < m0 {
		return
	}
	note := func(part, ctx string) {
		if f, g := was.file(part), o.file(part); f != nil && g != nil {
			seen[strings.ToLower(f.Name)] = seenPart{crc: f.CRC32, size: f.UncompressedSize64, ctx: ctx}
		}
	}
	for name, part := range was.sheets {
		if o.sheets[name] == part {
			note(part, fmt.Sprint(name, s1, m1))
		}
	}
}

// newRefusals lists the refusals a change added: more of a kind than there
// were, those not there before first.
func newRefusals(had, has []Refusal) []Refusal {
	count, was := map[string]int{}, map[string]int{}
	for _, r := range had {
		count[r.kind]++
		was[r.kind+"\x00"+r.what]++
	}
	byKind := map[string][]Refusal{}
	var kinds []string
	for _, r := range has {
		if byKind[r.kind] == nil {
			kinds = append(kinds, r.kind)
		}
		byKind[r.kind] = append(byKind[r.kind], r)
	}
	var out []Refusal
	for _, k := range kinds {
		n := len(byKind[k]) - count[k]
		if n <= 0 {
			continue
		}
		var fresh, same []Refusal
		for _, r := range byKind[k] {
			if id := k + "\x00" + r.what; was[id] > 0 {
				was[id]--
				same = append(same, r)
			} else {
				fresh = append(fresh, r)
			}
		}
		out = append(out, append(fresh, same...)[:n]...)
	}
	return out
}

// differing is a sheet without the rows another version of it, in which
// Excel refuses nothing, has too: what is refused in it is in the rest. A
// whole row is kept on each side, for its order. The sheet is given back as it
// is when it is not written plainly.
func differing(b, other []byte) []byte {
	from := bytes.Index(b, []byte("<sheetData>"))
	to := bytes.Index(b, []byte("</sheetData>"))
	if from < 0 || to < 0 {
		return b
	}
	from += len("<sheetData>")
	lo, n := 0, min(len(b), len(other))
	for lo+4096 <= n && bytes.Equal(b[lo:lo+4096], other[lo:lo+4096]) {
		lo += 4096
	}
	hi := 0 // from the end
	for hi+4096 <= n-lo && bytes.Equal(b[len(b)-hi-4096:len(b)-hi], other[len(other)-hi-4096:len(other)-hi]) {
		hi += 4096
	}
	start, end := from, to
	if lo > from {
		if i := bytes.LastIndex(b[from:min(lo, to)], []byte("<row ")); i > 0 {
			if i = bytes.LastIndex(b[from:from+i], []byte("<row ")); i > 0 {
				start = from + i
			}
		}
	}
	if at := len(b) - hi; at < to {
		if i := bytes.Index(b[max(at, start):to], []byte("</row>")); i >= 0 {
			i += max(at, start) + len("</row>")
			if j := bytes.Index(b[i:to], []byte("</row>")); j >= 0 {
				end = i + j + len("</row>")
			}
		}
	}
	if start >= end || start == from && end == to {
		return b
	}
	// Rows that do not say their number are counted from the first.
	if head := b[start:min(len(b), start+200)]; !bytes.Contains(head[:max(0, bytes.IndexByte(head, '>'))], []byte(` r="`)) {
		return b
	}
	out := make([]byte, 0, from+end-start+len(b)-to)
	return append(append(append(out, b[:from]...), b[start:end]...), b[to:]...)
}

// rezip writes a package again with some parts changed or added; the rest
// are copied as they are.
func (o *opening) rezip(parts map[string][]byte) ([]byte, error) {
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	put := func(name string, b []byte) error {
		w, err := zw.CreateHeader(&zip.FileHeader{Name: name, Method: zip.Deflate})
		if err == nil {
			_, err = w.Write(b)
		}
		return err
	}
	done := map[string]bool{}
	for _, f := range o.zr.File {
		k := strings.ToLower(f.Name)
		if b, ok := parts[k]; ok {
			done[k] = true
			if b == nil {
				continue // left out
			}
			if err := put(f.Name, b); err != nil {
				return nil, err
			}
		} else if err := copyRaw(zw, f); err != nil {
			return nil, err
		}
	}
	var add []string
	for k := range parts {
		if !done[k] {
			add = append(add, k)
		}
	}
	slices.Sort(add)
	for _, k := range add {
		if err := put(partCase(k), parts[k]); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}
