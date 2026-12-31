package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"io"
	"math"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/style"
)

// EntryCheck is for one editor. Decode the cached layouts at most once.
type EntryCheck struct{ layouts map[string]*layout }

// Same proves that typing an ordinary constant would leave the
// original cell alone. On a first edit even an empty save can change
// the XML of another producer. Leave tables (which can grow), arrays
// and rich cells to the comparison after saving. Always run Set
// itself too, for its checks including protected pivot output.
func (p *EntryCheck) Same(ed interface{ Workbook() *grid.Workbook }, sheet string, row, col int, v input.Value) bool {
	if v.Formula != "" || v.Kind == grid.Error {
		return false
	}
	wb := ed.Workbook()
	s := wb.Sheet(sheet)
	if s == nil || len(s.Tables)+len(s.Arrays)+len(s.Spills)+len(s.WhatIf) != 0 {
		return false
	}
	c := s.Get(row, col)
	if wb.Date1904 {
		v = in1904(v, true)
	}
	want := grid.Cell{Kind: v.Kind, Text: v.Text, Num: v.Num, Bool: v.Bool, Fmt: c.Fmt}
	if c != want || math.Float64bits(c.Num) != math.Float64bits(v.Num) {
		return false
	}
	// No cell is being filled for the first time, so neither editor
	// inherits a look. General keeps the existing style (xfs.keeps),
	// even under a styled column. For a value bringing its own format
	// require that exact number code, not just a matching display.
	if v.Fmt.Kind != grid.General {
		was := wb.FormatOf(&c)
		if v.Kind != grid.Number || was.Code == "" || was.Kind == grid.TextFmt || was.Code != style.NumFmt(v.Fmt, false) {
			return false
		}
	}
	if p.layouts == nil {
		switch e := ed.(type) {
		case *Editor:
			p.layouts = e.layouts
		case *Auto:
			if e.e != nil {
				p.layouts = e.e.layouts
			} else {
				p.layouts = e.s.laid()
			}
		default:
			return false
		}
	}
	l := p.layouts[sheet]
	return l != nil && !l.extra && !l.valueMeta && l.extension == ""
}

// SameSave reports that writing after would leave the file as it stands.
// A missing file is not an empty one. For a workbook compare *all* parts,
// not a summary of the cells an editor wrote: a rule, a stored result or
// a change of view is a change too. ZIP order and compression are not.
// A difference in size or checksum can rule equality out, never prove it.
func SameSave(path string, before, after []byte) bool {
	if before == nil {
		return false
	}
	if bytes.Equal(before, after) {
		return true
	}
	switch strings.ToLower(filepath.Ext(path)) {
	case ".xlsx", ".xlsm", ".xltx", ".xltm":
	default:
		return false
	}
	return sameParts(before, after, nil)
}

// Beside the rows, this is only a cheap way of ruling equality out:
// a stamp covers the rows, which have not been written yet.
func sameParts(before, after []byte, base *State) bool {
	beside := base != nil
	unpack := func(data []byte) *pkg {
		zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
		if err != nil || unpacks(zr, len(data)) != nil {
			return nil
		}
		p := &pkg{files: map[string]*zip.File{}}
		for _, f := range zr.File {
			p.files[strings.ToLower(f.Name)] = f
		}
		if len(p.files) != len(zr.File) {
			return nil
		}
		return p
	}
	a, b := unpack(before), unpack(after)
	if a == nil || b == nil {
		return false
	}
	// After typing in memory, these parts can still be those of the
	// original file. Its first stamp, references to that stamp and
	// workbook calculation settings appear together on disk. Defer
	// comparison of those parts to the actual files.
	if a.files["docprops/custom.xml"] == nil && b.files["docprops/custom.xml"] != nil {
		if !beside {
			return a.onlyFirstStamp(b)
		}
		if a.files["xl/sharedstrings.xml"] == nil && b.files["xl/sharedstrings.xml"] != nil {
			for _, name := range []string{"xl/sharedstrings.xml", "xl/_rels/workbook.xml.rels"} {
				delete(a.files, name)
				delete(b.files, name)
			}
		}
		for _, name := range []string{"docprops/custom.xml", "[content_types].xml", "_rels/.rels", "xl/workbook.xml"} {
			delete(a.files, name)
			delete(b.files, name)
		}
	}
	if len(a.files) != len(b.files) {
		return false
	}
	var otherStamp bool
	stringsChanged := map[string]bool{}
	var extraTexts bool
	for name, f := range a.files {
		g := b.files[name]
		if g == nil || g.Name != f.Name || versionless(&f.FileHeader) != versionless(&g.FileHeader) {
			return false
		}
		if f.CRC32 == g.CRC32 && f.UncompressedSize64 == g.UncompressedSize64 {
			continue
		}
		switch name {
		case "docprops/custom.xml":
			otherStamp = true
		case "_rels/.rels", "xl/workbook.xml":
		case "xl/sharedstrings.xml":
			extraTexts = g.UncompressedSize64 > f.UncompressedSize64
		default:
			if beside && strings.HasPrefix(name, "xl/worksheets/") && strings.HasSuffix(name, ".xml") {
				// The used range on a sheet without its rows is provisional.
				// Decide on the file if this is its only difference.
				u, err := a.raw(name)
				v, e := b.raw(name)
				if err == nil && e == nil && bytes.Equal(wholeDimension.ReplaceAll(u, nil), wholeDimension.ReplaceAll(v, nil)) {
					continue
				}
				return false
			}
			if !beside && strings.HasPrefix(name, "xl/worksheets/") && strings.HasSuffix(name, ".xml") && g.UncompressedSize64 > f.UncompressedSize64+8 && a.files["xl/sharedstrings.xml"] != nil {
				stringsChanged[name] = true
				continue
			}
			return false
		}
	}
	if len(stringsChanged) > 0 && (extraTexts || !a.inlined(b, stringsChanged)) {
		return false
	}
	for name, f := range a.files {
		if stringsChanged[name] {
			continue
		}
		if beside && (name == "docprops/custom.xml" || strings.HasPrefix(name, "xl/worksheets/") && strings.HasSuffix(name, ".xml")) {
			continue
		}
		g := b.files[name]
		if f.Method == g.Method && f.CompressedSize64 == g.CompressedSize64 && f.UncompressedSize64 == g.UncompressedSize64 && f.CRC32 == g.CRC32 {
			i, e := f.DataOffset()
			j, h := g.DataOffset()
			n := int64(f.CompressedSize64)
			if e == nil && h == nil && i >= 0 && j >= 0 && n >= 0 && n <= int64(len(before))-i && n <= int64(len(after))-j && bytes.Equal(before[i:i+n], after[j:j+n]) {
				continue
			}
		}
		u, err := a.raw(name)
		if err != nil {
			return false
		}
		v, err := b.raw(name)
		if err != nil {
			return false
		}
		if bytes.Equal(u, v) {
			continue
		}
		// The two editors spell these differently. A renewed stamp is
		// immaterial only when both vouch for their files and everything
		// else in that part (including the list of unknowns) is identical.
		switch name {
		case "xl/sharedstrings.xml":
			if !extraTexts && len(stringsChanged) > 0 {
				// A text restored inline by a later command can have lost
				// its shared slot. Prove the change is exactly what collecting
				// unused slots from the old table would do on the new sheets.
				o, err := openPackage(after)
				parts := map[string][]byte{}
				if err != nil || o.cleanTexts(parts, u) != nil || !bytes.Equal(parts[name], v) {
					return false
				}
			} else if !extraTexts || !a.unusedTexts(u, v) {
				return false
			}
		case "_rels/.rels":
			plain := func(p []byte) []byte {
				return bytes.ReplaceAll(p, []byte(`Target="/docProps/custom.xml"`), []byte(`Target="docProps/custom.xml"`))
			}
			if !bytes.Equal(plain(u), plain(v)) {
				return false
			}
		case "xl/workbook.xml":
			plain := func(p []byte) []byte {
				p = fullCalcBool.ReplaceAll(p, []byte(`${1}fullCalcOnLoad="1"`))
				return hiddenRecord.ReplaceAll(p, []byte(`<definedName comment="$1" hidden="true" name="_sheets.`))
			}
			if !bytes.Equal(plain(u), plain(v)) {
				return false
			}
		case "docprops/custom.xml":
			s, t := a.stampOn(), b.stampOn()
			if !otherStamp || s == nil || t == nil || !bytes.Equal(bytes.Replace(u, []byte(s.want), []byte(t.want), 1), v) || !a.vouches(s) || !b.vouches(t) {
				return false
			}
		default:
			return false
		}
	}
	return true
}

// MaybeEmpty asks for the file as a disk command would write it.
// A full rewrite can itself introduce changes in XML spelling.
const MaybeEmpty = "the edit may leave the file unchanged"

// DiscardEmpty is called at the end of a batch (including a script or a
// program's run), not between its lines: later lines see every earlier
// save, but the journal and the program get only the net change.
func (b *Batch) DiscardEmpty(written *Marks) {
	if !b.changed || b.start == nil {
		return
	}
	now := b.state
	if !now.Written() {
		// Don't write a held workbook to find out that a cell changed.
		old, err := b.start.Grid()
		if err != nil {
			return
		}
		wb, err := now.Grid()
		if err != nil {
			return
		}
		for name, cells := range written.Sheets() {
			a, c := old.Sheet(name), wb.Sheet(name)
			if a == nil || c == nil {
				return
			}
			for r, col := range cells.All() {
				if a.Get(r, col) != c.Get(r, col) {
					return
				}
			}
		}
		if now.rowless != nil {
			f, err := b.start.factsOf()
			if err != nil || f.slow != "" {
				return
			}
			data, err := f.thinData()
			if err != nil || !sameParts(data, now.rowless, b.start) {
				return
			}
			// Only the actual file can settle this (looks in the rows,
			// references to shared texts, etc.). Retry with the rows.
			now.by.whole(MaybeEmpty)
			return
		}
	}
	was, err := b.start.now()
	if err != nil {
		return
	}
	data, err := now.now()
	if err != nil || !SameSave(b.path, was, data) {
		return
	}
	batchMu.Lock()
	defer batchMu.Unlock()
	b.state, b.changed = b.start, false
}

var fullCalcBool = regexp.MustCompile(`(<calcPr [^<>]*?)fullCalcOnLoad="true"`)

// Sheets records are written hidden. Excelize writes back the same
// attribute after the comment on the next save.
var hiddenRecord = regexp.MustCompile(`<definedName hidden="1" comment="([^"]*)" name="_sheets\.`)

// A streamed edit can write the very same text in its cell rather
// than by its number. Compare the exact XML of its text, never the
// displayed value: rich text, space preservation and other attributes
// must not be lost. The shared strings part must itself match as well.
func (a *pkg) inlined(b *pkg, sheets map[string]bool) bool {
	var items [][]byte
	for part := range sheets {
		u, err := a.raw(part)
		if err != nil {
			return false
		}
		v, err := b.raw(part)
		if err != nil {
			return false
		}
		for len(u) > 0 || len(v) > 0 {
			i := 0
			for i < len(u) && i < len(v) && u[i] == v[i] {
				i++
			}
			if i == len(u) && i == len(v) {
				break
			}
			if !bytes.HasSuffix(u[:i], []byte(` t="`)) || !bytes.HasPrefix(u[i:], []byte(`s"><v>`)) || !bytes.HasPrefix(v[i:], []byte(`inlineStr"><is>`)) {
				return false
			}
			u, v = u[i+len(`s"><v>`):], v[i+len(`inlineStr"><is>`):]
			digits, rest, ok := bytes.Cut(u, []byte("</v></c>"))
			n, err := strconv.Atoi(string(digits))
			if !ok || err != nil || n < 0 || strconv.Itoa(n) != string(digits) {
				return false
			}
			if items == nil {
				if a.textsPart() != "xl/sharedstrings.xml" {
					return false
				}
				data, err := a.raw("xl/sharedstrings.xml")
				if err != nil || bytes.Contains(data, []byte("<!")) || bytes.Contains(data, []byte(":si")) {
					return false
				}
				items = sharedItem.FindAll(data, -1)
			}
			if n >= len(items) || !plainItem.Match(items[n]) {
				return false
			}
			item := items[n][len("<si>") : len(items[n])-len("</si>")]
			if !bytes.HasPrefix(v, item) {
				return false
			}
			if v, ok = bytes.CutPrefix(v[len(item):], []byte("</is></c>")); !ok {
				return false
			}
			u = rest
		}
	}
	return true
}

// The full editor can append texts used only by intermediate writes in
// a batch. Accept only a straight append to its own string table and
// only if every reference already resolved before the append.
var textCounts = regexp.MustCompile(`(<sst [^<>]*?) count="[0-9]+" uniqueCount="[0-9]+">`)

func (p *pkg) unusedTexts(u, v []byte) bool {
	if p.textsPart() != "xl/sharedstrings.xml" || bytes.Contains(u, []byte("<!")) || bytes.Contains(u, []byte(":si")) {
		return false
	}
	old, ok := bytes.CutSuffix(textCounts.ReplaceAll(u, []byte("$1>")), []byte("</sst>"))
	more, appended := bytes.CutPrefix(textCounts.ReplaceAll(v, []byte("$1>")), old)
	if !ok || !appended || !bytes.HasPrefix(more, []byte("<si>")) {
		return false
	}
	for !bytes.Equal(more, []byte("</sst>")) {
		item := sharedItem.Find(more)
		if !plainItem.Match(item) || !bytes.HasPrefix(more, item) {
			return false
		}
		more = more[len(item):]
	}
	n := len(sharedItem.FindAll(old, -1))
	_, _, sheets, err := p.workbookParts()
	if err != nil {
		return false
	}
	for _, name := range sheets {
		r, err := p.open(name)
		if err != nil {
			return false
		}
		ok := withinTexts(xml.NewDecoder(r), n)
		r.Close()
		if !ok {
			return false
		}
	}
	return true
}

func withinTexts(d *xml.Decoder, n int) bool {
	for {
		t, err := d.Token()
		if err != nil {
			return err == io.EOF
		}
		el, ok := t.(xml.StartElement)
		if !ok || el.Name.Local != "c" {
			continue
		}
		for _, attr := range el.Attr {
			if attr.Name.Local == "t" && attr.Value == "s" {
				var c struct {
					Index string `xml:"v"`
				}
				if d.DecodeElement(&c, &el) != nil {
					return false
				}
				i, err := strconv.Atoi(c.Index)
				if err != nil || i < 0 || i >= n {
					return false
				}
			}
		}
	}
}

// A batch may type a number and put it back before its first save.
// Recognize only the additions our two writers make in a book without
// formulas. With formulas the stamp itself could change what is trusted.
func (a *pkg) onlyFirstStamp(b *pkg) bool {
	const custom = "docprops/custom.xml"
	const shared = "xl/sharedstrings.xml"
	addedStrings := a.files[shared] == nil && b.files[shared] != nil
	extra := 1
	if addedStrings {
		extra++
	}
	if len(b.files) != len(a.files)+extra {
		return false
	}
	for name, f := range a.files {
		g := b.files[name]
		if g == nil || g.Name != f.Name || versionless(&f.FileHeader) != versionless(&g.FileHeader) {
			return false
		}
		switch name {
		case "xl/workbook.xml", "_rels/.rels", "[content_types].xml", "xl/_rels/workbook.xml.rels":
		default:
			if f.CRC32 != g.CRC32 || f.UncompressedSize64 != g.UncompressedSize64 {
				if !strings.HasPrefix(name, "xl/worksheets/") || !strings.HasSuffix(name, ".xml") || g.UncompressedSize64 >= f.UncompressedSize64 {
					return false
				}
			}
		}
	}
	st := b.stampOn()
	if st == nil || st.legacyModes || st.unsure != "" || !b.vouches(st) {
		return false
	}
	got, err := b.raw(custom)
	want := setStamp([]byte(customXML), st.want, "")
	if err != nil || !bytes.Equal(got, want) && !bytes.Equal(got, bytes.Replace(want, []byte(` standalone="yes"`), nil, 1)) {
		return false
	}
	if addedStrings {
		got, err = b.raw(shared)
		if err != nil || string(got) != xml.Header+`<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>` {
			return false
		}
	}
	for name := range a.files {
		u, err := a.raw(name)
		v, e := b.raw(name)
		if err != nil || e != nil {
			return false
		}
		switch name {
		case "xl/workbook.xml":
			if bytes.Equal(u, v) {
				continue
			}
			if bytes.Contains(u, []byte("fullCalcOnLoad")) {
				return false
			}
			v = fullCalcBool.ReplaceAll(v, []byte(`${1}fullCalcOnLoad="1"`))
			flag := []byte(` fullCalcOnLoad="1"`)
			if !bytes.Contains(calcPrEl.Find(v), flag) || !bytes.Equal(u, bytes.Replace(v, flag, nil, 1)) {
				return false
			}
		case "_rels/.rels":
			if !bytes.Equal(addCustomRel(u), v) && !bytes.Equal(u, firstPropsRel.ReplaceAll(v, nil)) {
				return false
			}
		case "xl/_rels/workbook.xml.rels":
			if addedStrings {
				v = firstStringsRel.ReplaceAll(v, nil)
			}
			if !bytes.Equal(u, v) {
				return false
			}
		case "[content_types].xml":
			if addedStrings {
				v = bytes.Replace(v, []byte(`<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"></Override>`), nil, 1)
			}
			if !bytes.Equal(addCustomType(u), v) && !bytes.Equal(u, bytes.Replace(v, []byte(`<Override PartName="/docProps/custom.xml" ContentType="`+customType+`"></Override>`), nil, 1)) {
				return false
			}
		default:
			if strings.HasPrefix(name, "xl/worksheets/") && formulaTag.Match(u) {
				return false
			}
			if !bytes.Equal(u, v) && !(strings.HasPrefix(name, "xl/worksheets/") && strings.HasSuffix(name, ".xml") && sameNumericRows(u, v)) {
				return false
			}
		}
	}
	return true
}

var (
	firstPropsRel   = regexp.MustCompile(`<Relationship Id="rId[0-9]+" Target="/docProps/custom\.xml" Type="http://schemas\.openxmlformats\.org/officeDocument/2006/relationships/custom-properties"></Relationship>`)
	firstStringsRel = regexp.MustCompile(`<Relationship Id="rId[0-9]+" Target="/xl/sharedStrings\.xml" Type="http://schemas\.openxmlformats\.org/officeDocument/2006/relationships/sharedStrings"></Relationship>`)
	formulaTag      = regexp.MustCompile(`<(?:[^<>\s:]+:)?f[\s/>]`)
)

// A streamed write can omit the optional row span (a read optimization)
// and the default numeric type. Accept only those exact omissions on
// ordinary row and cell tags. Everything else must match byte for byte.
func sameNumericRows(before, after []byte) bool {
	if bytes.Contains(before, []byte("<!")) { // comments or CDATA
		return false
	}
	_, rest, found := bytes.Cut(before, []byte("<sheetData>"))
	rows, tail, closed := bytes.Cut(rest, []byte("</sheetData>"))
	if !found || !closed || !bytes.HasPrefix(after, before[:len(before)-len(rest)]) {
		return false
	}
	other, end, ok := bytes.Cut(after[len(before)-len(rest):], []byte("</sheetData>"))
	if !ok || !bytes.Equal(tail, end) {
		return false
	}
	for len(rows) > len(other) {
		i := 0
		for i < len(other) && rows[i] == other[i] {
			i++
		}
		if i == len(other) || other[i] != '>' || rows[i] != ' ' {
			return false
		}
		j := bytes.LastIndexByte(rows[:i], '<')
		if j < 0 {
			return false
		}
		attr := optionalRowSpan
		if rows[j+1] == 'c' {
			attr = defaultNumericType
		}
		m := attr.FindSubmatchIndex(rows[j:])
		if m == nil || j+m[2] != i {
			return false
		}
		rows, other = rows[j+m[3]:], other[i:]
	}
	return bytes.Equal(rows, other)
}

var (
	defaultNumericType = regexp.MustCompile(`^<c r="[A-Z]+[0-9]+"( t="n")>`)
	optionalRowSpan    = regexp.MustCompile(`^<row r="[0-9]+"( spans="[0-9]+:[0-9]+")>`)
)
