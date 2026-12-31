package xlsx

import (
	"archive/zip"
	"bytes"
	"fmt"
	"html"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
	"github.com/xuri/excelize/v2"
)

// excelize moves conditional formats and data validations wrongly when
// rows or columns are deleted: a range losing its first row moves up a row
// instead of starting at the next one (B2:B4 less row 2 becomes B1:B3, over
// the header), and one reaching row 1 fails the edit. So validations are
// taken off before excelize moves cells and put back moved as Excel moves
// them; and conditional formats are never given to excelize: a file's are
// kept aside when it is opened (excelize cannot give them back whole),
// with the ones the session adds; they move with rows, columns and cells
// as Excel moves them, and are written into the sheets when saving.

// A lineEdit moves the conditional formats and validations of a sheet
// whose lines (or cells) move.
type lineEdit struct {
	// place is where a range goes; false when all its cells go.
	place func(r grid.Range) (grid.Range, bool)
	// first is the first cell of a range that stays, top row first; it
	// is asked only of ranges place keeps.
	first func(r grid.Range) (row, col int)
	// rewrite moves the references of a formula held on the sheet.
	rewrite func(f string) string
	// grow, when set, then takes a table's new rows into the ranges over
	// its columns: a conditional format's formulas do as cells' do, a
	// validation's do not (asked of Excel, 2026-12-22).
	grow func(f string) string
	// lift, when set, is how many rows above the cell first gives a range
	// now begins (see lineInsert), and plain the edit without it, for a
	// rule whose formulas would then read above the sheet.
	lift  func(r grid.Range) int
	plain *lineEdit
}

// rule moves a rule's ranges (an sqref), and gives what moves its
// formulas. Those are relative to the top-left cell of its first range: as
// if they stood in that cell, and the other cells held them shifted as a
// formula filled across. When that cell goes, the formula is the one the
// first cell that stays held. false when the rule's cells all went.
func (le lineEdit) rule(sqref string) (string, func(f string) string, bool) {
	var out []string
	var anchor *grid.Range
	dr, dc, up, kept := 0, 0, 0, false
	for _, part := range strings.Fields(sqref) {
		r, err := grid.ParseRange(strings.ReplaceAll(part, "$", ""))
		if err != nil {
			out = append(out, part)
			continue
		}
		if anchor == nil {
			anchor = &r
		}
		m, ok := le.place(r)
		if !ok {
			continue
		}
		if !kept {
			row, col := le.first(r)
			dr, dc, kept = row-anchor.R1, col-anchor.C1, true
			if le.lift != nil {
				up = le.lift(r)
			}
		}
		out = append(out, m.String())
	}
	return strings.Join(out, " "), func(f string) string {
		f = le.rewrite(formula.Shift(f, dr, dc))
		if up > 0 {
			f = formula.Shift(f, -up, 0)
		}
		if le.grow != nil {
			f = le.grow(f)
		}
		return f
	}, kept
}

var (
	sqrefOf      = regexp.MustCompile(`(\ssqref=")([^"]*)(")`)
	cfvoVal      = regexp.MustCompile(`(<cfvo\b[^>]*?\sval=")([^"]*)(")`)
	ruleEl       = regexp.MustCompile(`(?s)<conditionalFormatting\b[^>]*>.*?</conditionalFormatting>|<x14:conditionalFormatting\b[^>]*>.*?</x14:conditionalFormatting>|<dataValidation\b[^>]*/>|<dataValidation\b[^>]*>.*?</dataValidation>`)
	x14CfList    = regexp.MustCompile(`(?s)<x14:conditionalFormattings\b[^>]*>(.*?)</x14:conditionalFormattings>`)
	isValidation = regexp.MustCompile(`^<(?:x14:)?dataValidation\b`)
	x14IDs       = regexp.MustCompile(`(<x14:id>|<x14:cfRule\b[^>]*?\sid=")(\{[0-9A-Fa-f-]+\})`)
)

// moveRule moves a conditional format's element (main or Excel 2010's) or
// a validation's with a lineEdit; nil when its cells all went.
func (le lineEdit) moveRule(el []byte) []byte {
	if le.lift != nil {
		out := le.moved(el)
		if bytes.Count(out, []byte("#REF!")) > bytes.Count(el, []byte("#REF!")) {
			return le.plain.moved(el)
		}
		return out
	}
	return le.moved(el)
}

// moveCond moves the record of a conditional format as moveRule moves the rule;
// false when its cells all went.
func (le lineEdit) moveCond(rec Record) (Record, bool) {
	moved := func(le lineEdit) (Record, bool) {
		sq, fix, ok := le.rule(sqrefOfRanges(rec.Areas))
		out := rec
		out.Areas, out.Args = sqrefRanges(sq), condFormulas(rec.Args, fix)
		return out, ok
	}
	out, ok := moved(le)
	lost := func(r Record) int { return strings.Count(strings.Join(r.Args, " "), "#REF!") }
	if le.lift != nil && lost(out) > lost(rec) {
		return moved(*le.plain)
	}
	return out, ok
}

func (le lineEdit) moved(el []byte) []byte {
	if isValidation.Match(el) {
		le.grow = nil
	}
	var fix func(string) string
	gone := false
	el = withSqref(el, func(sq string) string {
		moved, f, ok := le.rule(sq)
		fix, gone = f, !ok
		return moved
	})
	if gone {
		return nil
	}
	return ruleFormulas(el, fix)
}

// withSqref sets the ranges of a conditional format's element (main or
// Excel 2010's) or a validation's to what fn makes of them.
func withSqref(el []byte, fn func(sqref string) string) []byte {
	g := sqrefOf.FindSubmatchIndex(el)
	if g == nil {
		if g = xmSqrefEl.FindSubmatchIndex(el); g == nil {
			return el
		}
	}
	sq := fn(html.UnescapeString(string(el[g[4]:g[5]])))
	return append(append(append([]byte{}, el[:g[4]]...), sq...), el[g[5]:]...)
}

// ruleFormulas rewrites the formulas of a conditional format's or a
// validation's element: its rules', its scale points', Excel 2010's.
func ruleFormulas(el []byte, fn func(string) string) []byte {
	el = rewriteFormulas(el, fn)
	for _, re := range []*regexp.Regexp{xmF, cfvoVal} {
		el = re.ReplaceAllFunc(el, func(m []byte) []byte {
			g := re.FindSubmatch(m)
			text := html.UnescapeString(string(g[2]))
			out := fn(text)
			if out == text {
				return m
			}
			return append(append(append([]byte{}, g[1]...), xmlEscape(out)...), g[3]...)
		})
	}
	return el
}

var (
	x14DvEl     = regexp.MustCompile(`(?s)<x14:dataValidation\b[^>]*>.*?</x14:dataValidation>`)
	x14DvList   = regexp.MustCompile(`(?s)(<x14:dataValidations\b[^>]*>)(.*?)(</x14:dataValidations>)`)
	x14DvCount  = regexp.MustCompile(`(\scount=")[0-9]*(")`)
	x14DvsEmpty = regexp.MustCompile(`(?s)<ext\b[^>]*>\s*<x14:dataValidations\b[^>]*>\s*</x14:dataValidations>\s*</ext>`)
)

// x14Rule notes, for every sheet, what an edit of lines or sheets does to
// its validations in Excel 2010's extension list (see patches.x14Rules).
func (e *Editor) x14Rule(of func(home string) func([]byte) []byte) {
	for _, name := range e.f.GetSheetList() {
		if fn := of(name); fn != nil {
			e.patches.x14Rules[name] = append(e.patches.x14Rules[name], fn)
		}
	}
}

// moveX14Validations applies a sheet's x14Rules to the validations in its
// part's extension list, in order: their cells and formulas move as Excel
// moves them, and one whose cells all went is dropped.
func moveX14Validations(b []byte, fns []func([]byte) []byte) []byte {
	if !bytes.Contains(b, []byte("<x14:dataValidation")) {
		return b
	}
	b = x14DvList.ReplaceAllFunc(b, func(m []byte) []byte {
		g := x14DvList.FindSubmatch(m)
		n := 0
		inner := x14DvEl.ReplaceAllFunc(g[2], func(el []byte) []byte {
			for _, fn := range fns {
				if el = fn(el); el == nil {
					return nil
				}
			}
			n++
			return el
		})
		open := x14DvCount.ReplaceAll(g[1], []byte("${1}"+strconv.Itoa(n)+"${2}"))
		return append(append(append([]byte{}, open...), inner...), g[3]...)
	})
	return emptyExtLst.ReplaceAll(x14DvsEmpty.ReplaceAll(b, nil), nil)
}

// heldValidations are a sheet's validations, off the sheet while its lines
// move.
type heldValidations []*excelize.DataValidation

// holdValidations takes a sheet's validations off.
func (e *Editor) holdValidations(sheet string) (heldValidations, error) {
	dvs, err := e.validationsNow(sheet)
	if err != nil || len(dvs) == 0 {
		return nil, err
	}
	return dvs, e.f.beside().DeleteDataValidation(sheet)
}

// putBack adds held validations again, moved in order; a validation whose
// cells all went is left out.
func (h heldValidations) putBack(e *Editor, sheet string, edits ...lineEdit) error {
next:
	for _, dv := range h {
		c := *dv
		for _, le := range edits {
			work.Poll()
			le.grow = nil
			sq, fix, ok := le.rule(c.Sqref)
			if ok && le.lift != nil && strings.Contains(fix(unescapeXML(c.Formula1))+fix(unescapeXML(c.Formula2)), "#REF!") {
				sq, fix, ok = le.plain.rule(c.Sqref)
			}
			if !ok {
				continue next
			}
			c.Sqref = sq
			if c.Formula1 != "" {
				c.Formula1 = escapeXML(fix(unescapeXML(c.Formula1)))
			}
			if c.Formula2 != "" {
				c.Formula2 = escapeXML(fix(unescapeXML(c.Formula2)))
			}
		}
		if err := e.f.beside().AddDataValidation(sheet, &c); err != nil {
			return err
		}
	}
	return nil
}

// condSection is a sheet's conditional formats as its part holds them: the
// main blocks, and Excel 2010's extension (data bars, icon sets).
type condSection struct {
	blocks [][]byte
	ext    [][]byte // x14:conditionalFormatting elements
}

// holdConds takes the conditional formats out of the given sheets of a
// package, for excelize to open it without them, and returns them by sheet
// name, and the sheets' parts.
func holdConds(data []byte, which, styled map[string]bool, plainToo bool) ([]byte, map[string]*condSection, map[string]string, error) {
	held := map[string]*condSection{}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return data, held, nil, nil // the reader says what is wrong
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, zf := range zr.File {
		p.files[strings.ToLower(zf.Name)] = zf
	}
	_, _, sheets, err := p.workbookParts()
	if err != nil {
		return data, held, nil, nil
	}
	if len(which) == 0 && len(styled) == 0 && !plainToo {
		return data, held, sheets, nil
	}
	stripped := map[string][]byte{}
	styles, plain := p.withPlain()
	for name, part := range sheets {
		if !which[name] && !styled[name] {
			continue
		}
		b, err := p.read(part)
		if err != nil {
			continue
		}
		if which[name] && bytes.Contains(b, []byte("conditionalFormatting")) {
			if sec, rest := condsIn(b); !sec.empty() {
				held[name] = sec
				b = rest
				stripped[strings.ToLower(part)] = b
			}
		}
		if styled[name] && plain > 0 {
			if marked, ok := markPlain(b, plain); ok {
				stripped[strings.ToLower(part)] = marked
				stripped["xl/styles.xml"] = styles
			}
		}
	}
	if plainToo && plain > 0 { // cells that are not in data have it
		stripped["xl/styles.xml"] = styles
	}
	if len(stripped) == 0 {
		return data, held, sheets, nil
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		if b, ok := stripped[strings.ToLower(zf.Name)]; ok {
			// Stored: excelize reads it once, now.
			w, err := zw.CreateHeader(&zip.FileHeader{Name: zf.Name, Method: zip.Store})
			if err != nil {
				return nil, nil, nil, err
			}
			if _, err := w.Write(b); err != nil {
				return nil, nil, nil, err
			}
			continue
		}
		if err := copyRaw(zw, zf); err != nil {
			return nil, nil, nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, nil, nil, err
	}
	return out.Bytes(), held, sheets, nil
}

var (
	cellXfsEl = regexp.MustCompile(`(?s)<cellXfs\b[^>]*>(.*?)</cellXfs>`)
	xfEl      = regexp.MustCompile(`(?s)^\s*(<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>)`)
	xfStart   = regexp.MustCompile(`<xf\b`)
	xfsCount  = regexp.MustCompile(`^(<cellXfs\b[^>]*\scount=")\d+(")`)
)

// withPlain is the styles part with its default format once more at the
// end, and the number of that one; 0 when it cannot be told.
func (p *pkg) withPlain() ([]byte, int) {
	b, err := p.read("xl/styles.xml")
	if err != nil {
		return nil, 0
	}
	at := cellXfsEl.FindSubmatchIndex(b)
	if at == nil {
		return nil, 0
	}
	list := b[at[2]:at[3]]
	first := xfEl.FindSubmatch(list)
	if first == nil {
		return nil, 0
	}
	n := len(xfStart.FindAll(list, -1))
	el := xfsCount.ReplaceAll(b[at[0]:at[3]], []byte("${1}"+strconv.Itoa(n+1)+"${2}"))
	return slices.Concat(b[:at[0]], el, first[1], b[at[3]:]), n
}

// markPlain gives the cells without a style, in columns or rows that have
// one, format plain. In the file such a cell shows none; excelize would have
// it take its row's or column's.
func markPlain(b []byte, plain int) ([]byte, bool) {
	at := bytes.Index(b, []byte("<sheetData"))
	if at < 0 {
		return nil, false
	}
	look := &partLooks{}
	for _, m := range colEl.FindAll(b[:at], -1) {
		look.cols = append(look.cols, colLook{tagNumber(m, " min"), tagNumber(m, " max"), tagNumber(m, " style")})
	}
	mark := []byte(` s="` + strconv.Itoa(plain) + `"`)
	var out []byte
	from, col, whole := 0, 0, 0
	for i := at; ; {
		k := bytes.IndexByte(b[i:], '<')
		if k < 0 {
			break
		}
		i += k
		end := bytes.IndexByte(b[i:], '>')
		if end < 0 {
			break
		}
		tag := b[i : i+end+1]
		switch {
		case bytes.HasPrefix(tag, []byte("</sheetData")):
			i = len(b)
		case bytes.HasPrefix(tag, []byte("<row")):
			col, whole = 0, 0
			if v := tagText(tag, " customFormat"); v == "1" || v == "true" {
				whole = tagNumber(tag, " s")
			}
		case bytes.HasPrefix(tag, []byte("<c ")) || bytes.HasPrefix(tag, []byte("<c>")):
			col++
			if _, c, ok := grid.ParseCell(tagText(tag, " r")); ok {
				col = c
			}
			if tagNumber(tag, " s") != 0 || whole == 0 && look.col(col) == 0 {
				break
			}
			out = append(append(append(out, b[from:i]...), "<c"...), mark...)
			out = append(out, bytes.Replace(tag[2:], []byte(` s="0"`), nil, 1)...)
			from = i + len(tag)
		}
		if i == len(b) {
			break
		}
		i += len(tag)
	}
	if from == 0 {
		return nil, false
	}
	return append(out, b[from:]...), true
}

// condsIn takes the conditional formats out of a sheet part.
func condsIn(b []byte) (*condSection, []byte) {
	// They follow the cells, which can be most of the part.
	head := 0
	if i := bytes.LastIndex(b, []byte("</sheetData>")); i >= 0 {
		head = i
	}
	t := b[head:]
	// The main blocks first: their rules' own extension lists hold ids.
	sec := &condSection{blocks: cfBlockEl.FindAll(t, -1)}
	t = cfBlockEl.ReplaceAll(t, nil)
	for _, m := range x14CfList.FindAllSubmatch(t, -1) {
		sec.ext = append(sec.ext, x14CfEl.FindAll(m[1], -1)...)
	}
	t = x14CfList.ReplaceAll(t, []byte("<x14:conditionalFormattings></x14:conditionalFormattings>"))
	t = emptyExtLst.ReplaceAll(x14CondsExt.ReplaceAll(t, nil), nil)
	return sec, append(b[:head:head], t...)
}

// each runs fn over the section's elements, main then Excel 2010's,
// dropping those fn returns nil for.
func (sec *condSection) each(fn func(el []byte) []byte) {
	for _, list := range []*[][]byte{&sec.blocks, &sec.ext} {
		var out [][]byte
		for _, el := range *list {
			if el = fn(el); el != nil {
				out = append(out, el)
			}
		}
		*list = out
	}
}

// formulas rewrites the formulas of every rule.
func (sec *condSection) formulas(fn func(string) string) {
	sec.each(func(el []byte) []byte { return ruleFormulas(el, fn) })
}

// empty tells whether the section holds no format.
func (sec *condSection) empty() bool { return len(sec.blocks)+len(sec.ext) == 0 }

// lastPriority is the greatest number a rule has: it comes last.
func (sec *condSection) lastPriority() int {
	top := 0
	for _, el := range slices.Concat(sec.blocks, sec.ext) {
		for _, m := range priorityAt.FindAllSubmatch(el, -1) {
			if p, _ := strconv.Atoi(string(m[1])); p > top {
				top = p
			}
		}
	}
	return top
}

// xml is the main blocks, for reading (see condFormats).
func (sec *condSection) xml() []byte { return bytes.Join(sec.blocks, nil) }

// copy is a section that changes apart from sec.
func (sec *condSection) copy() *condSection {
	c := &condSection{}
	for _, b := range sec.blocks {
		c.blocks = append(c.blocks, append([]byte{}, b...))
	}
	for _, b := range sec.ext {
		c.ext = append(c.ext, append([]byte{}, b...))
	}
	return c
}

// condsOf is a sheet's section, made when it has none.
func (e *Editor) condsOf(sheet string) *condSection {
	sec := e.patches.conds[sheet]
	if sec == nil {
		sec = &condSection{}
		e.patches.conds[sheet] = sec
	}
	return sec
}

// addConds adds the rules opts make over cells to a sheet's conditional
// formats, after its others. excelize draws them, on a sheet of its own.
func (e *Editor) addConds(sheet string, cells []grid.Range, opts []excelize.ConditionalFormatOptions) error {
	sf := excelize.NewFile()
	defer sf.Close()
	if err := sf.SetConditionalFormat("Sheet1", sqrefOfRanges(cells), opts); err != nil {
		return err
	}
	buf, err := sf.WriteToBuffer()
	if err != nil {
		return err
	}
	data := buf.Bytes()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return err
	}
	var part []byte
	for _, zf := range zr.File {
		if zf.Name == "xl/worksheets/sheet1.xml" {
			rc, err := zf.Open()
			if err != nil {
				return err
			}
			var b bytes.Buffer
			_, err = b.ReadFrom(rc)
			rc.Close()
			if err != nil {
				return err
			}
			part = b.Bytes()
		}
	}
	made, _ := condsIn(part)
	blocks, ext := made.blocks, made.ext
	if made.empty() {
		return fmt.Errorf("conditional format over %s not made", sqrefOfRanges(cells))
	}
	sec := e.condsOf(sheet)
	// After the sheet's others, which come first: priorities below theirs
	// (orderRules makes them distinct), and ids of their own.
	// Appending rules cannot change earlier ids or priorities. Scan once
	// per editor run, and update both indices as rules are appended.
	index := e.run
	if index == nil {
		index = &StyleRun{}
	}
	if index.ids == nil {
		index.ids = map[string]bool{}
		index.priorities = map[string]int{}
		for name, section := range e.patches.conds {
			for _, el := range slices.Concat(section.blocks, section.ext) {
				for _, m := range priorityAt.FindAllSubmatch(el, -1) {
					p, _ := strconv.Atoi(string(m[1]))
					index.priorities[name] = max(index.priorities[name], p)
				}
				for _, m := range x14IDs.FindAllSubmatch(el, -1) {
					index.ids[strings.ToUpper(string(m[2]))] = true
				}
			}
		}
	}
	top, used := index.priorities[sheet], index.ids
	ids := map[string]string{}
	next := index.nextID
	renumber := func(el []byte) []byte {
		el = priorityAt.ReplaceAllFunc(el, func(m []byte) []byte {
			p, _ := strconv.Atoi(string(priorityAt.FindSubmatch(m)[1]))
			index.priorities[sheet] = max(index.priorities[sheet], top+p)
			return []byte(` priority="` + strconv.Itoa(top+p) + `"`)
		})
		return x14IDs.ReplaceAllFunc(el, func(m []byte) []byte {
			g := x14IDs.FindSubmatch(m)
			id := strings.ToUpper(string(g[2]))
			if _, ok := ids[id]; !ok {
				for {
					next++
					fresh := fmt.Sprintf("{5EE75000-0000-4000-8000-%012X}", next)
					if !used[fresh] {
						index.nextID = next
						ids[id], used[fresh] = fresh, true
						break
					}
				}
			}
			return append(append([]byte{}, g[1]...), ids[id]...)
		})
	}
	for _, el := range blocks {
		sec.blocks = append(sec.blocks, renumber(el))
	}
	for _, el := range ext {
		sec.ext = append(sec.ext, renumber(el))
	}
	return nil
}

// dropConds removes a sheet's conditional formats whose ranges drop
// accepts, with their Excel 2010 parts.
func (e *Editor) dropConds(sheet string, drop func(sqref string) bool) {
	if sec := e.patches.conds[sheet]; sec != nil {
		sec.each(func(el []byte) []byte {
			gone := false
			withSqref(el, func(sq string) string {
				gone = drop(sq)
				return sq
			})
			if gone {
				return nil
			}
			return el
		})
	}
}

const (
	x14CondExt = `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">`
	xmNS       = `xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"`
)

// writeConds writes a sheet's conditional formats into its part, where the
// schema puts them.
func writeConds(b []byte, sec *condSection) []byte {
	b = writeCondsExt(b, sec)
	if len(sec.blocks) > 0 {
		at := len(b)
		for _, next := range []string{"<dataValidations", "<hyperlinks", "<printOptions", "<pageMargins", "<pageSetup",
			"<headerFooter", "<rowBreaks", "<colBreaks", "<customProperties", "<cellWatches", "<ignoredErrors",
			"<smartTags", "<drawing", "<legacyDrawing", "<picture", "<oleObjects", "<controls", "<webPublishItems",
			"<tableParts", "<extLst", "</worksheet>"} {
			if i := bytes.Index(b, []byte(next)); i >= 0 && i < at {
				at = i
			}
		}
		b = append(append(append([]byte{}, b[:at]...), bytes.Join(sec.blocks, nil)...), b[at:]...)
	}
	return b
}

// writeCondsExt writes the Excel 2010 part of a sheet's conditional
// formats into the sheet's extension list (not a rule's or a view's),
// first, where Excel puts it.
func writeCondsExt(b []byte, sec *condSection) []byte {
	if len(sec.ext) == 0 {
		return b
	}
	// The extension's elements name the xm namespace, which the root may
	// not declare: each declares it.
	var inner []byte
	for _, el := range sec.ext {
		if !bytes.Contains(el, []byte(xmNS)) {
			el = bytes.Replace(el, []byte("<x14:conditionalFormatting"), []byte("<x14:conditionalFormatting "+xmNS), 1)
		}
		inner = append(inner, el...)
	}
	ext := append(append(append([]byte(x14CondExt), "<x14:conditionalFormattings>"...), inner...), "</x14:conditionalFormattings></ext>"...)
	end := bytes.LastIndex(b, []byte("</worksheet>"))
	if end < 0 {
		return b
	}
	if bytes.HasSuffix(bytes.TrimSpace(b[:end]), []byte("</extLst>")) {
		if i := bytes.LastIndex(b[:end], []byte("<extLst>")); i >= 0 {
			i += len("<extLst>")
			return append(append(append([]byte{}, b[:i]...), ext...), b[i:]...)
		}
	}
	return append(append(append(append([]byte{}, b[:end]...), "<extLst>"...), ext...), append([]byte("</extLst>"), b[end:]...)...)
}

// stay is the lineEdit of a sheet whose lines stay where they are: only
// formulas move (reading a sheet whose lines moved).
func stay(rewrite func(string) string) lineEdit {
	return lineEdit{
		place:   func(r grid.Range) (grid.Range, bool) { return r, true },
		first:   func(r grid.Range) (int, int) { return r.R1, r.C1 },
		rewrite: rewrite,
	}
}

// namesNow brings the sheet names a formula held by excelize uses up to
// the session's renamed and deleted sheets, which such formulas take when
// saving (see applySheetEdits).
func (e *Editor) namesNow(f string) string {
	for _, ed := range e.patches.sheetEdits {
		f = ed.in(f)
	}
	return f
}
