package xlsx

import (
	"bytes"
	"cmp"
	"fmt"
	"maps"
	"path"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// A sheet brought from another workbook. Its parts are put into the file as the
// session has it so far, as that workbook has them but for what names others:
// formats, texts, tables, relationships. The editor then goes on from that file,
// to which the sheet is one like any other.

// Other is the workbook a sheet is brought from.
type Other struct {
	Name string // of its file, for what is said
	Data []byte
	// Values: it is a file of values alone (CSV), which has no look to bring.
	Values bool
}

// bringing is one sheet on its way.
type bringing struct {
	e        *Editor
	file     string // the other workbook's name
	own, to  string // the sheet's name there, and here
	src, dst *bookParts
	book     *node // the other workbook's own part
	order    []string
	from     *grid.Workbook // its cells
	sheet    *grid.Sheet
	names    []*broughtName
	styles   *styleMerge
	texts    *textMerge
	days     float64 // what a date's number becomes more
	tables   []*broughtTable
	stays    map[[2]int]string   // formulas that cannot come, and what they lack
	arrays   map[[2]int][]string // the same, one by one
	known    map[[2]int]bool     // formulas that come with a result that holds
	again    [][2]int            // formulas whose result there is none here: SHEET()
	losses   []*loss
	rich     map[string]*node    // the lists that tell of these
	apart    map[string][]string // what cells hold that is kept beside them, and where
	boxes    objectReport        // check boxes whose format cannot come
	said     []string
	left     []string          // things on the sheet that do not come
	look     *Sight            // of the other workbook, where the looks of its tables are needed
	copied   map[string]string // parts of the other workbook, and where they are here
	macros   bool              // something on it ran one
	titles   map[*node]bool    // texts of a chart that are a title's
	cm       *string           // the mark of a dynamic array here
	fresh    map[string]string // threads' marks, where they had to be made anew
}

// broughtTable is an Excel table of the sheet.
type broughtTable struct {
	tablePart
	to    string
	plain bool // its style's look goes into the cells: the theme here has other colours
}

// BringSheet copies a sheet of another workbook into this one, after its last
// sheet, under the name to. notes say what did not come as it is there.
func (e *Editor) BringSheet(other Other, sheet, to string) (notes []string, err error) {
	src, err := openParts(other.Data)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", other.Name, err)
	}
	from, lays, _, err := parse(other.Data)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", other.Name, err)
	}
	if err := Damage(from); err != nil {
		return nil, fmt.Errorf("%s: %w", other.Name, err)
	}
	s := from.Sheet(sheet)
	if s == nil {
		if from.ChartSheet(sheet) {
			return nil, fmt.Errorf("%s: %w", other.Name, from.NoWorksheet(sheet))
		}
		return nil, fmt.Errorf("sheet %q not found in %s (sheets: %s)", sheet, other.Name, strings.Join(from.SheetNames(), ", "))
	}
	if err := lays[s.Name].checkExtension(s.Name); err != nil {
		return nil, err
	}
	named := to != ""
	to = cmp.Or(to, s.Name)
	if there, _ := e.tabName(to); there != "" {
		if !named {
			return nil, fmt.Errorf("sheet %q already exists: give the one from %s a name of its own, as the last word", there, other.Name)
		}
		return nil, fmt.Errorf("sheet %q already exists", there)
	}
	if err := sheetNameOK(to); err != nil {
		return nil, fmt.Errorf("sheet name %q: %w", to, err)
	}
	if err := e.asSaved(); err != nil {
		return nil, err
	}
	if e.thin != nil {
		e.thin.whole("a sheet is brought into the file")
		return nil, errThin
	}
	data := e.data
	if data == nil { // a new workbook
		if err := e.settleEdits(); err != nil {
			return nil, err
		}
		data = e.data
	}
	dst, err := openParts(data)
	if err != nil {
		return nil, err
	}
	b := &bringing{e: e, file: other.Name, own: s.Name, to: to, src: src, dst: dst, from: from, sheet: s,
		stays: map[[2]int]string{}, known: map[[2]int]bool{}, copied: map[string]string{}, fresh: map[string]string{}}
	if from.Date1904 != e.wb.Date1904 {
		b.days = map[bool]float64{true: 1462, false: -1462}[from.Date1904]
	}
	if err := b.read(other.Values); err != nil {
		return nil, fmt.Errorf("cannot bring %s from %s: %w", grid.QuoteSheet(s.Name), other.Name, err)
	}
	if err := b.put(); err != nil {
		return nil, fmt.Errorf("cannot bring %s from %s: %w", grid.QuoteSheet(s.Name), other.Name, err)
	}
	if data, err = dst.file(); err != nil {
		return nil, err
	}
	if err := e.goOn(data, b); err != nil {
		return nil, err
	}
	for _, at := range b.again {
		e.mustRecompute(b.to, at[0], at[1])
	}
	if b.days == 0 && b.from.PrecisionAsDisplayed == e.wb.PrecisionAsDisplayed && b.from.Iterate == e.wb.Iterate {
		e.appendedSheet = true
	}
	if b.days != 0 {
		if err := b.checkDates(); err != nil {
			return nil, fmt.Errorf("cannot bring %s from %s: %w", grid.QuoteSheet(s.Name), other.Name, err)
		}
	}
	return b.notes(), nil
}

// goOn has the editor work on data, the file as it was with a sheet more.
func (e *Editor) goOn(data []byte, b *bringing) error {
	now, err := OpenEditorData(e.path, data)
	if err != nil {
		return err
	}
	s := now.wb.Sheet(b.to)
	if s == nil {
		return fmt.Errorf("internal error: the sheet brought is not there")
	}
	// Results hold where they did: the file's mark on them was of the file before.
	// Table outputs have no formula text. A provisional package can lose
	// their values as well as their trust when its stamp no longer matches.
	restoreTables := func(dst, src *grid.Sheet) {
		for _, rg := range dst.WhatIf {
			if !slices.Contains(src.WhatIf, rg) {
				continue
			}
			dst.Each(rg, func(row, col int, c *grid.Cell) {
				old := src.Get(row, col)
				old.Fmt = c.Fmt
				*c = old
			})
		}
	}
	if b.days == 0 {
		restoreTables(s, b.sheet)
	}
	s.Each(s.Used(), func(row, col int, c *grid.Cell) {
		if c.Formula != "" && b.known[[2]int{row, col}] && !c.Unprefixed {
			c.Pending = false
		}
	})
	for _, was := range e.wb.Sheets {
		if s := now.wb.Sheet(was.Name); s != nil {
			restoreTables(s, was)
			was.Each(was.Used(), func(row, col int, c *grid.Cell) {
				if n := s.At(row, col); n != nil && c.Formula != "" {
					n.Pending = e.wb.AsRead(was, row, col, c).Pending
				}
			})
		}
	}
	now.earlier, now.warnings, now.created = e.earlier, e.warnings, e.created
	now.opened = &openedFile{e.Before()}
	now.recordSheet(b.to, "")
	now.arrived(now.waiting(b.to))
	now.sheetsChanged = true
	now.edits++
	was := e.f
	*e = *now
	return was.Close()
}

// CheckNewSheetName checks the restriction Excel places on naming new sheets
// but not on reading a workbook someone else made. Excelize checks the
// characters themselves.
func CheckNewSheetName(name string) error {
	if n := grid.Units(name); n > excelize.MaxSheetNameLength {
		return grid.Limitf("the sheet name has %d characters; shorten it to %d at most", n, excelize.MaxSheetNameLength)
	}
	if strings.EqualFold(name, "History") {
		return fmt.Errorf("Excel reserves the sheet name History; choose another name")
	}
	return nil
}

// sheetNameOK tells what is wrong with a sheet's name, if anything.
func sheetNameOK(name string) error {
	if err := CheckNewSheetName(name); err != nil {
		return err
	}
	f := excelize.NewFile()
	defer f.Close()
	if strings.EqualFold(name, "Sheet1") {
		return nil
	}
	_, err := f.NewSheet(name)
	return err
}

// read works out what of the sheet comes, and how.
func (b *bringing) read(values bool) error {
	if err := b.checkNotesAndLinks(); err != nil {
		return err
	}
	raw, err := b.src.p.read(b.src.wbPath)
	if err != nil {
		return err
	}
	if raw, ok := unprefix(raw); !ok {
		return fmt.Errorf("its workbook part is written in a way sheets does not read")
	} else if b.book, err = readNode(raw); err != nil {
		return err
	}
	if l := b.book.kid("sheets"); l != nil {
		for _, s := range l.kids {
			b.order = append(b.order, s.get("name"))
		}
	}
	parts := b.src.p.sheetParts(b.src.sheets[b.own])
	for _, t := range parts.tables {
		if oddTable.Match(t.xml) {
			return fmt.Errorf("its Excel table %s is filled from a query or an XML map, which the copy would lose", t.name)
		}
		if b.src.sliced(t) {
			return fmt.Errorf("its Excel table %s has slicers, which sheets does not know how to keep right; take them away in Excel first", t.name)
		}
	}
	if len(parts.pivots) > 0 {
		b.leave(len(parts.pivots), "pivot table", "the cells keep what it showed", "the cells keep what they showed")
		var names []string
		for _, p := range b.sheet.Pivots {
			names = append(names, p.Name)
		}
		b.left[len(b.left)-1] += " (" + strings.Join(names, ", ") + ")"
	}
	a, err := b.src.p.styleSide()
	if err != nil {
		return err
	}
	z, err := b.dst.p.styleSide()
	if err != nil {
		return err
	}
	b.styles = newStyleMerge(a, z)
	b.styles.values = values
	if b.texts, err = newTextMerge(b); err != nil {
		return err
	}
	b.readNames()
	b.nameTables(parts.tables)
	b.stay()
	return nil
}

func (b *bringing) leave(n int, kind, one, more string) {
	verb := "are"
	if n == 1 {
		verb, more = "is", one
	}
	b.left = append(b.left, fmt.Sprintf("%s on %s %s not brought: %s", countOf(n, kind), grid.QuoteSheet(b.own), verb, more))
}

// nameTables gives the sheet's tables names free here: their own, or what Excel
// calls a copy.
func (b *bringing) nameTables(tables []tablePart) {
	used := map[string]bool{}
	free := func(name string) bool { return !used[strings.ToLower(name)] && b.e.checkTableName(name, -1) == nil }
	for _, t := range tables {
		to := t.name
		if !free(to) {
			to = b.e.copyName(t.name)
			for n := len(b.e.allTables()) + 3; !free(to); n++ {
				to = t.name + "_" + strconv.Itoa(n)
			}
		}
		used[strings.ToLower(to)] = true
		_, _, builtin := patternOf(tableStyleName(t.xml))
		b.tables = append(b.tables, &broughtTable{tablePart: t, to: to, plain: builtin && !b.styles.sameTheme()})
	}
}

// put writes the sheet and what belongs to it into the parts of this workbook.
func (b *bringing) put() error {
	part := b.src.sheets[b.own]
	data, err := b.src.p.readSized(part)
	if err != nil {
		return err
	}
	data = plainTags(data)
	if err := b.readLook(part); err != nil {
		return err
	}
	head, rows, tail, err := cutSheet(data)
	if err != nil {
		return err
	}
	id := b.dst.nextSheet()
	name := path.Join(path.Dir(b.dst.wbPath), "worksheets", fmt.Sprintf("sheet%d.xml", id))
	outside, err := readNode(slices.Concat(head, []byte("<sheetData/>"), tail))
	if err != nil {
		return err
	}
	var rels []*node
	if err := b.outside(outside, &rels, part, name); err != nil {
		return err
	}
	cells, err := b.cells(rows)
	if err != nil {
		return err
	}
	var out bytes.Buffer
	out.WriteString(xmlHead)
	text := outside.String()
	at := strings.Index(text, "<sheetData/>")
	out.WriteString(text[:at] + "<sheetData>")
	out.Write(cells)
	out.WriteString("</sheetData>" + text[at+len("<sheetData/>"):])
	b.dst.put(name, out.Bytes())
	b.dst.typed(name, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
	b.dst.putRels(name, rels)
	if n := len(b.styles.dst.items("cellXfs")); n > maxCellStyles {
		return styleLimit(n, maxCellStyles)
	}
	b.dst.put(b.dst.rel("/styles"), b.styles.dst.root.part())
	if err := b.texts.write(); err != nil {
		return err
	}
	return b.list(id, name)
}

// readLook reads how the sheet looks, where its tables' styles are to be
// written into its cells.
func (b *bringing) readLook(part string) error {
	if !slices.ContainsFunc(b.tables, func(t *broughtTable) bool { return t.plain }) {
		return nil
	}
	s := b.styles.src.sight
	sh, err := s.sheet(b.src.p.sightPart(part))
	if err != nil {
		return err
	}
	sh.Name = b.own
	for _, t := range b.tables {
		sh.table(t.tablePart)
	}
	for _, t := range b.tables {
		if t.plain && slices.Contains(sh.PlainTables, t.name) {
			t.plain = false
			b.said = append(b.said, fmt.Sprintf("its Excel table %s takes the colours of this workbook's theme: sheets cannot write out those of its style %s", t.name, tableStyleName(t.xml)))
		}
	}
	s.Sheets = []SheetSight{sh.SheetSight}
	b.look = s
	return nil
}

// list puts the sheet in the workbook's list, with the names it has of its own.
func (b *bringing) list(id int, part string) error {
	raw, err := b.dst.p.read(b.dst.wbPath)
	if err != nil {
		return err
	}
	raw, ok := unprefix(raw)
	if !ok {
		return fmt.Errorf("this workbook's own part is written in a way sheets does not read")
	}
	wb, err := readNode(raw)
	if err != nil {
		return err
	}
	sheets := wb.kid("sheets")
	if sheets == nil {
		return fmt.Errorf("this workbook has no list of sheets")
	}
	rel := b.dst.addRel(b.dst.wbPath, docRelNS+"/worksheet", relativeTo(b.dst.wbPath, part))
	entry := el("sheet", "name", b.to, "sheetId", strconv.Itoa(id), "xmlns:r", docRelNS, "r:id", rel)
	for _, s := range b.book.kid("sheets").kids {
		if v := s.get("state"); s.get("name") == b.own && v != "" && v != "visible" {
			entry.set("state", v)
			b.said = append(b.said, "it is hidden, as it is there (sheets sheet show)")
		}
	}
	at := len(sheets.kids)
	sheets.kids = append(sheets.kids, entry)

	var own []*node
	var said []string
	for _, n := range b.names {
		mine := n.scope != "" && strings.EqualFold(n.scope, b.own)
		if n.scope != "" && !mine || strings.HasPrefix(n.name, recordPrefix) {
			continue
		}
		reads := formula.RefersToSheet(n.text, b.own) || slices.ContainsFunc(b.tables, func(t *broughtTable) bool { return formula.NamesTable(n.text, t.name) })
		if !mine && !n.wanted && !reads || !mine && b.name(n.name) != n {
			continue
		}
		if what, ok := b.comes(n.text); !ok {
			if mine {
				b.lose(lostName, what, n.name)
			}
			continue
		}
		builtin := strings.HasPrefix(n.name, "_xlnm.")
		if !builtin {
			for _, t := range b.e.allTables() {
				if strings.EqualFold(t.name, n.name) {
					return fmt.Errorf("it needs the name %s, which is an Excel table's here: rename that table first", n.name)
				}
			}
		}
		d := n.el.clone()
		d.set("localSheetId", strconv.Itoa(at))
		d.text = b.renamed(d.text)
		if (truthy(d.get("function")) || truthy(d.get("vbProcedure")) || truthy(d.get("xlm"))) && !mine {
			continue
		}
		own = append(own, d)
		if !builtin && !mine && !truthy(d.get("hidden")) {
			said = append(said, n.name)
		}
	}
	own = append(own, b.records(wb)...)
	if len(said) > 0 {
		b.said = append(b.said, "names came along as the copy's own: "+firstFew(said))
	}
	if len(own) > 0 {
		l := wb.kid("definedNames")
		if l == nil {
			l = el("definedNames")
			before := []string{"calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"}
			i := slices.IndexFunc(wb.kids, func(k *node) bool { return slices.Contains(before, local(k.name)) })
			if i < 0 {
				i = len(wb.kids)
			}
			wb.kids = slices.Insert(wb.kids, i, l)
		}
		l.kids = append(l.kids, own...)
	}
	b.dst.put(b.dst.wbPath, wb.part())
	return nil
}

// records are what sheets keeps of the styling it gave the sheet, for fmt.
func (b *bringing) records(wb *node) (out []*node) {
	most := 0
	if l := wb.kid("definedNames"); l != nil {
		for _, d := range l.kids {
			if n, ok := strings.CutPrefix(d.get("name"), recordPrefix); ok {
				v, _ := strconv.Atoi(n)
				most = max(most, v)
			}
		}
	}
	for _, n := range b.names {
		if !strings.HasPrefix(n.name, recordPrefix) || !formula.RefersToSheet(n.text, b.own) {
			continue
		}
		if sheet, _, ok := parseAreas(n.text); !ok || !strings.EqualFold(sheet, b.own) {
			continue
		}
		if words := n.el.get("comment"); strings.HasPrefix(words, "cond") && strings.Contains(words, "=") {
			continue // its formula may read what did not come
		}
		most++
		d := n.el.clone()
		d.set("name", fmt.Sprintf("%s%06d", recordPrefix, most))
		d.text = b.renamed(d.text)
		out = append(out, d)
	}
	return out
}

// notes is what is said of the sheet: what did not come, and under which names
// what did.
func (b *bringing) notes() []string {
	var out []string
	slices.SortStableFunc(b.losses, func(x, y *loss) int { return int(x.kind) - int(y.kind) })
	for _, l := range b.losses {
		out = append(out, l.String())
	}
	out = append(out, b.left...)
	if b.boxes.count > 0 {
		kind := "in-cell check box"
		if b.boxes.count > 1 {
			kind = "in-cell check boxes"
		}
		out = append(out, fmt.Sprintf("%d %s at %s not brought: the copy shows the cell values instead", b.boxes.count, kind, b.boxes.where(b.own)))
	}
	for _, kind := range slices.Sorted(maps.Keys(b.apart)) {
		at := b.apart[kind]
		out = append(out, fmt.Sprintf("%s on %s %s not brought: #VALUE! stands there (%s)", countOf(len(at), kind), grid.QuoteSheet(b.own), map[bool]string{true: "is", false: "are"}[len(at) == 1], firstPlaces(at)))
	}
	for _, t := range b.tables {
		if t.to != t.name {
			out = append(out, fmt.Sprintf("its Excel table %s is %s here", t.name, t.to))
		}
		if t.plain {
			out = append(out, fmt.Sprintf("the look of its Excel table %s (%s) is its cells' own here: this workbook's theme has other colours", t.name, tableStyleName(t.xml)))
		}
	}
	if b.macros {
		out = append(out, "what ran a macro there (a button, a shape) runs none here")
	}
	return append(out, b.said...)
}

// checkDates refuses a sheet whose formulas show something else counted from
// this workbook's first day than from their own.
func (b *bringing) checkDates() error {
	reason := "the two workbooks count days from different years (1900 and 1904), and "
	// What the formulas show there, worked out now: today's date is then the same.
	there := b.from.Copy()
	for _, s := range there.Sheets {
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			if c.Formula != "" {
				c.Pending, c.Computed = true, false
			}
		})
	}
	there.Resolver = &calc{wb: there}
	here := b.e.wb.Copy()
	on := here.Sheet(b.to)
	on.Each(on.Used(), func(_, _ int, c *grid.Cell) {
		if c.Formula != "" {
			c.Pending, c.Computed = true, false
		}
	})
	here.Resolver = &calc{wb: here}
	was, now := there.Sheet(b.own), here.Sheet(b.to)
	var wrong, unknown []string
	now.Each(now.Used(), func(row, col int, c *grid.Cell) {
		if c.Formula == "" {
			return
		}
		x, y := there.Value(was, row, col), here.Value(now, row, col)
		if x == nil || x.Pending || y.Pending {
			unknown = append(unknown, grid.CellName(row, col))
			return
		}
		want := valueOnly(*x)
		if want.Kind == grid.Number && b.dated(b.from.Sheet(b.own).At(row, col)) {
			want.Num += b.days
		}
		if !sameResult(want, valueOnly(*y)) {
			wrong = append(wrong, grid.CellName(row, col))
		}
	})
	switch {
	case len(wrong) > 0:
		return fmt.Errorf("%s%s would show something else here (%s)", reason, countOf(len(wrong), "formula"), firstPlaces(wrong))
	case len(unknown) > 0:
		return fmt.Errorf("%swhat %s would show here cannot be worked out (%s)", reason, countOf(len(unknown), "formula"), firstPlaces(unknown))
	}
	for row, col := range b.formulas(now) {
		b.e.mustRecompute(b.to, row, col)
	}
	return nil
}

func (b *bringing) formulas(s *grid.Sheet) func(func(int, int) bool) {
	return func(yield func(int, int) bool) {
		on := true
		s.Each(s.Used(), func(row, col int, c *grid.Cell) {
			if on && c.Formula != "" {
				on = yield(row, col)
			}
		})
	}
}

// dated tells whether a cell of the other workbook shows its number as a day.
func (b *bringing) dated(c *grid.Cell) bool {
	if b.days == 0 || c == nil {
		return false
	}
	k := b.from.FormatOf(c).Kind
	return k == grid.Date || k == grid.DateTime
}

// bookParts are the parts of a workbook, to read or to change.
type bookParts struct {
	p      *pkg
	list   []zipPart
	at     map[string]int // by lower-cased name
	wbPath string
	rels   string // the workbook's relationships
	sheets map[string]string
}

// openParts opens a workbook with its parts named and written as Excel does.
func openParts(data []byte) (*bookParts, error) {
	if bytes.HasPrefix(data, oleMagic) {
		return nil, errCompound
	}
	data, err := normalizeNotes(usualSheets(withStyles(data)))
	if err != nil {
		return nil, err
	}
	p, _, err := openPkg(data)
	if err != nil {
		return nil, fmt.Errorf("not an xlsx file: %w", err)
	}
	b := &bookParts{at: map[string]int{}}
	for _, name := range slices.Sorted(maps.Keys(p.files)) {
		raw, err := p.raw(name)
		if err != nil {
			return nil, err
		}
		b.at[name] = len(b.list)
		b.list = append(b.list, zipPart{p.files[name].Name, raw})
	}
	b.p = pkgOf(b.list)
	if b.wbPath, b.rels, b.sheets, err = b.p.workbookParts(); err != nil {
		return nil, err
	}
	return b, nil
}

func (b *bookParts) has(name string) bool {
	_, ok := b.at[strings.ToLower(strings.TrimPrefix(name, "/"))]
	return ok
}

// put writes a part, new or in the place of what it was.
func (b *bookParts) put(name string, data []byte) {
	name = strings.TrimPrefix(name, "/")
	k := strings.ToLower(name)
	if i, ok := b.at[k]; ok {
		b.list[i].data = data
	} else {
		b.at[k] = len(b.list)
		b.list = append(b.list, zipPart{name, data})
		b.p.files[k] = pkgOf([]zipPart{{name, data}}).files[k]
	}
	b.p.now[k] = data
}

// rel is the workbook's part of a relationship type, by the type's end.
func (b *bookParts) rel(suffix string) string {
	rels, err := b.p.rels(b.rels, path.Dir(b.wbPath))
	if err != nil {
		return ""
	}
	for _, r := range rels {
		if strings.HasSuffix(r.Type, suffix) {
			return r.Target
		}
	}
	return ""
}

func relsOf(part string) string {
	return path.Join(path.Dir(part), "_rels", path.Base(part)+".rels")
}

const relsNS = "http://schemas.openxmlformats.org/package/2006/relationships"

// putRels writes a part's relationships; none, no part.
func (b *bookParts) putRels(part string, rels []*node) {
	if len(rels) > 0 {
		b.put(relsOf(part), el("Relationships", "xmlns", relsNS).with(rels...).part())
	}
}

// addRel adds a relationship to a part, and gives its id.
func (b *bookParts) addRel(part, typ, target string) string {
	name := relsOf(part)
	raw, err := b.p.read(name)
	if err != nil {
		raw = []byte(xmlHead + `<Relationships xmlns="` + relsNS + `"></Relationships>`)
	}
	id := ""
	for n := 1; ; n++ {
		if id = fmt.Sprintf("rId%d", n); !bytes.Contains(raw, []byte(`"`+id+`"`)) {
			break
		}
	}
	b.put(name, beforeEnd(raw, "Relationships", el("Relationship", "Id", id, "Type", typ, "Target", target).String()))
	return id
}

// typed gives a part its content type.
func (b *bookParts) typed(part, ct string) {
	raw, err := b.p.read("[Content_Types].xml")
	if err != nil {
		return
	}
	b.put("[Content_Types].xml", beforeEnd(raw, "Types", el("Override", "PartName", "/"+part, "ContentType", ct).String()))
}

// typeOf is a part's content type, and whether it is that of its extension.
func (b *bookParts) typeOf(part string) (ct string, byEnd bool) {
	raw, err := b.p.read("[Content_Types].xml")
	if err != nil {
		return "", false
	}
	if raw, _ = unprefix(raw); raw == nil {
		return "", false
	}
	types, err := readNode(raw)
	if err != nil {
		return "", false
	}
	for _, k := range types.kids {
		if k.is("Override") && strings.EqualFold(strings.TrimPrefix(k.get("PartName"), "/"), part) {
			return k.get("ContentType"), false
		}
	}
	for _, k := range types.kids {
		if k.is("Default") && strings.EqualFold(k.get("Extension"), strings.TrimPrefix(path.Ext(part), ".")) {
			return k.get("ContentType"), true
		}
	}
	return "", false
}

// free is a name for a part like name that no part has: chart4.xml.
func (b *bookParts) free(name string) string {
	ext := path.Ext(name)
	base := strings.TrimRight(strings.TrimSuffix(name, ext), "0123456789")
	for n := 1; ; n++ {
		if to := base + strconv.Itoa(n) + ext; !b.has(to) {
			return to
		}
	}
}

// nextSheet is a number no sheet has, nor the part of one.
func (b *bookParts) nextSheet() int {
	most := 0
	raw, _ := b.p.read(b.wbPath)
	if n, err := readNode(raw); err == nil {
		if l := n.kid("sheets"); l != nil {
			for _, s := range l.kids {
				v, _ := strconv.Atoi(s.get("sheetId"))
				most = max(most, v)
			}
		}
	}
	for n := most + 1; ; n++ {
		if !b.has(path.Join(path.Dir(b.wbPath), "worksheets", fmt.Sprintf("sheet%d.xml", n))) {
			return n
		}
	}
}

// sliced tells whether a table has slicers.
func (b *bookParts) sliced(t tablePart) bool {
	for name := range b.at {
		if !strings.HasPrefix(name, "xl/slicercaches/") {
			continue
		}
		raw, _ := b.p.read(name)
		for _, m := range slicerOf.FindAllSubmatch(raw, -1) {
			if string(m[1]) == strconv.Itoa(tableNumber(t.xml)) {
				return true
			}
		}
	}
	return false
}

// file writes the parts as a file. The results its sheets were vouched for hold
// still; it is for the editor alone, which knows which.
func (b *bookParts) file() ([]byte, error) { return zipped(b.list, b.p, false) }

// relativeTo is a part's name as the relationships of another write it.
func relativeTo(part, target string) string {
	from, to := strings.Split(path.Dir(part), "/"), strings.Split(target, "/")
	for len(from) > 0 && len(to) > 1 && from[0] == to[0] {
		from, to = from[1:], to[1:]
	}
	return strings.Repeat("../", len(from)) + strings.Join(to, "/")
}
