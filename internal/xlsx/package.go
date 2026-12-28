package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"errors"
	"fmt"
	"hash/crc32"
	"html"
	"io"
	"io/fs"
	"path"
	"regexp"
	"runtime"
	"slices"
	"sort"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// patches are fixes applied to the package XML when saving, where excelize
// has no API or gets things wrong. They are keyed by sheet name.
type patches struct {
	plainCols  map[string]bool            // drop column styles
	noFilter   map[string]bool            // drop the sheet filter
	dynamic    map[string]map[string]bool // cells to mark as dynamic arrays
	plain      map[string]map[string]bool // cells to unmark
	sheetEdits []sheetEdit                // renamed and deleted sheets
	// rangeRewrites update chart and table ranges for moved rows and
	// columns, renamed sheets, and rows appended to a table, in order.
	rangeRewrites []func(string) string
	// chartFrom is where they begin for a chart part put in since the file
	// was opened: what it reads was up to date with those before.
	chartFrom map[string]int
	// tables are the Excel tables of the file as opened; tableXML their
	// parts as saved, by lower-cased part name (see fixTables).
	tables   []tableSource
	tableXML map[string][]byte
	// columnRenames are table columns renamed after their headers, which
	// the formulas naming them follow.
	columnRenames []*columnRename
	// results are formula results to store, by lower-cased sheet and
	// cell; an Empty one removes the stored result (see recalc.go).
	results map[string]map[string]grid.Cell
	// Empty formula caches omitted by excelize, by original value kind.
	blanks map[string]map[string]grid.Kind
	// stamp vouches for the stored results (see stamp.go).
	stamp       bool
	legacyModes bool
	// unsure are the results it does not vouch for (see unsureText).
	unsure string
	// touched are the cells whose values changed, by lower-cased sheet;
	// charts drawing them lose their cached copy of the data.
	touched Marks
	// advanced are sheets whose rows a filter hides that keeps no range or
	// choices of its own (Excel's advanced filter).
	advanced map[string]bool
	// noTabColor are sheets whose tab colour is removed.
	noTabColor map[string]bool
	// Selected tabs are recorded in each sheet's own view, chart sheets too.
	hidTab, selectTab bool
	// threadMoves are moves of cells, in order, that comment threads
	// follow (see moveThreads).
	threadMoves []threadMove
	// notesChanged are sheets whose notes were added, moved or removed:
	// their drawings get one note shape per note (see fitNoteShapes).
	notesChanged map[string]bool
	// conds are the sheets' conditional formats, which excelize never
	// holds (see linefix.go).
	conds map[string]*condSection
	// x14Rules are what the session's edits of lines and sheets do to each
	// sheet's validations in Excel 2010's extension list, which excelize
	// neither reads nor moves, in order, by sheet: applied when saving
	// (see moveX14Validations).
	x14Rules map[string][]func([]byte) []byte
	// dvOrder is the order of the ranges of validations cut in the session,
	// by sheet and by the cells they name (see Editor.cutValidations).
	dvOrder map[string]map[string]string
	// errorCells are cells holding an error value as a constant (#N/A
	// typed in or pasted as a value), by sheet, which excelize cannot
	// write: it writes them as text, and they are retyped here.
	errorCells map[string]map[string]bool
	// renameName rewrites a formula on a sheet ("" for a chart's and the
	// like) for a name renamed; nil when none was (see names.go).
	renameName func(f, home string) string
	// newTables and goneTables are the parts of Excel tables made and taken
	// away, by lower-cased name (see tables_parts.go).
	newTables, goneTables map[string]bool
	// cellFormulas rewrites the formulas of cells, by sheet and cell, when
	// saving: their results stand.
	cellFormulas func(f, sheet string, row, col int) string
	// follow brings what names cells outside the grid up to the session's
	// edits, by sheet as now named, and book the parts of no sheet (see
	// follow.go). nil for a new workbook.
	follow map[string]*follower
	sorted map[string]sortedFilter
	// filters are filters set anew, by sheet.
	filters map[string]*filter.Filter
	// opened is the file as opened, for what excelize does not keep of it.
	opened   []byte
	openedAs *openedAs // it, as read once (see openedPkg)
	book     follower
	// dimensions are the used ranges of the sheets the session changed, by
	// lower-cased name.
	dimensions map[string]grid.Range
}

// rewrites tells whether saving changes what formulas say or what they
// read. In particular, excelize writes pasted and spilled errors as text
// until retypeErrors: the calculator needs their final type too.
func (p *patches) rewrites() bool {
	return len(p.sheetEdits)+len(p.newTables)+len(p.goneTables)+len(p.filters) > 0 || p.renameName != nil || p.cellFormulas != nil || hasCells(p.errorCells)
}

// follows tells whether anything an edit did has parts to follow it: a sheet
// copied has steps of its own.
func (p *patches) follows() bool {
	for _, w := range p.follow {
		if len(w.steps) > 0 {
			return true
		}
	}
	return len(p.book.steps) > 0
}

// sheetEdit is a renamed sheet, or a deleted one when to is empty.
type sheetEdit struct {
	from, to string
	tables   []string // the Excel tables that went with a deleted sheet
}

// in is a formula after the edit.
func (s sheetEdit) in(f string) string {
	if s.to != "" {
		return formula.RenameSheet(f, s.from, s.to)
	}
	return formula.DropTables(formula.DropSheet(f, s.from), s.tables)
}

func newPatches() *patches {
	return &patches{chartFrom: map[string]int{}, plainCols: map[string]bool{}, noFilter: map[string]bool{}, advanced: map[string]bool{}, dynamic: map[string]map[string]bool{}, plain: map[string]map[string]bool{}, noTabColor: map[string]bool{}, errorCells: map[string]map[string]bool{}, notesChanged: map[string]bool{}, conds: map[string]*condSection{}, x14Rules: map[string][]func([]byte) []byte{}, dvOrder: map[string]map[string]string{}}
}

// markCell records whether a cell holds a dynamic array formula.
func (p *patches) markCell(sheet, cell string, dynamic bool) {
	add, del := p.plain, p.dynamic
	if dynamic {
		add, del = p.dynamic, p.plain
	}
	if add[sheet] == nil {
		add[sheet] = map[string]bool{}
	}
	add[sheet][cell] = true
	delete(del[sheet], cell)
}

// cellMarks are what is marked of single cells, by sheet.
func (p *patches) cellMarks() []map[string]map[string]bool {
	return []map[string]map[string]bool{p.dynamic, p.plain, p.errorCells}
}

// moveCells has the marks of a sheet's cells follow them where move says
// their cells went, as the attribute excelize keeps on a cell does.
func (p *patches) moveCells(sheet string, move func(r, c int) (int, int, bool)) {
	for _, m := range p.cellMarks() {
		if len(m[sheet]) == 0 {
			continue
		}
		now := map[string]bool{}
		for cell := range m[sheet] {
			row, col, _ := grid.ParseCell(cell)
			if r, c, ok := move(row, col); ok {
				now[grid.CellName(r, c)] = true
			}
		}
		m[sheet] = now
	}
}

func (p *patches) rename(from, to string) {
	if v, ok := p.follow[from]; ok {
		delete(p.follow, from)
		p.follow[to] = v
	}
	if v, ok := p.sorted[from]; ok {
		delete(p.sorted, from)
		p.sorted[to] = v
	}
	if v, ok := p.conds[from]; ok {
		p.conds[to] = v
		delete(p.conds, from)
	}
	if v, ok := p.x14Rules[from]; ok {
		p.x14Rules[to] = v
		delete(p.x14Rules, from)
	}
	if v, ok := p.dvOrder[from]; ok {
		p.dvOrder[to] = v
		delete(p.dvOrder, from)
	}
	if p.notesChanged[from] {
		p.notesChanged[to] = true
		delete(p.notesChanged, from)
	}
	for i := range p.threadMoves {
		if strings.EqualFold(p.threadMoves[i].sheet, from) {
			p.threadMoves[i].sheet = to
		}
	}
	for _, m := range []map[string]bool{p.plainCols, p.noFilter, p.advanced, p.noTabColor} {
		if v, ok := m[from]; ok {
			m[to] = v
			delete(m, from)
		}
	}
	for _, m := range p.cellMarks() {
		if v, ok := m[from]; ok {
			m[to] = v
			delete(m, from)
		}
	}
}

var (
	colStyle   = regexp.MustCompile(`(<col\b[^>]*?) style="\d+"`)
	autoFilter = regexp.MustCompile(`(?s)<autoFilter\b[^>]*?(/>|>.*?</autoFilter>)`)
	cellTag    = regexp.MustCompile(`<c r="([A-Z]+[0-9]+)"[^>]*>`)
	cmAttr     = regexp.MustCompile(` cm="\d+"`)
)

// Dynamic array formulas reference this cell metadata (as cm="1"), the
// same part Excel 365 and XlsxWriter write.
const (
	metadataPart = "xl/metadata.xml"
	metadataType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata"
	metadataCT   = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
	metadataXML  = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" +
		`<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">` +
		`<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>` +
		`<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>` +
		`<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`
)

type zipPart struct {
	name string
	data []byte
}

// writeWorkbook writes a workbook, which the editor goes on editing after.
//
// Writing trims the empty rows from every worksheet excelize holds in
// memory, but excelize finds row n at index n-1, so it then drops the
// sheets it read from the file, to read them again, dense, on their next
// edit. A sheet made in this session (NewSheet) it keeps, trimmed: the
// next edit finds row n in another row's place, and the sheet saves with
// rows out of order, or twice, which Excel repairs. Every worksheet was
// just written to the package, so writeWorkbook drops them all, and each
// is read back as a sheet from the file is.
func writeWorkbook(f *excelize.File) ([]zipPart, error) {
	rows := takeRows(f)
	written := map[string][]byte{}
	var wg fault.Group
	var mu sync.Mutex
	for part, write := range rows {
		wg.Go("writing rows", func() {
			b := write()
			mu.Lock()
			defer mu.Unlock()
			written[part] = b
		})
	}
	pw := &partsWriter{f: f}
	was := f.ZipWriter
	f.ZipWriter = func(io.Writer) excelize.ZipWriter { return pw }
	_, err := f.WriteToBuffer()
	f.ZipWriter = was
	wg.Wait()
	if err != nil {
		return nil, err
	}
	for i, zp := range pw.list {
		if b, ok := written[zp.name]; ok {
			pw.list[i].data = putRows(zp.data, b)
			f.Pkg.Store(zp.name, pw.list[i].data)
		}
	}
	f.Sheet.Range(func(k, _ any) bool {
		f.Sheet.Delete(k)
		return true
	})
	return pw.list, nil
}

// partsWriter takes the parts excelize writes as they are, where a zip file
// would have each deflated, only to be inflated again to go on with.
type partsWriter struct {
	f    *excelize.File
	list []zipPart
}

func (w *partsWriter) Create(name string) (io.Writer, error) {
	w.list = append(w.list, zipPart{name: name})
	return partWriter{w, len(w.list) - 1}, nil
}

func (w *partsWriter) AddFS(fs.FS) error { return errors.ErrUnsupported }
func (w *partsWriter) Close() error      { return nil }

type partWriter struct {
	w *partsWriter
	i int
}

// Write keeps a part excelize holds in memory without copying it: excelize
// puts a new one in its place rather than write into it, and so does
// serialize. Any other write may reuse its buffer, and is copied.
func (pw partWriter) Write(b []byte) (int, error) {
	zp := &pw.w.list[pw.i]
	if held, ok := pw.w.f.Pkg.Load(zp.name); ok && zp.data == nil && len(b) > 0 {
		if h, _ := held.([]byte); len(h) == len(b) && &h[0] == &b[0] {
			zp.data = b[:len(b):len(b)]
			return len(b), nil
		}
	}
	zp.data = append(zp.data, b...)
	return len(b), nil
}

// pkgOf is a package of parts held in memory.
func pkgOf(list []zipPart) *pkg {
	p := &pkg{files: make(map[string]*zip.File, len(list)), now: make(map[string][]byte, len(list))}
	for _, zp := range list {
		k := strings.ToLower(zp.name)
		p.files[k] = &zip.File{FileHeader: zip.FileHeader{Name: zp.name, UncompressedSize64: uint64(len(zp.data))}}
		p.now[k] = zp.data
	}
	return p
}

// noteAdvanced notes the sheets an advanced filter hides rows of.
func (p *patches) noteAdvanced(wb *grid.Workbook) {
	for _, s := range wb.Sheets {
		if s.FilterMode && !s.FilterChoice {
			p.advanced[s.Name] = true
		}
	}
}

// keepsFilterMode tells whether a sheet is saved as one a filter hides rows
// of; choice, whether its filter holds what was chosen in it.
func (p *patches) keepsFilterMode(sheet string, choice bool) bool {
	return !p.noFilter[sheet] && (choice || p.advanced[sheet])
}

// noFilterMode takes the mark away as excelize writes it, or as the file had it
// in a sheet excelize never read.
func noFilterMode(b []byte) []byte {
	head := b
	if i := bytes.Index(b, []byte("<sheetData")); i >= 0 {
		head = b[:i]
	}
	if at := filterModeOn.FindIndex(head); at != nil {
		return slices.Concat(b[:at[0]], b[at[1]:])
	}
	return b
}

var filterModeOn = regexp.MustCompile(` filterMode="(?:true|1)"`)

// serialize writes the workbook and applies the patches:
//
//   - AutoFilter marks a sheet as having a filter applied (filterMode)
//     even with no criteria; a filter without criteria hides nothing, so
//     the flag is dropped.
//   - Column styles cannot be removed through excelize without rewriting
//     every cell in those columns (Excel stores "format the whole sheet" as
//     a style on columns A:XFD); they are dropped from <col> directly.
//   - excelize cannot remove a sheet filter; the <autoFilter> element is
//     dropped (the caller removes its defined name through excelize).
//   - Dynamic array formulas need a cm attribute pointing at cell metadata,
//     which excelize cannot set.
func serialize(f *excelize.File, pt *patches) ([]byte, error) {
	list, p, err := patched(f, pt)
	if err != nil {
		return nil, err
	}
	return zipped(list, p, false)
}

// patched is the workbook's parts as serialize writes them, and the package
// they come from.
func patched(f *excelize.File, pt *patches) ([]zipPart, *pkg, error) {
	if pt != nil && pt.stamp {
		if err := f.SetCustomProps(excelize.CustomProperty{Name: stampName, Value: strings.TrimSpace(stampVersion(pt.legacyModes) + stampPlaceholder + " " + pt.unsure)}); err != nil {
			return nil, nil, err
		}
	}
	list, err := writeWorkbook(f)
	if err != nil {
		return nil, nil, err
	}
	byName := map[string]int{}
	for i, zp := range list {
		if zp.name == "[Content_Types].xml" {
			list[i].data = sortedDefaults(zp.data)
		}
		byName[zp.name] = i
	}
	if pt == nil {
		pt = newPatches()
	}

	// Resolve sheet names to their parts.
	partOf := map[string]string{}
	p := pkgOf(list)
	wbPath, wbRels, sheets, err := p.workbookParts()
	if err != nil {
		return nil, nil, err
	}
	for name, part := range sheets {
		partOf[part] = name
	}

	cm := ""
	if hasCells(pt.dynamic) {
		if cm, err = ensureMetadata(p, &list, byName, wbPath, wbRels); err != nil {
			return nil, nil, err
		}
	}

	if len(pt.sheetEdits) > 0 {
		for i, zp := range list {
			list[i].data = applySheetEdits(zp.name, zp.data, pt.sheetEdits)
		}
	}
	pt.asOpened(list, wbPath)
	if pt.follows() {
		homes := p.partHomes(sheets)
		for i, zp := range list {
			if _, sheet := partOf[zp.name]; sheet || !followsPart(zp.name) {
				continue
			}
			w := &pt.book
			if home, ok := homes[strings.ToLower(zp.name)]; ok {
				if w = pt.follow[home]; w == nil {
					continue // of a sheet made in this session
				}
			}
			list[i].data = w.part(zp.name, zp.data, false)
		}
	}
	for i, zp := range list {
		if !strings.HasPrefix(zp.name, "xl/charts/chart") || !strings.HasSuffix(zp.name, ".xml") {
			continue
		}
		list[i].data = freshCaches(list[i].data, pt.rangeRewrites[pt.chartFrom[zp.name]:], &pt.touched)
	}

	for name, part := range sheets {
		if !pt.notesChanged[name] {
			continue
		}
		dir := path.Dir(part)
		rels, err := p.rels(path.Join(dir, "_rels", path.Base(part)+".rels"), dir)
		if err != nil {
			continue
		}
		sheetXML := list[byName[part]].data
		legacy := ""
		if m := legacyDrawing.FindSubmatch(sheetXML); m != nil {
			legacy = string(m[1])
		}
		comments, vml := -1, -1
		for _, r := range rels {
			i, ok := byName[r.Target]
			switch {
			case !ok:
			case strings.HasSuffix(r.Type, "/comments"):
				comments = i
			case strings.HasSuffix(r.Type, "/vmlDrawing") && r.ID == legacy:
				vml = i
			}
		}
		if comments >= 0 && vml >= 0 {
			list[vml].data = fitNoteShapes(list[vml].data, list[comments].data)
		}
	}
	if len(pt.threadMoves) > 0 {
		for name, part := range sheets {
			var moves []threadMove
			for _, m := range pt.threadMoves {
				if strings.EqualFold(m.sheet, name) {
					moves = append(moves, m)
				}
			}
			if len(moves) == 0 {
				continue
			}
			dir := path.Dir(part)
			rels, err := p.rels(path.Join(dir, "_rels", path.Base(part)+".rels"), dir)
			if err != nil {
				continue
			}
			for _, r := range rels {
				if i, ok := byName[r.Target]; ok && strings.HasSuffix(r.Type, "/threadedComment") {
					list[i].data = moveThreads(list[i].data, moves)
				}
			}
		}
	}
	if len(pt.newTables)+len(pt.goneTables) > 0 {
		if err := attachTables(pt, p, &list, byName, sheets); err != nil {
			return nil, nil, err
		}
	}
	for i, zp := range list {
		if b, ok := pt.tableXML[strings.ToLower(zp.name)]; ok {
			list[i].data = b
		}
		if strings.HasPrefix(zp.name, "xl/drawings/") && strings.HasSuffix(zp.name, ".xml") {
			list[i].data = declareNamespaces(zp.data)
		}
		if zp.name == "xl/workbook.xml" || zp.name == wbPath {
			if pt.opened != nil {
				zp.data = pt.bookSettings(zp.data)
			}
			// Left behind when the last defined name is deleted.
			list[i].data = hideRecords(bytes.Replace(zp.data, []byte("<definedNames></definedNames>"), nil, 1))
			if len(pt.columnRenames) > 0 {
				list[i].data = rewriteFormulas(list[i].data, func(f string) string {
					return pt.renameColumns(f, func(*columnRename) bool { return false })
				})
			}
		}
		sheet, ok := partOf[zp.name]
		if !ok {
			if pt.opened != nil && strings.EqualFold(zp.name, stylesPart) {
				list[i].data = pt.styleSettings(list[i].data, zp.name)
			}
			list[i].data = pt.renameNameElsewhere(zp.name, list[i].data)
			continue
		}
		b := zp.data
		if pt.opened != nil {
			b = pt.sheetSettings(b, sheet)
		}
		if f := pt.filters[sheet]; f != nil {
			b = pt.setFilter(b, f)
		}
		if d, ok := pt.dimensions[strings.ToLower(sheet)]; ok {
			b = withDimension(b, d)
		}
		if !pt.keepsFilterMode(sheet, bytes.Contains(b, []byte("<filterColumn"))) {
			b = noFilterMode(b)
			b = bytes.Replace(b, []byte(`<sheetPr></sheetPr>`), nil, 1)
		}
		if pt.plainCols[sheet] {
			b = colStyle.ReplaceAll(b, []byte("$1"))
		}
		if pt.noFilter[sheet] {
			b = autoFilter.ReplaceAll(b, nil)
		}
		if pt.noTabColor[sheet] {
			b = tabColor.ReplaceAll(b, nil)
		}
		if sec := pt.conds[sheet]; sec != nil && !sec.empty() {
			b = writeConds(b, sec)
		}
		if order := pt.dvOrder[sheet]; len(order) > 0 {
			b = orderValidations(b, order)
		}
		if was, ok := pt.sorted[sheet]; ok && !pt.noFilter[sheet] {
			if pt.filters[sheet] != nil {
				was.cols = nil
			}
			b = pt.follow[sheet].resorted(b, was)
		}
		b = pt.wholeTags(b, sheet)
		if w := pt.follow[sheet]; w != nil && len(w.steps) > 0 {
			b = w.sheet(b)
		}
		if fns := pt.x14Rules[sheet]; len(fns) > 0 {
			b = moveX14Validations(b, fns)
		}
		b = orderRules(b)
		if pt.renameName != nil {
			b = ruleFormulas(b, func(f string) string { return pt.renameName(f, sheet) })
			if i := bytes.LastIndex(b, []byte("sheetData>")); i >= 0 {
				b = append(b[:i:i], eachControl(b[i:], func(_, f string) string { return pt.renameName(f, sheet) })...)
			}
		}
		if pt.cellFormulas != nil {
			b = rewriteCellFormulas(b, func(f string, row, col int) string { return pt.cellFormulas(f, sheet, row, col) })
		}
		if dyn, plain := pt.dynamic[sheet], pt.plain[sheet]; len(dyn)+len(plain) > 0 {
			b = patchCells(b, dyn, plain, cm)
		}
		if len(pt.columnRenames) > 0 {
			b = renameColumnsIn(b, sheet, pt)
		}
		key := strings.ToLower(sheet)
		if blanks := pt.blanks[key]; len(blanks) > 0 {
			b = restoreBlanks(b, blanks)
		}
		if res := pt.results[key]; len(res) > 0 {
			b = storeResults(b, res)
		}
		if errs := pt.errorCells[sheet]; len(errs) > 0 {
			b = retypeErrors(b, errs)
		}
		list[i].data = b
	}

	if pt.hidTab || pt.selectTab {
		// SetActiveSheet updates the workbook view but stops updating
		// selections at the first tab that is not a worksheet.
		active := f.GetActiveSheetIndex()
		for i, tab := range f.WorkBook.Sheets.Sheet {
			hidden := tab.State == "hidden" || tab.State == "veryHidden"
			if at, ok := byName[sheets[tab.Name]]; ok && (hidden || pt.selectTab) {
				list[at].data = selectedTab(list[at].data, i == active && !hidden)
			}
		}
	}
	if pt.stamp {
		// The tables made or gone are in the relationships as they are now.
		for _, zp := range list {
			if strings.HasSuffix(zp.name, ".rels") {
				p.now[strings.ToLower(zp.name)] = zp.data
			}
		}
		names, err := p.valueParts(false)
		if err != nil {
			return nil, nil, err
		}
		lower := map[string]int{}
		for i, zp := range list {
			lower[strings.ToLower(zp.name)] = i
		}
		fp := fingerprint(names, func(n string) []byte {
			if i, ok := lower[n]; ok {
				return list[i].data
			}
			return nil
		})
		i, ok := lower["docprops/custom.xml"]
		if !ok || !bytes.Contains(list[i].data, []byte(stampPlaceholder)) {
			return nil, nil, fmt.Errorf("internal error: the results stamp went missing")
		}
		list[i].data = bytes.Replace(list[i].data, []byte(stampPlaceholder), []byte(fp), 1)
	}

	return list, p, nil
}

// zipped writes parts as a file; loose, where it is for the next command of a
// run to read (see loose.go).
func zipped(list []zipPart, p *pkg, loose bool) ([]byte, error) {
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	list = slices.DeleteFunc(slices.Clip(list), func(zp zipPart) bool { return isFolder(zp.name) })
	if chain, chainRels := p.chainPart(); chain != "" {
		kept := make([]zipPart, 0, len(list))
		for _, zp := range list {
			switch strings.ToLower(zp.name) {
			case chain:
				continue // Excel makes it again (chain.go)
			case contentTypes, chainRels:
				zp.data = withoutChain(zp.data)
			}
			kept = append(kept, zp)
		}
		list = kept
	}
	if loose {
		size := 0
		for _, zp := range list {
			size += len(zp.data) + 2*len(zp.name) + 300
		}
		if loose = size < looseMost; loose {
			out.Grow(size)
		}
	}
	var packed []packedPart
	if !loose {
		packed = deflated(list)
	}
	for i, zp := range list {
		if loose {
			if err := storeLoose(zw, zp); err != nil {
				return nil, err
			}
			continue
		}
		if pk := packed[i]; pk.data != nil {
			w, err := createRaw(zw, &zip.FileHeader{Name: zp.name, Method: zip.Deflate, CRC32: pk.crc,
				CompressedSize64: uint64(len(pk.data)), UncompressedSize64: uint64(len(zp.data))})
			if err != nil {
				return nil, err
			}
			if _, err := w.Write(pk.data); err != nil {
				return nil, err
			}
			packed[i].data = nil
			continue
		}
		w, err := zw.CreateHeader(&zip.FileHeader{Name: zp.name, Method: zip.Deflate})
		if err != nil {
			return nil, err
		}
		if _, err := w.Write(zp.data); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

var (
	dimensionTag = regexp.MustCompile(`<dimension\b[^>]*?(?:/>|>\s*</dimension>)`)
	sheetPrEl    = regexp.MustCompile(`(?s)<sheetPr\b[^>]*/>|<sheetPr\b.*?</sheetPr>`)
	worksheetTag = regexp.MustCompile(`<worksheet\b[^>]*>`)
)

// withDimension sets the used range a sheet's part gives, which excelize does
// not maintain; some readers trust it. Through excelize it would take reading
// the whole sheet again, once it was written to compute in.
func withDimension(b []byte, r grid.Range) []byte {
	head := bytes.Index(b, []byte("<sheetData"))
	if head < 0 {
		return b
	}
	el := []byte(`<dimension ref="` + r.String() + `"></dimension>`)
	at := dimensionTag.FindIndex(b[:head])
	if at == nil {
		// After the sheet's properties, or first.
		after := sheetPrEl.FindIndex(b[:head])
		if after == nil {
			after = worksheetTag.FindIndex(b[:head])
		}
		if after == nil {
			return b
		}
		at = []int{after[1], after[1]}
	}
	return slices.Concat(b[:at[0]], el, b[at[1]:])
}

// packedPart is a part deflated, and the checksum of what it was; no data
// where it is left to the zip writer.
type packedPart struct {
	data []byte
	crc  uint32
}

// aside tells whether a part is deflated beside the others, not by the zip
// writer.
func aside(zp zipPart) bool {
	return len(zp.data) >= 64<<10 && !strings.ContainsFunc(zp.name, func(r rune) bool { return r > 126 })
}

// storeLoose stores a part, with the header zipped gives it.
func storeLoose(zw *zip.Writer, zp zipPart) error {
	fh := looseHeader(zp.name, levelFull)
	create := zw.CreateHeader
	if aside(zp) {
		fh.CRC32, fh.CompressedSize64, fh.UncompressedSize64 = crc32.ChecksumIEEE(zp.data), uint64(len(zp.data)), uint64(len(zp.data))
		create = func(fh *zip.FileHeader) (io.Writer, error) { return createRaw(zw, fh) }
	}
	w, err := create(fh)
	if err == nil {
		_, err = w.Write(zp.data)
	}
	return err
}

// deflated deflates the large parts, several at once, as the zip writer
// deflates them.
func deflated(list []zipPart) []packedPart {
	out := make([]packedPart, len(list))
	var parts fault.Group
	turn := make(chan struct{}, runtime.GOMAXPROCS(0))
	for i, zp := range list {
		if !aside(zp) {
			continue
		}
		parts.Go("packing a part", func() {
			turn <- struct{}{}
			defer func() { <-turn }()
			if b := deflate(zp.data, levelFull); b != nil {
				out[i] = packedPart{b, crc32.ChecksumIEEE(zp.data)}
			}
		})
	}
	parts.Wait()
	return out
}

func hasCells(m map[string]map[string]bool) bool {
	for _, cells := range m {
		if len(cells) > 0 {
			return true
		}
	}
	return false
}

// workbookParts returns the workbook part, its relationships part, and the
// part of each worksheet by sheet name.
func (p *pkg) workbookParts() (wbPath, relsPath string, sheets map[string]string, err error) {
	wbPath = "xl/workbook.xml"
	if rels, err := p.rels("_rels/.rels", ""); err == nil {
		for _, r := range rels {
			if strings.HasSuffix(r.Type, "/officeDocument") {
				wbPath = r.Target
			}
		}
	}
	list, err := p.sheetList(wbPath)
	if err != nil {
		return "", "", nil, fmt.Errorf("reading workbook: %w", err)
	}
	dir := path.Dir(wbPath)
	relsPath = path.Join(dir, "_rels", path.Base(wbPath)+".rels")
	rels, err := p.rels(relsPath, dir)
	if err != nil {
		return "", "", nil, err
	}
	byID := map[string]string{}
	for _, r := range rels {
		byID[r.ID] = r.Target
	}
	sheets = map[string]string{}
	for _, s := range list {
		if t, ok := byID[s.relID()]; ok {
			sheets[s.Name] = t
		}
	}
	return wbPath, relsPath, sheets, nil
}

// sheetList are the sheets the workbook part names. Its names are passed over, which may
// be thousands (each style laid is recorded in one), and an edit asks several times.
func (p *pkg) sheetList(wbPath string) ([]xSheet, error) {
	if b, err := p.raw(wbPath); err == nil {
		from, to := bytes.Index(b, []byte("<definedNames>")), bytes.LastIndex(b, []byte("</definedNames>"))
		if from >= 0 && to > from && !bytes.Contains(b, []byte("<!--")) {
			var wbx xWorkbook
			if xml.Unmarshal(slices.Concat(b[:from], b[to+len("</definedNames>"):]), &wbx) == nil {
				return wbx.Sheets, nil
			}
		}
	}
	var wbx xWorkbook
	err := p.decode(wbPath, &wbx)
	return wbx.Sheets, err
}

// ensureMetadata returns the cm index of dynamic array cell metadata,
// adding the metadata part when the package has none. It returns "" when
// existing metadata has no dynamic array entry; formulas then stay plain
// array formulas.
func ensureMetadata(p *pkg, list *[]zipPart, byName map[string]int, wbPath, relsPath string) (string, error) {
	rels, err := p.rels(relsPath, path.Dir(wbPath))
	if err != nil {
		return "", err
	}
	for _, r := range rels {
		if r.Type == metadataType {
			i, ok := byName[r.Target]
			if !ok {
				return "", nil
			}
			return dynamicArrayIndex((*list)[i].data), nil
		}
	}
	if _, taken := byName[metadataPart]; taken {
		return "", nil
	}
	ct, ok := byName["[Content_Types].xml"]
	ri, ok2 := byName[relsPath]
	if !ok || !ok2 {
		return "", nil
	}
	override := `<Override PartName="/` + metadataPart + `" ContentType="` + metadataCT + `"/></Types>`
	(*list)[ct].data = bytes.Replace((*list)[ct].data, []byte("</Types>"), []byte(override), 1)
	id := "rIdSheetsMetadata"
	rel := `<Relationship Id="` + id + `" Type="` + metadataType + `" Target="metadata.xml"/></Relationships>`
	(*list)[ri].data = bytes.Replace((*list)[ri].data, []byte("</Relationships>"), []byte(rel), 1)
	byName[metadataPart] = len(*list)
	*list = append(*list, zipPart{metadataPart, []byte(metadataXML)})
	return "1", nil
}

// dynamicArrayIndex finds the cellMetadata block (1-based, as cm uses)
// that points at the XLDAPR dynamic array properties.
func dynamicArrayIndex(data []byte) string {
	var md struct {
		Types []struct {
			Name string `xml:"name,attr"`
		} `xml:"metadataTypes>metadataType"`
		Future []struct {
			Name string `xml:"name,attr"`
			Bk   []struct {
				Props []struct {
					Dynamic string `xml:"fDynamic,attr"`
				} `xml:"extLst>ext>dynamicArrayProperties"`
			} `xml:"bk"`
		} `xml:"futureMetadata"`
		Cells []struct {
			Rc []struct {
				T int `xml:"t,attr"`
				V int `xml:"v,attr"`
			} `xml:"rc"`
		} `xml:"cellMetadata>bk"`
	}
	if xml.Unmarshal(data, &md) != nil {
		return ""
	}
	typ := 0
	for i, t := range md.Types {
		if t.Name == "XLDAPR" {
			typ = i + 1
		}
	}
	fut := -1
	for _, fm := range md.Future {
		if fm.Name != "XLDAPR" {
			continue
		}
		for i, bk := range fm.Bk {
			for _, p := range bk.Props {
				if p.Dynamic == "1" || p.Dynamic == "true" {
					fut = i
				}
			}
			if fut >= 0 {
				break
			}
		}
	}
	if typ == 0 || fut < 0 {
		return ""
	}
	for i, bk := range md.Cells {
		for _, rc := range bk.Rc {
			if rc.T == typ && rc.V == fut {
				return fmt.Sprint(i + 1)
			}
		}
	}
	return ""
}

// patchCells sets or removes the cm attribute on the given cells.
func patchCells(b []byte, dynamic, plain map[string]bool, cm string) []byte {
	return cellTag.ReplaceAllFunc(b, func(tag []byte) []byte {
		ref := cellTag.FindSubmatch(tag)[1]
		dyn := dynamic[string(ref)]
		if !dyn && !plain[string(ref)] {
			return tag
		}
		tag = cmAttr.ReplaceAll(tag, nil)
		if dyn && cm != "" {
			end := len(tag) - 1
			if bytes.HasSuffix(tag, []byte("/>")) {
				end--
			}
			tag = append(tag[:end:end], append([]byte(` cm="`+cm+`"`), tag[end:]...)...)
		}
		return tag
	})
}

var formulaText = regexp.MustCompile(`(<(?:f|formula|formula1|formula2|c:f|definedName)\b[^>]*>)([^<]*)(</[a-zA-Z:0-9]+>)`)

// applySheetEdits rewrites sheet references inside formula-bearing parts:
// cell formulas, conditional formats and validations in worksheets, and (for
// deleted sheets) names.
func applySheetEdits(name string, b []byte, edits []sheetEdit) []byte {
	// Charts are left to rangeRewrites, which hold renames and deletions
	// in order with the other changes to chart ranges.
	isSheet := strings.HasPrefix(name, "xl/worksheets/") && strings.HasSuffix(name, ".xml")
	isBook := name == "xl/workbook.xml"
	if !isSheet && !isBook {
		return b
	}
	transform := func(f string) string {
		for _, e := range edits {
			f = e.in(f)
		}
		return f
	}
	b = rewriteFormulas(b, transform)
	return b
}

// knownNamespaces maps the prefixes drawing parts use to their namespaces.
var knownNamespaces = map[string]string{
	"a":     "http://schemas.openxmlformats.org/drawingml/2006/main",
	"a14":   "http://schemas.microsoft.com/office/drawing/2010/main",
	"a16":   "http://schemas.microsoft.com/office/drawing/2014/main",
	"c":     "http://schemas.openxmlformats.org/drawingml/2006/chart",
	"cx":    "http://schemas.microsoft.com/office/drawing/2014/chartex",
	"dgm":   "http://schemas.openxmlformats.org/drawingml/2006/diagram",
	"mc":    "http://schemas.openxmlformats.org/markup-compatibility/2006",
	"pic":   "http://schemas.openxmlformats.org/drawingml/2006/picture",
	"r":     "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
	"sle15": "http://schemas.microsoft.com/office/drawing/2012/slicer",
	"xdr":   "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
}

var (
	usedPrefix     = regexp.MustCompile(`</?([A-Za-z][A-Za-z0-9]*):[A-Za-z]|\s([A-Za-z][A-Za-z0-9]*):[A-Za-z]+=`)
	declaredPrefix = regexp.MustCompile(`xmlns:([A-Za-z][A-Za-z0-9]*)=`)
	rootTag        = regexp.MustCompile(`<[A-Za-z][A-Za-z0-9]*:?[A-Za-z]*\b`)
)

// declareNamespaces adds declarations for prefixes a part uses but no
// longer declares. excelize rewrites drawings when rows or columns move and
// drops declarations Excel puts on inner elements (xmlns:c on c:chart),
// which leaves a file Excel has to repair.
func declareNamespaces(b []byte) []byte {
	// Only declarations on the root element cover the whole part; one on an
	// inner element (as excelize writes for the charts it adds) covers just
	// that element.
	start := 0
	if bytes.HasPrefix(b, []byte("<?xml")) {
		start = bytes.Index(b, []byte("?>")) + 2
	}
	loc := rootTag.FindIndex(b[start:])
	if loc == nil {
		return b
	}
	at := start + loc[1]
	end := bytes.IndexByte(b[at:], '>')
	if end < 0 {
		return b
	}
	declared := map[string]bool{"xml": true, "xmlns": true}
	for _, m := range declaredPrefix.FindAllSubmatch(b[at:at+end], -1) {
		declared[string(m[1])] = true
	}
	var add []string
	seen := map[string]bool{}
	for _, m := range usedPrefix.FindAllSubmatch(b, -1) {
		p := string(m[1])
		if p == "" {
			p = string(m[2])
		}
		if declared[p] || seen[p] {
			continue
		}
		seen[p] = true
		if ns, ok := knownNamespaces[p]; ok {
			add = append(add, ` xmlns:`+p+`="`+ns+`"`)
		}
	}
	if len(add) == 0 {
		return b
	}
	sort.Strings(add)
	return append(b[:at:at], append([]byte(strings.Join(add, "")), b[at:]...)...)
}

// rewriteFormulas applies fn to the text of formula-bearing elements.
func rewriteFormulas(b []byte, fn func(string) string) []byte {
	return formulaText.ReplaceAllFunc(b, func(m []byte) []byte {
		g := formulaText.FindSubmatch(m)
		text := html.UnescapeString(string(g[2]))
		out := fn(text)
		if out == text {
			return m
		}
		var esc bytes.Buffer
		xml.EscapeText(&esc, []byte(out))
		return append(append(append([]byte{}, g[1]...), esc.Bytes()...), g[3]...)
	})
}

// stripStyles resets the style of every cell and row the reader saw
// styled. Column styles are dropped at save time (see serialize).
func stripStyles(f *sheetFile, sheet string, lay *layout) error {
	if lay == nil {
		return nil
	}
	for _, r := range lay.rows {
		if err := f.SetRowStyle(sheet, r, r, 0); err != nil {
			return err
		}
	}
	for _, c := range lay.styledCells() {
		if err := f.SetCellStyle(sheet, grid.CellName(c.R1, c.C1), grid.CellName(c.R1, c.C2), 0); err != nil {
			return err
		}
	}
	return nil
}

var defaultType = regexp.MustCompile(`<Default [^>]*>(?:</Default>)?`)

// sortedDefaults has the types of file extensions in order: excelize adds those of all
// pictures there are, each time in another.
func sortedDefaults(b []byte) []byte {
	all := defaultType.FindAll(b, -1)
	if len(all) < 4 {
		return b
	}
	slices.SortStableFunc(all, bytes.Compare)
	i := 0
	return defaultType.ReplaceAllFunc(b, func([]byte) []byte { i++; return all[i-1] })
}
