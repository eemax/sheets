// Package xlsx reads, edits and formats .xlsx workbooks. Reading uses a
// streaming parser of the package XML (fast, and it sees shared formulas and
// cached values as stored); editing and formatting go through excelize.
package xlsx

import (
	"archive/zip"
	"bytes"
	"cmp"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"maps"
	"math"
	"path"
	"regexp"
	"runtime"
	"slices"
	"sort"
	"strconv"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/cache"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// Read loads a workbook from disk.
func Read(filename string) (*grid.Workbook, error) {
	if st, ok := HeldState(filename); ok && st != nil && !st.whole() {
		// Its size is asked for by few: the file is not written for it.
		wb, err := st.Cells()
		if err != nil {
			return nil, fmt.Errorf("%s: %w", filename, err)
		}
		wb.Path, wb.Size = filename, -1
		return wb, nil
	}
	data, err := readFile(filename)
	if err != nil {
		return nil, err
	}
	wb, err := ReadBytes(data)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", filename, err)
	}
	wb.Path = filename
	wb.Size = int64(len(data))
	if st, ok := HeldState(filename); ok && st != nil {
		if n, there := st.size(); there { // data may be the file not packed yet
			wb.Size = n
		}
	}
	return wb, nil
}

// ReadBytes parses an xlsx package held in memory. A large file is kept
// parsed in the cache, so reading it again skips the parse.
func ReadBytes(data []byte) (*grid.Workbook, error) {
	wb, _, err := readLaid(data, false)
	return wb, err
}

// readLaid is ReadBytes, and gives the sheets' layouts too: laid works them
// out when they are asked for, nil where it cannot. For who does not edit they are
// without the styled cells, but where the file is kept in the cache: the edit
// that follows takes them from there.
func readLaid(data []byte, editing bool) (wb *grid.Workbook, laid func() map[string]*layout, err error) {
	if st := stateOf(data); st != nil {
		wb, err := st.Cells()
		return wb, st.layouts, err
	}
	if len(data) < cache.MinSize || cache.Disabled() || inMemory() {
		wb, lays, _, err := parseFor(data, editing)
		return wb, func() map[string]*layout { return lays }, err
	}
	key := cache.Key("xlsx", data)
	if b, ok := cache.Get(key); ok {
		wb := &grid.Workbook{}
		if pending, lays, rest, ok := cutLayouts(b); ok && wb.UnmarshalBinary(rest) == nil {
			if pending {
				wb.Resolver = &calc{wb: wb}
			}
			wb.Linked = linkedIn(data)
			lays = bytes.Clone(lays) // not all of b
			return wb, func() map[string]*layout { return decodeLayouts(lays) }, nil
		}
		cache.Remove(key)
	}
	wb, lays, _, err := parseFor(data, true)
	if err != nil {
		return nil, nil, err
	}
	// The cache holds cells and layouts, not the evidence of broken XML.
	if Damage(wb) != nil {
		return wb, func() map[string]*layout { return lays }, nil
	}
	if head, err := encodeLayouts(wb.Resolver != nil, lays); err == nil {
		cache.PutFrom(key, func(w io.Writer) error {
			if _, err := w.Write(head); err != nil {
				return err
			}
			return wb.WriteBinary(w)
		})
	}
	return wb, func() map[string]*layout { return lays }, nil
}

// layout is formatting the reader saw that the grid model does not carry:
// which cells, rows and columns have a style. Stripping resets exactly
// these instead of sweeping a rectangle, which on a sparse sheet would mean
// millions of cells.
type layout struct {
	drawing bool         // the sheet has charts or pictures
	cells   []grid.Range // runs of styled cells within one row, but for those of runs
	runs    *styledRuns  // those, of a version whose looks are at hand (see styledCells)
	// jumbled: a row of cells stands above one before it.
	jumbled bool
	rows    []int // rows with a row-level style
	// spills maps the anchor cell of each dynamic array formula (Excel 365
	// spilling formulas) to the range its result currently fills.
	spills map[[2]int]grid.Range
	// wide are those of spills that fill more than their own cell, once an edit has asked
	// (wideSpills); nil before.
	wide   map[[2]int]grid.Range
	tables []tablePart
	links  []rawLink // while reading
	conds  bool      // the sheet has conditional formats
	styled bool      // a column has a style
	// valueMeta: a cell carries value metadata (see richerrors.go).
	valueMeta bool
	// extra: the cells or shared strings have runs, phonetics or other
	// metadata that only the file holds. extension says what of a cell
	// excelize cannot write.
	extra     bool
	extension string
	// respelled: its XML is not written as Excel writes it (see scanner), or encoding/xml
	// had to read it.
	respelled bool
	torn      bool // see grid.Workbook.Torn
	unread    unreadCells
	// looks are the styles of its rows and cells, where they were asked for.
	looks *sheetLooks
	// sight is what of the part a Sight is made of, where that was asked for.
	sight *sightPart
	// unseen is a sight not made yet, of a version nobody may ever look at (see sighted),
	// and fitted what of it an act has to know: the rows as high as their text took.
	unseen *unseenSight
	fitted []RowSize
}

// unreadCells are the cells that hold something nobody can tell, the first by name.
type unreadCells struct {
	cells int
	texts int // those that name a text the file does not have
	first []string
}

const unreadNamed = 5

func (u *unreadCells) take(o unreadCells, sheet string) {
	u.cells, u.texts = u.cells+o.cells, u.texts+o.texts
	for _, ref := range o.first[:min(len(o.first), unreadNamed-len(u.first))] {
		if sheet != "" {
			ref = grid.QuoteSheet(sheet) + "!" + ref
		}
		u.first = append(u.first, ref)
	}
}

func (u *unreadCells) String() string {
	why := "a value that is no number or date"
	if u.texts > 0 {
		why = "the number of a text the file does not have"
		if u.texts < u.cells {
			why += ", or a value that is no number or date"
		}
	}
	which := strings.Join(u.first, ", ")
	if n := u.cells - len(u.first); n > 0 {
		which += fmt.Sprintf(" and %d more", n)
	}
	return fmt.Sprintf("%s what cannot be read (%s), and %s unknown, not empty: %s", map[bool]string{true: "1 cell holds", false: fmt.Sprintf("%d cells hold", u.cells)}[u.cells == 1], why,
		map[bool]string{true: "is", false: "are"}[u.cells == 1], which)
}

// styledRuns are the runs of styled cells of a version, made of its looks once somebody
// asks: they are as many as the cells, and most acts do not.
type styledRuns struct {
	once  fault.Once
	looks *sheetLooks
	cells []grid.Range
}

// styledCells are the runs of styled cells within one row.
func (l *layout) styledCells() []grid.Range {
	if l.runs == nil {
		return l.cells
	}
	l.runs.once.Do(func() { l.runs.cells, l.runs.looks = l.runs.looks.styled(), nil })
	return l.runs.cells
}

// unseenSight makes a sight when it is first asked for.
type unseenSight struct {
	once fault.Once
	make func() *sightPart
	made *sightPart
}

// sighted is what of the sheet a Sight is made of, nil where that was not asked for.
func (l *layout) sighted() *sightPart {
	if l.unseen == nil {
		return l.sight
	}
	l.unseen.once.Do(func() { l.unseen.made, l.unseen.make = l.unseen.make(), nil })
	return l.unseen.made
}

// cellsOver are the runs of styled cells in the rows of r.
func (l *layout) cellsOver(r grid.Range) []grid.Range {
	cells := l.styledCells()
	if l.jumbled {
		return cells
	}
	from, _ := slices.BinarySearchFunc(cells, r.R1, func(c grid.Range, row int) int { return cmp.Compare(c.R1, row) })
	n, _ := slices.BinarySearchFunc(cells[from:], r.R2+1, func(c grid.Range, row int) int { return cmp.Compare(c.R1, row) })
	return cells[from : from+n]
}

// tablePart is an Excel table (Insert › Table) as stored: its part, its
// range with the header and totals rows it counts, and the XML, which
// sheets rewrites itself when rows move (excelize misses tables stored
// under absolute paths and drops their totals rows).
type tablePart struct {
	part    string
	name    string
	ref     grid.Range
	headers int  // header rows at the top of ref (0 or 1)
	totals  int  // totals rows at the bottom
	filter  bool // the header row shows filter buttons
	choice  bool // something is chosen in them
	xml     []byte
}

// filterChoice finds the elements that hold what is chosen in a filter's
// column; a column without one only hides its button.
var filterChoice = regexp.MustCompile(`<(?:\w+:)?(?:filters|customFilters|top10|dynamicFilter|colorFilter|iconFilter)\b`)

// noHeight tells a row of height 0, which Excel takes for a hidden one.
func noHeight(ht string) bool {
	h, err := strconv.ParseFloat(ht, 64)
	return err == nil && h == 0
}

var errCompound = errors.New("file is password-protected or in the legacy .xls format; save it as an unencrypted .xlsx")

// oleMagic starts Compound File Binary files: legacy .xls, and .xlsx files
// encrypted with a password.
var oleMagic = []byte{0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1}

// parse reads a package. stamped is sheets' stamp where it vouches for the
// stored formula results though the file is flagged for recalculation.
func parse(data []byte) (wb *grid.Workbook, layouts map[string]*layout, stamped *stamp, err error) {
	return parseFor(data, true)
}

// parseFor is parse, without the styled cells of the layouts when nothing is
// to be edited.
func parseFor(data []byte, editing bool) (wb *grid.Workbook, layouts map[string]*layout, stamped *stamp, err error) {
	return parseSheets(data, editing, nil)
}

// parseSheets is parseFor down to the last row of each sheet that is wanted,
// all of them where last is nil (see pkg.last).
func parseSheets(data []byte, editing bool, last func(sheet string) int) (wb *grid.Workbook, layouts map[string]*layout, stamped *stamp, err error) {
	p, err := packageOf(data)
	if err != nil {
		return nil, nil, nil, err
	}
	p.reading, p.last = !editing, last
	return p.parse()
}

func packageOf(data []byte) (*pkg, error) {
	if bytes.HasPrefix(data, oleMagic) {
		return nil, errCompound
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, fmt.Errorf("not an xlsx file: %w", err)
	}
	if err := unpacks(zr, len(data)); err != nil {
		return nil, err
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, f := range zr.File {
		key := strings.ToLower(f.Name)
		if p.files[key] != nil && !isFolder(f.Name) && p.duplicate == "" {
			p.duplicate = f.Name
		}
		p.files[key] = f
	}
	return p, nil
}

// parse is parse for a package opened.
func (p *pkg) parse() (wb *grid.Workbook, layouts map[string]*layout, stamped *stamp, err error) {
	p.broken = &brokenParts{}
	if p.duplicate != "" {
		p.broken.ambiguous("duplicate package part %q", p.duplicate)
	}
	wbPath := "xl/workbook.xml"
	if rels, err := p.rels("_rels/.rels", ""); err == nil {
		for _, r := range rels {
			if strings.HasSuffix(r.Type, "/officeDocument") {
				wbPath = r.Target
			}
		}
	}
	var wbx xWorkbook
	book, err := p.raw(wbPath)
	if err == nil {
		err = xml.Unmarshal(book, &wbx)
	}
	if err != nil {
		return nil, nil, nil, fmt.Errorf("reading workbook: %w", err)
	}
	wbDir := path.Dir(wbPath)
	rels, err := p.rels(path.Join(wbDir, "_rels", path.Base(wbPath)+".rels"), wbDir)
	if err != nil {
		return nil, nil, nil, fmt.Errorf("reading workbook relationships: %w", err)
	}
	relByID := map[string]xRel{}
	var sstPath, stylesPath string
	for _, r := range rels {
		relByID[r.ID] = r
		switch {
		case strings.HasSuffix(r.Type, "/sharedStrings"):
			sstPath = r.Target
		case strings.HasSuffix(r.Type, "/styles"):
			stylesPath = r.Target
		}
	}

	p.broken.checkSheets(wbx.Sheets, relByID)
	p.checkWorkbookRefs(wbPath, book, relByID)
	// Begin must not give out the first rows under an ambiguous address.
	if p.early != nil && p.broken.address != "" {
		return nil, nil, nil, errors.New(p.broken.address)
	}
	wb = &grid.Workbook{Format: "xlsx", Formats: []grid.Format{{}}, Respelled: !asExcel(book)}
	if why := unsupportedLayout(wbPath, wbx.XMLName.Space, rels); why != "" {
		wb.PartDamage = append(wb.PartDamage, why)
	}
	if wbx.Pr != nil {
		wb.Date1904 = wbx.Pr.Date1904 == "1" || wbx.Pr.Date1904 == "true"
		p.date1904 = wb.Date1904
	}
	if c := wbx.Calc; c != nil {
		wb.Iterate = truthy(c.Iterate)
		wb.PrecisionAsDisplayed = c.FullPrecision == "0" || c.FullPrecision == "false"
	}
	stale := wbx.Calc != nil && truthy(wbx.Calc.FullCalcOnLoad)
	var stamping fault.Group // while the sheets are read
	defer stamping.Wait()

	sst := newSharedTexts() // read beside the sheets, which wait for those they name
	beside := func(place string, fn func(), failed func(*fault.Fault)) { fault.Go(place, fn, failed) }
	if p.rowless {
		beside = func(_ string, fn func(), _ func(*fault.Fault)) { fn() }
	}
	beside("the shared strings", func() {
		if sstPath == "" {
			sst.end(nil)
			return
		}
		sst.end(p.readPart(sstPath, func(x *scanner) error { return sst.read(x) }))
	}, func(f *fault.Fault) { sst.end(f) })
	defer sst.wait()   // nothing of the package is read once this returns
	var xfFmt []uint16 // cell style index → index into wb.Formats
	if stylesPath != "" {
		if xfFmt, err = p.styles(stylesPath, wb); err != nil {
			if err := sst.wait(); err != nil {
				return nil, nil, nil, fmt.Errorf("reading shared strings: %w", err)
			}
			return nil, nil, nil, fmt.Errorf("reading styles: %w", err)
		}
	}

	rich := p.richCells(rels)
	pending := false
	layouts = map[string]*layout{}
	var people map[string]string // who wrote comment threads, read when needed
	type reading struct {
		part    string
		sh      *grid.Sheet
		lay     *layout
		pending bool
		bare    bool // it stands there by name
		err     error
	}
	var readings []*reading
	var sheets fault.Group // the sheets' cells, several sheets at once
	turn := make(chan struct{}, runtime.GOMAXPROCS(0))
	var each []func()
	for _, s := range wbx.Sheets {
		rel, ok := relByID[s.relID()]
		if ok && strings.HasSuffix(rel.Type, "/chartsheet") {
			wb.ChartSheets = append(wb.ChartSheets, s.Name)
		}
		if !ok || !strings.HasSuffix(rel.Type, "/worksheet") {
			continue // chartsheets, dialog sheets, macro sheets
		}
		sh := grid.NewSheet(s.Name)
		sh.Hidden = s.State == "hidden" || s.State == "veryHidden"
		to := math.MaxInt // a row past a sheet's end is read too, and refused
		if p.last != nil {
			to = p.last(s.Name)
		}
		lay := &layout{spills: map[[2]int]grid.Range{}}
		if p.withLooks {
			lay.looks, lay.sight = &sheetLooks{}, &sightPart{}
		}
		layouts[s.Name] = lay
		rd := &reading{part: rel.Target, sh: sh, lay: lay}
		readings = append(readings, rd)
		if to == 0 {
			rd.bare = true
			continue
		}
		tell := p.early.sheet(sh, rel.Target)
		each = append(each, func() {
			turn <- struct{}{}
			defer func() { <-turn }()
			rd.pending, rd.err = p.worksheet(rd.part, to, sh, lay, sst, xfFmt, rich, nil, tell)
			if rd.err == nil && tell != nil && lay.sight != nil {
				rd.err = lay.sight.err // it breaks off after a row: some were given, and more may be missing
			}
			if rd.err == nil {
				tell.whole(lay.sight)
			}
		})
	}
	names := make([]*grid.Sheet, len(readings))
	for i, rd := range readings {
		names[i] = rd.sh
	}
	p.early.named(wb, names)
	if v := p.stampOn(); stale && v != nil && !p.rowless { // it vouches for results, and here are none
		p.sums = map[string]*partSum{}
		for _, rd := range readings {
			if k := strings.ToLower(strings.TrimPrefix(rd.part, "/")); !rd.bare && p.sums[k] == nil {
				p.sums[k] = newPartSum()
				p.sums[k].begin()
			}
		}
		stamping.Go("checking the stamp", func() {
			if p.vouches(v) {
				stamped = &stamp{unsure: v.unsure, early: v.early, legacyModes: v.legacyModes}
			}
		})
	}
	for _, read := range each {
		if p.rowless {
			read()
			continue
		}
		sheets.Go("a sheet", read)
	}
	defer func() { // one that went wrong before its part was read has a sum that waits
		for _, s := range p.sums {
			s.claim().close()
		}
	}()
	sheets.Wait()
	stamping.Wait()
	if err := sst.wait(); err != nil {
		return nil, nil, nil, fmt.Errorf("reading shared strings: %w", err)
	}
	var lost unreadCells
	for _, rd := range readings {
		sh, lay := rd.sh, rd.lay
		lay.extra = lay.extra || sst.rich
		if rd.bare {
			wb.Sheets = append(wb.Sheets, sh)
			continue
		}
		if rd.err != nil {
			return nil, nil, nil, fmt.Errorf("reading sheet %q: %w", sh.Name, rd.err)
		}
		if stale {
			old := func(int, int) bool { return true }
			if stamped != nil {
				old = stamped.doubts(sh.Name)
			}
			if p.early != nil {
				sh.Unshare() // who reads early may hold them
			}
			if old != nil && sh.Doubt(old) {
				rd.pending = true
			}
		}
		wb.Respelled = wb.Respelled || lay.respelled
		if lay.torn {
			wb.Torn = append(wb.Torn, sh.Name)
		}
		lost.take(lay.unread, sh.Name)
		parts := p.sheetParts(rd.part)
		for _, part := range parts.pivots {
			sh.Pivots = append(sh.Pivots, p.pivot(part, wbx.Caches, relByID))
		}
		for _, t := range parts.tables {
			wb.Respelled = wb.Respelled || !asExcel(t.xml)
			sh.Tables = append(sh.Tables, grid.NamedTable{Name: t.name, Range: t.ref, Totals: t.totals, Headless: t.headers == 0, Filter: t.filter && t.headers > 0, Choice: t.choice, FilterXML: chosenFilter(t), Columns: columnNames(t.xml), Calculated: calculatedFormulas(t.xml), Style: tableStyleName(t.xml)})
		}
		lay.tables = parts.tables
		if parts.drawing != "" {
			lay.drawing = true
			if p.last == nil { // who reads some of the rows wants cells
				sh.Charts = p.charts(parts.drawing)
			}
		}
		if parts.comments != "" || parts.threads != "" {
			if people == nil {
				people = p.people(rels)
			}
			sh.Notes = p.notesOf(parts, people)
		}
		sh.Links = linksOf(lay.links, parts.links)
		lay.links = nil
		for _, sp := range lay.spills {
			sh.Spills = append(sh.Spills, sp)
		}
		sort.Slice(sh.Spills, func(i, j int) bool {
			a, b := sh.Spills[i], sh.Spills[j]
			return a.R1 < b.R1 || a.R1 == b.R1 && a.C1 < b.C1
		})
		pending = pending || rd.pending
		wb.Sheets = append(wb.Sheets, sh)
	}
	if lost.cells > 0 {
		wb.Told = append(wb.Told, lost.String())
	}
	for _, n := range wbx.Names {
		if strings.HasPrefix(n.Name, "_xlnm.") {
			continue
		}
		if strings.HasPrefix(n.Name, recordPrefix) {
			wb.Styled++
			continue
		}
		dn := grid.DefinedName{Name: n.Name, Ref: strings.TrimSpace(n.Ref)}
		if n.LocalSheetID != "" {
			i, err := strconv.Atoi(n.LocalSheetID)
			if err != nil || i < 0 || i >= len(wbx.Sheets) {
				p.broken.ambiguous("defined name %q refers to a missing sheet", n.Name)
				continue // it is not a workbook-wide name
			}
			dn.Scope = wbx.Sheets[i].Name
		}
		wb.Names = append(wb.Names, dn)
	}
	p.broken.checkNames(wb)
	if stamped != nil && stamped.early && doubtHidden(wb) {
		pending = true
	}
	if extra, err := doubtExcel(wb, p.early != nil, stamped != nil && stamped.legacyModes, stale && stamped == nil); err != nil {
		return nil, nil, nil, err
	} else if extra {
		pending = true
	}
	if pending {
		wb.Late = stamped.late()
		wb.Resolver = &calc{wb: wb}
	}
	if !p.rowless {
		checked := map[string]bool{strings.ToLower(strings.TrimPrefix(sstPath, "/")): true}
		for _, rd := range readings {
			checked[strings.ToLower(strings.TrimPrefix(rd.part, "/"))] = true
		}
		p.checkParts(checked)
		if sst.torn {
			p.broken.malformed(sstPath)
		}
	}
	wb.Linked = p.linked()
	p.broken.tell(wb)
	return wb, layouts, stamped, nil
}

// unpacks refuses a file that would fill memory: a gigabyte and more from a
// hundredth of that. What programs write unpacks to ten or twenty times its
// size. A part that holds more than the file says fails as it is read.
func unpacks(zr *zip.Reader, size int) error {
	total := uint64(0)
	for _, f := range zr.File {
		total += f.UncompressedSize64
	}
	if total < 1<<30 || total/100 < uint64(size) {
		return nil
	}
	return fmt.Errorf("the file is damaged, or made to fill memory: its %d KB unpack to %d MB; it was not read", size>>10, total>>20)
}

// partError is a part that cannot be read to its end.
type partError struct{ name, why string }

func (e *partError) Error() string { return "the file is damaged: " + e.name + " " + e.why }

type pkg struct {
	files     map[string]*zip.File
	duplicate string // first part repeated in the zip, hidden by the map
	// now holds parts that differ by now from the files, by lower-cased name.
	now      map[string][]byte
	date1904 bool // days are counted from 1904: what a day written as ISO text comes to
	// withLooks has parse read the styles of all rows and cells too.
	withLooks bool
	// rowless: the package is one without the rows of its sheets, so what is left to read is
	// little, and is read in turn: starting work beside takes longer.
	rowless bool
	// reading: which cells have a style is of no use to who reads this.
	reading bool
	// last, when set, is the last row of a sheet that is wanted: it is read down to
	// there. One of which none is stays by name. A result that has to be
	// worked out (Workbook.Resolver) needs the whole file.
	last func(sheet string) int
	// early, unless nil, is told what is read as it is (see early.go).
	early *early
	// shared, unless nil, has parts unpacked for others too.
	shared *Unpacked
	// sums are those of sheets' parts being read, by lower-cased name.
	sums map[string]*partSum
	// broken, unless nil, is told of the parts that cannot be read.
	broken *brokenParts
}

func (p *pkg) open(name string) (io.ReadCloser, error) {
	name = strings.TrimPrefix(name, "/")
	if b, ok := p.now[strings.ToLower(name)]; ok {
		return io.NopCloser(bytes.NewReader(b)), nil
	}
	f, ok := p.files[strings.ToLower(name)]
	if !ok {
		return nil, fmt.Errorf("missing part %s", name)
	}
	r, err := f.Open()
	if err != nil {
		return nil, err
	}
	part := wholePart{r, p.broken, f.Name}
	if !workbookXML(strings.ToLower(name)) {
		return part, nil
	}
	text, changed, err := xmlText(part)
	if err != nil {
		r.Close()
		return nil, err
	}
	if changed && p.broken != nil {
		p.broken.mu.Lock()
		p.broken.transcoded = true
		p.broken.mu.Unlock()
	}
	return xmlPart{text, r, changed}, nil
}

// brokenParts are the parts that could not be read to their end: what asks for one may do
// without it, and would say nothing.
type brokenParts struct {
	transcoded bool   // the editors need the decoded spelling too
	address    string // the first address with more than one meaning
	mu         sync.Mutex
	all        map[string]string
}

const repairCopy = ". Repair a copy in Excel first and check what it kept"

func (b *brokenParts) note(name, why string) {
	if b == nil {
		return
	}
	b.mu.Lock()
	defer b.mu.Unlock()
	if b.all == nil {
		b.all = map[string]string{}
	}
	b.all[name] = why
}

// A checksum or length error from the ZIP reader also breaks the XML
// scan. Keep that more specific cause when we have it.
func (b *brokenParts) malformed(name string) {
	b.mu.Lock()
	defer b.mu.Unlock()
	if b.all == nil {
		b.all = map[string]string{}
	}
	if b.all[name] == "" {
		b.all[name] = "is damaged: its XML is incomplete or malformed" + repairCopy
	}
}

// Report any damage and send parts read in another encoding through
// the full editor, which writes their decoded text before editing.
func (b *brokenParts) tell(wb *grid.Workbook) {
	b.mu.Lock()
	defer b.mu.Unlock()
	wb.Respelled = wb.Respelled || b.transcoded
	if b.address != "" {
		wb.PartDamage = append(wb.PartDamage, b.address)
	}
	for _, name := range slices.Sorted(maps.Keys(b.all)) {
		wb.PartDamage = append(wb.PartDamage, name+" "+b.all[name])
	}
}

// wholePart is a part of the file. Where it holds less than the file says, the zip
// package gives io.ErrUnexpectedEOF, by which io.ReadFull tells that what it was asked for
// was more than there was: a part cut short would pass for one at its end.
type wholePart struct {
	io.ReadCloser
	broken *brokenParts
	name   string
}

func (r wholePart) Read(b []byte) (int, error) {
	n, err := r.ReadCloser.Read(b)
	why := ""
	switch {
	case err == io.ErrUnexpectedEOF:
		why = "holds less than the file says"
	case errors.Is(err, zip.ErrFormat):
		why = "holds more than the file says"
	case errors.Is(err, zip.ErrChecksum):
		why = "is not what was once saved (its checksum is wrong)"
	default:
		return n, err
	}
	bad := &partError{r.name, why}
	r.broken.note(r.name, why+repairCopy)
	return n, bad
}

func (p *pkg) decode(name string, v any) error {
	r, err := p.open(name)
	if err != nil {
		return err
	}
	defer r.Close()
	if err := xml.NewDecoder(r).Decode(v); err != nil {
		return err
	}
	// Whether the part is what was saved shows at its end, which lies after its last tag.
	_, err = io.CopyN(io.Discard, r, 1<<16)
	if err == io.EOF {
		return nil
	}
	return err
}

// size is how long a part is, as far as its package says.
func (p *pkg) size(name string) int {
	k := strings.ToLower(strings.TrimPrefix(name, "/"))
	if b, ok := p.now[k]; ok {
		return len(b)
	}
	if f := p.files[k]; f != nil {
		return int(min(f.UncompressedSize64, 1<<40))
	}
	return 0
}

type xRel struct {
	ID         string `xml:"Id,attr"`
	Type       string `xml:"Type,attr"`
	Target     string `xml:"Target,attr"`
	TargetMode string `xml:"TargetMode,attr"`
}

// rels reads a relationships part and resolves targets against dir.
func (p *pkg) rels(name, dir string) ([]xRel, error) {
	var x struct {
		Rels []xRel `xml:"Relationship"`
	}
	if err := p.decode(name, &x); err != nil {
		return nil, err
	}
	if p.broken != nil {
		p.broken.checkRels(name, x.Rels)
	}
	for i, r := range x.Rels {
		if r.TargetMode == "External" {
			continue
		}
		if strings.HasPrefix(r.Target, "/") {
			x.Rels[i].Target = strings.TrimPrefix(r.Target, "/")
		} else {
			x.Rels[i].Target = path.Clean(path.Join(dir, r.Target))
		}
	}
	return x.Rels, nil
}

type xWorkbook struct {
	XMLName xml.Name
	Pr      *struct {
		Date1904 string `xml:"date1904,attr"`
	} `xml:"workbookPr"`
	Calc *struct {
		FullPrecision  string `xml:"fullPrecision,attr"`
		Iterate        string `xml:"iterate,attr"`
		FullCalcOnLoad string `xml:"fullCalcOnLoad,attr"`
	} `xml:"calcPr"`
	Sheets []xSheet      `xml:"sheets>sheet"`
	Caches []xPivotCache `xml:"pivotCaches>pivotCache"`
	Names  []struct {
		Name         string `xml:"name,attr"`
		LocalSheetID string `xml:"localSheetId,attr"`
		Comment      string `xml:"comment,attr"`
		Ref          string `xml:",chardata"`
	} `xml:"definedNames>definedName"`
}

type xSheet struct {
	Name    string     `xml:"name,attr"`
	SheetID string     `xml:"sheetId,attr"`
	State   string     `xml:"state,attr"`
	Attrs   []xml.Attr `xml:",any,attr"`
}

// relID finds the r:id attribute whatever namespace (transitional or strict)
// it uses.
func (s xSheet) relID() string {
	for _, a := range s.Attrs {
		if a.Name.Local == "id" && a.Name.Space != "" {
			return a.Value
		}
	}
	return ""
}

func (p *pkg) sharedStrings(name string) (out []string, err error) {
	err = p.readPart(name, func(x *scanner) error {
		out, err = readStrings(x, nil, nil)
		return err
	})
	return out, err
}

// readStrings reads the shared strings; so far, unless nil, is told now and then
// of those read.
func readStrings(x *scanner, soFar func([]string), rich *bool) ([]string, error) {
	var (
		out     []string
		cur     []byte
		inT     bool
		skipRPh int
	)
	for {
		if err := x.next(); err == io.EOF {
			return out, nil
		} else if err != nil {
			return nil, err
		}
		x.match()
		switch x.kind {
		case startToken:
			switch string(x.name) {
			case "si":
				cur = cur[:0]
			case "t":
				inT = skipRPh == 0
			case "rPh":
				skipRPh++
				fallthrough
			case "r", "phoneticPr":
				if rich != nil {
					*rich = true
				}
			}
		case endToken:
			switch string(x.name) {
			case "si":
				out = append(out, grid.UnescapedText(string(cur)))
				if soFar != nil && len(out)&1023 == 0 {
					soFar(out)
				}
			case "t":
				inT = false
			case "rPh":
				skipRPh--
			}
		case textToken:
			if inT {
				cur = append(cur, x.text...)
			}
		}
	}
}

// styles loads number formats and maps each cell style to a grid.Format.
func (p *pkg) styles(name string, wb *grid.Workbook) ([]uint16, error) {
	var x struct {
		NumFmts []struct {
			ID   int    `xml:"numFmtId,attr"`
			Code string `xml:"formatCode,attr"`
		} `xml:"numFmts>numFmt"`
		Xfs []struct {
			NumFmtID int `xml:"numFmtId,attr"`
		} `xml:"cellXfs>xf"`
	}
	if err := p.decode(name, &x); err != nil {
		return nil, err
	}
	custom := map[int]string{}
	for _, nf := range x.NumFmts {
		custom[nf.ID] = nf.Code
	}
	byID := map[int]uint16{0: 0}
	out := make([]uint16, len(x.Xfs))
	for i, xf := range x.Xfs {
		idx, ok := byID[xf.NumFmtID]
		if !ok {
			code, found := custom[xf.NumFmtID]
			if !found {
				code, _ = grid.BuiltinFormatCode(xf.NumFmtID)
			}
			f := grid.ClassifyFormat(code)
			if f.Kind == grid.General && xf.NumFmtID != 0 && code != "" && !strings.EqualFold(code, "General") {
				f.Code = code
			}
			idx = uint16(len(wb.Formats))
			wb.Formats = append(wb.Formats, f)
			byID[xf.NumFmtID] = idx
		}
		out[i] = idx
	}
	return out, nil
}

// table reads an Excel table part.
func (p *pkg) table(part string) (tablePart, bool) {
	data, err := p.read(part)
	if err != nil {
		return tablePart{}, false
	}
	return readTable(part, data)
}

func readTable(part string, data []byte) (tablePart, bool) {
	var t struct {
		Name        string `xml:"name,attr"`
		DisplayName string `xml:"displayName,attr"`
		Ref         string `xml:"ref,attr"`
		Headers     *int   `xml:"headerRowCount,attr"`
		Totals      int    `xml:"totalsRowCount,attr"`
	}
	if err := xml.Unmarshal(data, &t); err != nil {
		return tablePart{}, false
	}
	rg, err := grid.ParseRange(t.Ref)
	if err != nil {
		return tablePart{}, false
	}
	tp := tablePart{part: part, name: t.DisplayName, ref: rg, headers: 1, totals: t.Totals, xml: data,
		filter: bytes.Contains(data, []byte("<autoFilter")), choice: filterChoice.Match(data)}
	if tp.name == "" {
		tp.name = t.Name
	}
	if t.Headers != nil {
		tp.headers = *t.Headers
	}
	return tp, true
}

// chosenFilter is a table's filter as its part has it, "" for buttons alone.
func chosenFilter(t tablePart) string {
	if !t.choice {
		return ""
	}
	return string(filterEl.Find(t.xml))
}

// ownPrefix is a prefix the main namespace goes by.
var ownPrefix = regexp.MustCompile(`^<(/?)[^\s:/>]+:`)

// filterToken writes one token of a filter's element, and tells whether the
// element ends with it.
func filterToken(b *strings.Builder, x *scanner) bool {
	if x.dec == nil {
		raw, own := x.raw(), string(x.name) == "autoFilter"
		if own && x.kind != textToken {
			raw = ownPrefix.ReplaceAll(raw, []byte("<$1"))
		}
		b.Write(raw)
		return own && x.kind == endToken
	}
	name := func(n xml.Name) string {
		if n.Space != "" {
			return n.Space + ":" + n.Local
		}
		return n.Local
	}
	switch t := x.tok.(type) {
	case xml.StartElement:
		if t.Name.Local == "autoFilter" {
			t.Name.Space = ""
		}
		b.WriteString("<" + name(t.Name))
		for _, a := range t.Attr {
			b.WriteString(" " + name(a.Name) + `="`)
			xml.EscapeText(b, []byte(a.Value))
			b.WriteByte('"')
		}
		b.WriteByte('>')
	case xml.EndElement:
		if t.Name.Local == "autoFilter" {
			b.WriteString("</autoFilter>")
			return true
		}
		b.WriteString("</" + name(t.Name) + ">")
	case xml.CharData:
		xml.EscapeText(b, t)
	}
	return false
}

// read returns a part's bytes.
// read reads a part. Its tags end at their first > (plainTags), so what is
// hashed is read raw.
func (p *pkg) read(name string) ([]byte, error) {
	b, err := p.raw(name)
	if low := strings.ToLower(name); err == nil && (strings.HasSuffix(low, ".xml") || strings.HasSuffix(low, ".rels") || strings.HasSuffix(low, ".vml")) {
		b = plainTags(b)
	}
	return b, err
}

// raw reads a part as the file has it.
func (p *pkg) raw(name string) ([]byte, error) {
	r, err := p.open(name)
	if err != nil {
		return nil, err
	}
	defer r.Close()
	size := uint64(0)
	if f := p.files[strings.ToLower(strings.TrimPrefix(name, "/"))]; f != nil {
		size = min(f.UncompressedSize64, 1<<26) // what the file says, which need not be so
	}
	buf := bytes.NewBuffer(make([]byte, 0, size+bytes.MinRead))
	_, err = buf.ReadFrom(r)
	return buf.Bytes(), err
}

type sharedFormula struct {
	row, col int
	text     string
}

// readRows reads a sheet's XML, or a piece of it, into rd.
func readRows(x *sheetScanner, rd *rowsRead, xfFmt []uint16, rich map[int]grid.Cell, stale func(row, col int) bool) (bool, error) {
	sh, lay := rd.sh, rd.lay
	x.sheet, x.base, x.shared, x.lay = sh, rd.base, rd.shared, lay
	row, col := 0, 0
	pending, custom := false, false
	attr := func(name string) string { return string(x.attr(name)) }
	var filter *strings.Builder // the sheet's own, as it is read
	looks := lay.looks
	var line []int32 // the styles of the row's cells, where they are asked for
	lines := &lineStyles{}
	endRow := func() {
		if looks != nil && len(line) > 0 {
			looks.rows[len(looks.rows)-1].cells = lines.keep(line)
			line = line[:0]
		}
	}
	within, open := rd.base > 0, false // the sheet's rows, one of them
	root, data := within, within
	if within { // cut just before a row
		x.tags, x.depth = []string{"worksheet", "sheetData"}, 2
	}
	for {
		if err := x.next(); err == io.EOF {
			x.endRow()
			endRow()
			if rd.next != 0 && x.depth == 2 && (x.tags[0] != "worksheet" || x.tags[1] != "sheetData") {
				return false, errOdd // a prefix the next piece cannot know: read whole
			}
			lay.torn = lay.torn || x.torn || open || !data
			if rd.next == 0 {
				lay.torn = lay.torn || within || x.depth != 0
			} else {
				lay.torn = lay.torn || !within || x.depth != 2
			}
			return pending, nil
		} else if err != nil {
			return false, err
		}
		x.match()
		if filter != nil {
			if filterToken(filter, x.scanner) {
				if sh.FilterChoice {
					sh.FilterXML = filter.String()
				}
				filter = nil
			}
		}
		if looks != nil && x.kind == endToken && string(x.name) == "sheetData" {
			endRow()
			looks = nil // what follows has rows of its own: where a control stands
		}
		switch {
		case !within:
			if x.kind == startToken && x.depth == 1 {
				lay.torn = lay.torn || root || string(x.name) != "worksheet"
				root = true
			} else if x.kind == startToken && string(x.name) == "sheetData" {
				lay.torn = lay.torn || data || x.depth != 2
				within, data = true, true
			} else if x.kind == startToken && x.depth == 2 && (string(x.name) == "row" || string(x.name) == "c") {
				lay.torn = true // directly under worksheet, not a control's coordinates
			}
		case x.kind == textToken:
			lay.torn = lay.torn || len(bytes.TrimSpace(x.text)) > 0
		case x.kind == endToken && string(x.name) == "row":
			lay.torn, open = lay.torn || !open, false
		case x.kind == endToken && string(x.name) == "sheetData":
			lay.torn, within = lay.torn || open, false
		case x.kind == startToken && string(x.name) == "row":
			lay.torn, open = lay.torn || open, true
		case string(x.name) == "c": // the end of one is read with it
			lay.torn = lay.torn || !open || x.kind == endToken || x.depth != 4
		case string(x.name) == "v", string(x.name) == "f", x.kind == startToken && !open: // sheetData holds rows alone
			lay.torn = true
		}
		if x.kind != startToken {
			continue
		}
		switch string(x.name) {
		case "row":
			previous := row
			if row++; row&255 == 0 {
				work.Poll()
			}
			if v := attr("r"); v != "" {
				if n, err := strconv.Atoi(v); err == nil {
					row = n
				} else if within {
					lay.torn = true
				}
			} else if within { // a control says a row it stands in, too
				lay.respelled = true // what edits text goes by the numbers
			}
			if within && (row <= previous || row > grid.MaxRows || rd.next != 0 && row >= rd.next) {
				lay.torn = true
			}
			if row > rd.last {
				x.endRow()
				return pending, nil
			}
			col = 0
			if looks != nil {
				endRow()
				if !looks.begin(row-rd.base, attr) {
					return false, errRowOrder
				}
			}
			if st := attr("s"); st != "" && st != "0" {
				lay.rows = append(lay.rows, row)
			}
			if flat := noHeight(attr("ht")); flat || truthy(attr("hidden")) {
				sh.HiddenRows = grid.AddRun(sh.HiddenRows, row, row)
				if flat {
					sh.FlatRows = grid.AddRun(sh.FlatRows, row, row)
				}
			}
			if v := attr("outlineLevel"); v != "" {
				n, _ := strconv.Atoi(v)
				sh.Outline.Rows = grid.AddLevel(sh.Outline.Rows, row, row, n)
			}
			if truthy(attr("collapsed")) {
				sh.Outline.FoldedRows = append(sh.Outline.FoldedRows, row)
			}

		case "outlinePr":
			above, left := attr("summaryBelow"), attr("summaryRight")
			sh.Outline.Above, sh.Outline.Left = above != "" && !truthy(above), left != "" && !truthy(left)

		case "autoFilter":
			// The sheet's own, not a custom view's.
			if rg, err := grid.ParseRange(attr("ref")); err == nil && !custom && sh.Filter.R1 == 0 {
				sh.Filter = rg
				filter = &strings.Builder{}
				filterToken(filter, x.scanner)
			}

		case "filters", "customFilters", "top10", "dynamicFilter", "colorFilter", "iconFilter":
			sh.FilterChoice = sh.FilterChoice || !custom

		case "customSheetViews":
			custom = true

		case "sheetPr":
			sh.FilterMode = truthy(attr("filterMode"))

		case "col":
			if s := attr("style"); s != "" && s != "0" {
				lay.styled = true
			}
			lo, err1 := strconv.Atoi(attr("min"))
			hi, err2 := strconv.Atoi(attr("max"))
			if err1 != nil || err2 != nil || lo < 1 || hi < lo {
				continue
			}
			if looks != nil {
				id, _ := strconv.Atoi(attr("style"))
				looks.cols = append(looks.cols, colLook{lo, hi, id})
			}
			hi = min(hi, grid.MaxCols)
			if truthy(attr("hidden")) {
				sh.HiddenCols = grid.AddRun(sh.HiddenCols, lo, hi)
			}
			if v := attr("outlineLevel"); v != "" {
				n, _ := strconv.Atoi(v)
				sh.Outline.Cols = grid.AddLevel(sh.Outline.Cols, lo, hi, n)
			}
			if truthy(attr("collapsed")) {
				for c := lo; c <= hi; c++ {
					sh.Outline.FoldedCols = append(sh.Outline.FoldedCols, c)
				}
			}

		case "c":
			col++
			var typ cellType
			style, dynamic, vm, named := 0, false, 0, false
			for _, a := range x.attrs {
				switch string(a.name) {
				case "r":
					named = true
					if rr, cc, ok := grid.ParseCell(string(a.value)); ok {
						lay.torn = lay.torn || within && (rr != row || cc < col)
						row, col = rr, cc
					} else if within {
						lay.torn = true
					}
				case "t":
					typ = cellTypeOf(a.value)
				case "s":
					style = styleIndex(a.value)
				case "cm":
					dynamic = len(a.value) > 0 && string(a.value) != "0"
				case "ph":
					lay.extra = true
				case "vm":
					vm, _ = strconv.Atoi(string(a.value))
				}
			}
			lay.respelled = lay.respelled || within && !named
			if looks != nil && len(looks.rows) > 0 {
				for len(line) < col {
					line = append(line, -1)
				}
				line[col-1] = int32(max(style, 0))
			}
			c, arrayRef, whatIf, err := x.cell(typ, row, col)
			if err != nil {
				return false, err
			}
			if c.Pending && c.Formula == "" {
				one := unreadCells{cells: 1, first: []string{grid.CellName(row, col)}}
				if typ == sharedCell {
					one.texts = 1
				}
				lay.unread.take(one, "")
			}
			if vm > 0 {
				lay.valueMeta = true
				if v, ok := rich[vm]; ok && c.Kind == grid.Error && c.Text == "#VALUE!" {
					c.Kind, c.Text = v.Kind, v.Text
				}
			}
			if (dynamic || vm > 0) && c.IsEmpty() && lay.extension == "" {
				lay.extension = grid.CellName(row, col) + " has metadata on an otherwise empty cell"
			}
			if dynamic && c.Formula == "" {
				lay.extra = true
			}
			if dynamic && c.Formula != "" {
				spill := grid.Range{R1: row, C1: col, R2: row, C2: col}
				if rg, err := grid.ParseRange(arrayRef); err == nil {
					spill = rg
				}
				lay.spills[[2]int{row, col}] = spill
			}
			if whatIf != "" {
				if rg, err := grid.ParseRange(whatIf); err == nil {
					sh.WhatIf = append(sh.WhatIf, rg)
				}
			}
			if arrayRef != "" && c.Formula != "" {
				if rg, err := grid.ParseRange(arrayRef); err == nil && rg.R1 == row && rg.C1 == col {
					sh.Arrays = append(sh.Arrays, rg)
				} else {
					sh.Arrays = append(sh.Arrays, grid.Range{R1: row, C1: col, R2: row, C2: col})
				}
			}
			if style != 0 {
				if style > 0 && style < len(xfFmt) {
					c.Fmt = xfFmt[style]
				}
				if x.reading || looks != nil && style > 0 {
					// Nobody asks which cells have a style, or the looks tell (styled).
				} else if n := len(lay.cells); n > 0 && lay.cells[n-1].R1 == row && lay.cells[n-1].C2 == col-1 {
					lay.cells[n-1].C2 = col
				} else {
					lay.jumbled = lay.jumbled || n > 0 && lay.cells[n-1].R1 > row
					lay.cells = append(lay.cells, grid.Range{R1: row, C1: col, R2: row, C2: col})
				}
			}
			if c.Formula != "" && stale != nil && stale(row, col) {
				c.Pending = true
			}
			if c.Pending {
				pending = true
			}
			if !c.IsEmpty() {
				if rd.base > 0 && row <= rd.base {
					return false, errRowOrder
				}
				if err := x.set(row, col, c); err != nil {
					return false, err
				}
			}
		case "mergeCell":
			if rg, err := grid.ParseRange(attr("ref")); err == nil {
				sh.Merges = append(sh.Merges, rg)
			}
		case "hyperlink":
			lay.links = append(lay.links, hyperlink(x.attrs))
		case "conditionalFormatting":
			lay.conds = true
		}
	}
}

func attr(se xml.StartElement, name string) string {
	for _, a := range se.Attr {
		if a.Name.Local == name {
			return a.Value
		}
	}
	return ""
}

// truthy reads an xsd:boolean attribute.
func truthy(v string) bool { return v == "1" || v == "true" }

// SheetsIn names the sheets of a workbook, without reading them; nil for a file that is none.
func SheetsIn(data []byte) []string {
	p, err := packageOf(data)
	if err != nil {
		return nil
	}
	wbPath, _, _, err := p.workbookParts()
	if err != nil {
		return nil
	}
	list, err := p.sheetList(wbPath)
	if err != nil {
		return nil
	}
	var names []string
	for _, s := range list {
		names = append(names, s.Name)
	}
	return names
}
