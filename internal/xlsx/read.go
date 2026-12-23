// Package xlsx reads, edits and formats .xlsx workbooks. Reading uses a
// streaming parser of the package XML (fast, and it sees shared formulas and
// cached values as stored); editing and formatting go through excelize.
package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"regexp"
	"runtime"
	"slices"
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"

	"github.com/eemax/sheets/internal/cache"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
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
	return wb, nil
}

// ReadBytes parses an xlsx package held in memory. A large file is kept
// parsed in the cache, so reading it again skips the parse.
func ReadBytes(data []byte) (*grid.Workbook, error) {
	wb, _, err := readLaid(data)
	return wb, err
}

// readLaid is ReadBytes, and gives the sheets' layouts too: laid works them
// out when they are asked for, nil where it cannot.
func readLaid(data []byte) (wb *grid.Workbook, laid func() map[string]*layout, err error) {
	if st := stateOf(data); st != nil {
		wb, err := st.Cells()
		return wb, st.layouts, err
	}
	if len(data) < cache.MinSize || cache.Disabled() || inMemory() {
		wb, lays, _, err := parse(data)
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
	wb, lays, _, err := parse(data)
	if err != nil {
		return nil, nil, err
	}
	if head, err := encodeLayouts(wb.Resolver != nil, lays); err == nil {
		if b, err := wb.MarshalBinary(); err == nil {
			cache.Put(key, append(head, b...))
		}
	}
	return wb, func() map[string]*layout { return lays }, nil
}

// layout is formatting the reader saw that the grid model does not carry:
// which cells, rows and columns have a style. Stripping resets exactly
// these instead of sweeping a rectangle, which on a sparse sheet would mean
// millions of cells.
type layout struct {
	drawing bool         // the sheet has charts or pictures
	cells   []grid.Range // runs of styled cells within one row
	rows    []int        // rows with a row-level style
	// spills maps the anchor cell of each dynamic array formula (Excel 365
	// spilling formulas) to the range its result currently fills.
	spills map[[2]int]grid.Range
	tables []tablePart
	links  []rawLink // while reading
	conds  bool      // the sheet has conditional formats
	styled bool      // a column has a style
	// valueMeta: a cell carries value metadata (see richerrors.go).
	valueMeta bool
	// looks are the styles of its rows and cells, where they were asked for.
	looks *sheetLooks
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

// oleMagic starts Compound File Binary files: legacy .xls, and .xlsx files
// encrypted with a password.
var oleMagic = []byte{0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1}

// parse reads a package. stamped is sheets' stamp where it vouches for the
// stored formula results though the file is flagged for recalculation.
func parse(data []byte) (wb *grid.Workbook, layouts map[string]*layout, stamped *stamp, err error) {
	p, err := packageOf(data)
	if err != nil {
		return nil, nil, nil, err
	}
	return p.parse()
}

func packageOf(data []byte) (*pkg, error) {
	if bytes.HasPrefix(data, oleMagic) {
		return nil, fmt.Errorf("file is password-protected or in the legacy .xls format; save it as an unencrypted .xlsx")
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, fmt.Errorf("not an xlsx file: %w", err)
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, f := range zr.File {
		p.files[strings.ToLower(f.Name)] = f
	}
	return p, nil
}

// parse is parse for a package opened.
func (p *pkg) parse() (wb *grid.Workbook, layouts map[string]*layout, stamped *stamp, err error) {
	wbPath := "xl/workbook.xml"
	if rels, err := p.rels("_rels/.rels", ""); err == nil {
		for _, r := range rels {
			if strings.HasSuffix(r.Type, "/officeDocument") {
				wbPath = r.Target
			}
		}
	}
	var wbx xWorkbook
	if err := p.decode(wbPath, &wbx); err != nil {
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

	wb = &grid.Workbook{Format: "xlsx", Formats: []grid.Format{{}}}
	if wbx.Pr != nil {
		wb.Date1904 = wbx.Pr.Date1904 == "1" || wbx.Pr.Date1904 == "true"
	}
	stale := wbx.Calc != nil && truthy(wbx.Calc.FullCalcOnLoad)
	var stamping sync.WaitGroup // while the sheets are read
	if stale {
		stamping.Go(func() { stamped = p.stamped() })
	}
	defer stamping.Wait()

	var sst []string
	if sstPath != "" {
		if sst, err = p.sharedStrings(sstPath); err != nil {
			return nil, nil, nil, fmt.Errorf("reading shared strings: %w", err)
		}
	}
	var xfFmt []uint16 // cell style index → index into wb.Formats
	if stylesPath != "" {
		if xfFmt, err = p.styles(stylesPath, wb); err != nil {
			return nil, nil, nil, fmt.Errorf("reading styles: %w", err)
		}
	}

	rich := p.richErrorsOf(rels)
	pending := false
	layouts = map[string]*layout{}
	var people map[string]string // who wrote comment threads, read when needed
	type reading struct {
		part    string
		sh      *grid.Sheet
		lay     *layout
		pending bool
		err     error
	}
	var readings []*reading
	var sheets sync.WaitGroup // the sheets' cells, several sheets at once
	turn := make(chan struct{}, runtime.GOMAXPROCS(0))
	for _, s := range wbx.Sheets {
		rel, ok := relByID[s.relID()]
		if !ok || !strings.HasSuffix(rel.Type, "/worksheet") {
			continue // chartsheets, dialog sheets, macro sheets
		}
		sh := grid.NewSheet(s.Name)
		sh.Hidden = s.State == "hidden" || s.State == "veryHidden"
		lay := &layout{spills: map[[2]int]grid.Range{}}
		if p.withLooks {
			lay.looks = &sheetLooks{}
		}
		layouts[s.Name] = lay
		rd := &reading{part: rel.Target, sh: sh, lay: lay}
		readings = append(readings, rd)
		sheets.Go(func() {
			turn <- struct{}{}
			defer func() { <-turn }()
			rd.pending, rd.err = p.worksheet(rd.part, sh, lay, sst, xfFmt, rich, nil)
		})
	}
	sheets.Wait()
	stamping.Wait()
	for _, rd := range readings {
		sh, lay := rd.sh, rd.lay
		if rd.err != nil {
			return nil, nil, nil, fmt.Errorf("reading sheet %q: %w", sh.Name, rd.err)
		}
		if stale {
			old := func(int, int) bool { return true }
			if stamped != nil {
				old = stamped.doubts(sh.Name)
			}
			if old != nil && sh.Doubt(old) {
				rd.pending = true
			}
		}
		parts := p.sheetParts(rd.part)
		for _, t := range parts.tables {
			sh.Tables = append(sh.Tables, grid.NamedTable{Name: t.name, Range: t.ref, Totals: t.totals, Headless: t.headers == 0, Filter: t.filter && t.headers > 0, Choice: t.choice, Columns: columnNames(t.xml), Calculated: calculatedFormulas(t.xml), Style: tableStyleName(t.xml)})
		}
		lay.tables = parts.tables
		if parts.drawing != "" {
			lay.drawing = true
			sh.Charts = p.charts(parts.drawing)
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
			if i, err := strconv.Atoi(n.LocalSheetID); err == nil && i < len(wbx.Sheets) {
				dn.Scope = wbx.Sheets[i].Name
			}
		}
		wb.Names = append(wb.Names, dn)
	}
	if stamped != nil && stamped.early && doubtHidden(wb) {
		pending = true
	}
	if pending {
		wb.Resolver = &calc{wb: wb}
	}
	wb.Linked = p.linked()
	return wb, layouts, stamped, nil
}

type pkg struct {
	files map[string]*zip.File
	// now holds parts that differ by now from the files, by lower-cased name.
	now map[string][]byte
	// withLooks has parse read the styles of all rows and cells too.
	withLooks bool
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
	return f.Open()
}

func (p *pkg) decode(name string, v any) error {
	r, err := p.open(name)
	if err != nil {
		return err
	}
	defer r.Close()
	return xml.NewDecoder(r).Decode(v)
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
	Pr *struct {
		Date1904 string `xml:"date1904,attr"`
	} `xml:"workbookPr"`
	Calc *struct {
		FullCalcOnLoad string `xml:"fullCalcOnLoad,attr"`
	} `xml:"calcPr"`
	Sheets []xSheet `xml:"sheets>sheet"`
	Names  []struct {
		Name         string `xml:"name,attr"`
		LocalSheetID string `xml:"localSheetId,attr"`
		Comment      string `xml:"comment,attr"`
		Ref          string `xml:",chardata"`
	} `xml:"definedNames>definedName"`
}

type xSheet struct {
	Name  string     `xml:"name,attr"`
	State string     `xml:"state,attr"`
	Attrs []xml.Attr `xml:",any,attr"`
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

func (p *pkg) sharedStrings(name string) ([]string, error) {
	r, err := p.open(name)
	if err != nil {
		return nil, err
	}
	defer r.Close()
	dec := xml.NewDecoder(r)
	var (
		out     []string
		cur     strings.Builder
		inT     bool
		skipRPh int
	)
	for {
		tok, err := dec.RawToken()
		if err == io.EOF {
			return out, nil
		}
		if err != nil {
			return nil, err
		}
		switch t := tok.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "si":
				cur.Reset()
			case "t":
				inT = skipRPh == 0
			case "rPh":
				skipRPh++
			}
		case xml.EndElement:
			switch t.Name.Local {
			case "si":
				out = append(out, unescapeOOXML(cur.String()))
			case "t":
				inT = false
			case "rPh":
				skipRPh--
			}
		case xml.CharData:
			if inT {
				cur.Write(t)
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

// readRows streams a sheet's XML, or a piece of it, into rd.
func readRows(r io.Reader, rd *rowsRead, sst []string, xfFmt []uint16, rich map[int]string, stale func(row, col int) bool) (bool, error) {
	sh, lay, shared := rd.sh, rd.lay, rd.shared
	dec := xml.NewDecoder(r)
	row, col := 0, 0
	pending, custom := false, false
	looks := lay.looks
	var line []int32 // the styles of the row's cells, where they are asked for
	endRow := func() {
		if looks != nil && len(line) > 0 {
			looks.rows[len(looks.rows)-1].cells = slices.Clone(line)
			line = line[:0]
		}
	}
	for {
		tok, err := dec.RawToken()
		if err == io.EOF {
			endRow()
			return pending, nil
		}
		if err != nil {
			return false, err
		}
		if end, ok := tok.(xml.EndElement); ok && looks != nil && end.Name.Local == "sheetData" {
			endRow()
			looks = nil // what follows has rows of its own: where a control stands
		}
		se, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		switch se.Name.Local {
		case "row":
			row++
			if v := attr(se, "r"); v != "" {
				if n, err := strconv.Atoi(v); err == nil {
					row = n
				}
			}
			col = 0
			if looks != nil {
				endRow()
				if !looks.begin(row-rd.base, se) {
					return false, errRowOrder
				}
			}
			if st := attr(se, "s"); st != "" && st != "0" {
				lay.rows = append(lay.rows, row)
			}
			if truthy(attr(se, "hidden")) || noHeight(attr(se, "ht")) {
				sh.HiddenRows = grid.AddRun(sh.HiddenRows, row, row)
			}
			if v := attr(se, "outlineLevel"); v != "" {
				n, _ := strconv.Atoi(v)
				sh.Outline.Rows = grid.AddLevel(sh.Outline.Rows, row, row, n)
			}
			if truthy(attr(se, "collapsed")) {
				sh.Outline.FoldedRows = append(sh.Outline.FoldedRows, row)
			}

		case "outlinePr":
			above, left := attr(se, "summaryBelow"), attr(se, "summaryRight")
			sh.Outline.Above, sh.Outline.Left = above != "" && !truthy(above), left != "" && !truthy(left)

		case "autoFilter":
			// The sheet's own, not a custom view's.
			if rg, err := grid.ParseRange(attr(se, "ref")); err == nil && !custom && sh.Filter.R1 == 0 {
				sh.Filter = rg
			}

		case "filters", "customFilters", "top10", "dynamicFilter", "colorFilter", "iconFilter":
			sh.FilterChoice = sh.FilterChoice || !custom

		case "customSheetViews":
			custom = true

		case "sheetPr":
			sh.FilterMode = truthy(attr(se, "filterMode"))

		case "col":
			if s := attr(se, "style"); s != "" && s != "0" {
				lay.styled = true
			}
			lo, err1 := strconv.Atoi(attr(se, "min"))
			hi, err2 := strconv.Atoi(attr(se, "max"))
			if err1 != nil || err2 != nil || lo < 1 || hi < lo {
				continue
			}
			if looks != nil {
				id, _ := strconv.Atoi(attr(se, "style"))
				looks.cols = append(looks.cols, colLook{lo, hi, id})
			}
			hi = min(hi, grid.MaxCols)
			if truthy(attr(se, "hidden")) {
				sh.HiddenCols = grid.AddRun(sh.HiddenCols, lo, hi)
			}
			if v := attr(se, "outlineLevel"); v != "" {
				n, _ := strconv.Atoi(v)
				sh.Outline.Cols = grid.AddLevel(sh.Outline.Cols, lo, hi, n)
			}
			if truthy(attr(se, "collapsed")) {
				for c := lo; c <= hi; c++ {
					sh.Outline.FoldedCols = append(sh.Outline.FoldedCols, c)
				}
			}

		case "c":
			col++
			var typ, style string
			dynamic, vm := false, 0
			for _, a := range se.Attr {
				switch a.Name.Local {
				case "r":
					if rr, cc, ok := grid.ParseCell(a.Value); ok {
						row, col = rr, cc
					}
				case "t":
					typ = a.Value
				case "s":
					style = a.Value
				case "cm":
					dynamic = a.Value != "" && a.Value != "0"
				case "vm":
					vm, _ = strconv.Atoi(a.Value)
				}
			}
			if looks != nil && len(looks.rows) > 0 {
				for len(line) < col {
					line = append(line, -1)
				}
				id, _ := strconv.Atoi(style)
				line[col-1] = int32(id)
			}
			c, arrayRef, whatIf, err := readCell(dec, typ, sst, shared, row, col)
			if err != nil {
				return false, err
			}
			if vm > 0 {
				lay.valueMeta = true
				if code := rich[vm]; code != "" && c.Kind == grid.Error && c.Text == "#VALUE!" {
					c.Text = code
				}
			}
			if dynamic && c.Formula != "" {
				spill := grid.Range{R1: row, C1: col, R2: row, C2: col}
				if rg, err := grid.ParseRange(arrayRef); err == nil {
					spill = rg
				}
				lay.spills[[2]int{row, col}] = spill
			}
			if rg, err := grid.ParseRange(whatIf); err == nil && whatIf != "" {
				sh.WhatIf = append(sh.WhatIf, rg)
			}
			if arrayRef != "" && c.Formula != "" {
				if rg, err := grid.ParseRange(arrayRef); err == nil && rg.R1 == row && rg.C1 == col {
					sh.Arrays = append(sh.Arrays, rg)
				} else {
					sh.Arrays = append(sh.Arrays, grid.Range{R1: row, C1: col, R2: row, C2: col})
				}
			}
			if style != "" && style != "0" {
				if i, err := strconv.Atoi(style); err == nil && i < len(xfFmt) {
					c.Fmt = xfFmt[i]
				}
				if n := len(lay.cells); n > 0 && lay.cells[n-1].R1 == row && lay.cells[n-1].C2 == col-1 {
					lay.cells[n-1].C2 = col
				} else {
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
				if row <= rd.base {
					return false, errRowOrder
				}
				sh.Set(row-rd.base, col, c)
			}
		case "mergeCell":
			if rg, err := grid.ParseRange(attr(se, "ref")); err == nil {
				sh.Merges = append(sh.Merges, rg)
			}
		case "hyperlink":
			lay.links = append(lay.links, hyperlink(se))
		case "conditionalFormatting":
			lay.conds = true
		}
	}
}

// unescapeOOXML decodes the _xHHHH_ escapes Excel uses for characters XML
// cannot hold (such as carriage returns, _x000D_). _x005F_ escapes a
// literal underscore.
func unescapeOOXML(s string) string {
	if !strings.Contains(s, "_x") {
		return s
	}
	var b strings.Builder
	for i := 0; i < len(s); i++ {
		if s[i] == '_' && i+6 < len(s) && s[i+1] == 'x' && s[i+6] == '_' {
			if n, err := strconv.ParseUint(s[i+2:i+6], 16, 16); err == nil {
				b.WriteRune(rune(n))
				i += 6
				continue
			}
		}
		b.WriteByte(s[i])
	}
	return b.String()
}

func attr(se xml.StartElement, name string) string {
	for _, a := range se.Attr {
		if a.Name.Local == name {
			return a.Value
		}
	}
	return ""
}

// readCell consumes the children of a <c> element.
// It also returns the ref of an array formula (the range a dynamic array
// spills into), and that of a what-if data table.
func readCell(dec *xml.Decoder, typ string, sst []string, shared map[string]sharedFormula, row, col int) (grid.Cell, string, string, error) {
	var (
		c        grid.Cell
		v        string
		hasV     bool
		inline   strings.Builder
		where    string // element whose text we are collecting
		fType    string
		fSI      string
		fRef     string
		fText    strings.Builder
		hasF     bool
		inRPh    int
		inInline bool
	)
loop:
	for {
		tok, err := dec.RawToken()
		if err != nil {
			return c, "", "", err
		}
		switch t := tok.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "v":
				where, hasV = "v", true
			case "f":
				where, hasF = "f", true
				fType, fSI, fRef = attr(t, "t"), attr(t, "si"), attr(t, "ref")
			case "is":
				inInline = true
			case "t":
				if inInline && inRPh == 0 {
					where = "t"
				}
			case "rPh":
				inRPh++
			}
		case xml.EndElement:
			switch t.Name.Local {
			case "c":
				break loop
			case "rPh":
				inRPh--
			case "is":
				inInline = false
			}
			where = ""
		case xml.CharData:
			switch where {
			case "v":
				v += string(t)
			case "f":
				fText.Write(t)
			case "t":
				inline.Write(t)
			}
		}
	}
	if hasF {
		text := fText.String()
		switch fType {
		case "shared":
			if text != "" {
				shared[fSI] = sharedFormula{row, col, text}
			} else if m, ok := shared[fSI]; ok {
				text = formula.Shift(m.text, row-m.row, col-m.col)
			}
		case "dataTable":
			text = ""
		}
		// Stored formulas carry _xlfn./_xlpm. prefixes; show them as typed.
		c.Formula = formula.FromFile(text)
		c.Shared = fType == "shared" && text != ""
		c.Unprefixed = len(formula.Unprefixed(text)) > 0
	}
	switch typ {
	case "s":
		if i, err := strconv.Atoi(strings.TrimSpace(v)); err == nil && i >= 0 && i < len(sst) {
			c.Kind, c.Text = grid.Text, sst[i]
		}
	case "str":
		if hasV {
			c.Kind, c.Text = grid.Text, unescapeOOXML(v)
		}
	case "inlineStr":
		c.Kind, c.Text = grid.Text, unescapeOOXML(inline.String())
	case "b":
		if hasV {
			c.Kind, c.Bool = grid.Bool, strings.TrimSpace(v) == "1"
		}
	case "e":
		c.Kind, c.Text = grid.Error, v
	case "d":
		if t, err := time.Parse(time.RFC3339Nano, strings.TrimSpace(v)); err == nil {
			c.Kind, c.Num = grid.Number, grid.TimeToSerial(t)
		} else if t, err := time.Parse("2006-01-02", strings.TrimSpace(v)); err == nil {
			c.Kind, c.Num = grid.Number, grid.TimeToSerial(t)
		}
	default:
		if s := strings.TrimSpace(v); s != "" {
			if n, err := strconv.ParseFloat(s, 64); err == nil {
				c.Kind, c.Num = grid.Number, n
			}
		}
	}
	if c.Formula != "" && !hasV || c.Unprefixed {
		c.Pending = true
	}
	switch fType {
	case "array":
		return c, fRef, "", nil
	case "dataTable":
		return c, "", fRef, nil
	}
	return c, "", "", nil
}

// truthy reads an xsd:boolean attribute.
func truthy(v string) bool { return v == "1" || v == "true" }
