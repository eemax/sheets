package xlsx

import (
	"bytes"
	"encoding/xml"
	"errors"
	"html"
	"maps"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Filters in the streaming editor. What is chosen, which rows show, what is said
// and what is refused are worked out as for the full editor (see filtering.plan).
// Then the rows' tags, the filter's element and the names that go with it are
// changed as the sheet's part is written; no cell is touched but the results of
// the formulas that leave hidden rows out.
//
// As a sort, it is a session's first edit here, and its last.

// rowsFiltered is a change of a filter made.
type rowsFiltered struct {
	*filterPlan
	wb  *grid.Workbook // after it
	now *grid.Sheet    // the sheet in it
	// turn tells of a row, counted from first, whether it comes to show (1) or
	// goes (-1); open are the rows no longer marked as summing up a folded group.
	turn []int8
	open []int
	// part is the part of the Excel table whose filter it is, and table what it
	// holds after; "" for the sheet's own.
	part  string
	table []byte
	// index is the sheet's place among those of the workbook, and entry what the
	// record gets, in place of those named in drop.
	index int
	entry *Record
	name  string
	drop  []string
	// gone is how many entries that is.
	gone int
}

// on tells whether the filter is one of a sheet.
func (f *rowsFiltered) on(sheet string) bool {
	return f != nil && strings.EqualFold(f.now.Name, sheet)
}

// Filter is Editor.Filter.
func (s *StreamEditor) Filter(sheet string, o FilterOptions) (FilterResult, error) {
	none := FilterResult{}
	sh := s.wb.Sheet(sheet)
	if sh == nil || s.sorted != nil || s.filtered != nil || len(s.ops) > 0 || s.changed.Len() > 0 || len(s.edits) > 0 {
		return none, errUpgrade
	}
	unknown := false
	g := &filtering{wb: s.wb, s: sh, tables: s.tablesNow(sh.Name),
		table: func(name string) (tableNow, error) {
			for _, t := range s.tablesNow("") {
				if strings.EqualFold(t.name, name) {
					return t, nil
				}
			}
			unknown = true // the full editor says which there are
			return tableNow{}, errUpgrade
		},
		value: func(int, int) (grid.Cell, bool) {
			unknown = true
			return grid.Cell{}, false
		}}
	p, err := g.plan(o)
	if unknown {
		return none, errUpgrade
	}
	if err != nil {
		return none, err
	}
	f := &rowsFiltered{filterPlan: p, turn: make([]int8, len(p.show))}
	if ok, err := s.filterFits(f, sh); err != nil || !ok {
		return none, errors.Join(err, map[bool]error{false: errUpgrade}[ok])
	}
	if err := s.filterDone(f, sh); err != nil {
		return none, err
	}

	// The results, now: where they need more of the workbook than is read here,
	// or an array's would have to be laid out, the full editor filters it.
	known, partial := s.known, s.partial
	s.filtered, s.known, s.partial = f, nil, false
	res, err := computeResults(s.calcState())
	if err != nil || s.partial || len(res.results) > 0 && (s.anySpills() || s.anyLegacy() || s.anyWhatIf()) {
		s.filtered, s.known, s.partial = nil, known, partial
		return none, errors.Join(err, errUpgrade)
	}
	s.computed = &res
	s.filterResults(f, res)
	return p.done(f.wb, f.now), nil
}

// filterFits works out what changes in the sheet's rows and in the table's part;
// false when the file holds something this editor does not write as the full one.
func (s *StreamEditor) filterFits(f *rowsFiltered, sh *grid.Sheet) (bool, error) {
	if sh.FilterMode && !sh.FilterChoice || f.anew && f.Table == "" && f.want != nil && (f.want.Ref.R2 == grid.MaxRows || f.want.Ref.C2 == grid.MaxCols) {
		return false, nil // an advanced filter, or whole columns
	}
	if f.want != nil && !f.want.Active() && f.want.XML() != "" {
		return false, nil // buttons hidden, and nothing chosen
	}
	came, went := turned(sh, f.first, f.show)
	for _, row := range came {
		f.turn[row-f.first] = 1
	}
	for _, row := range went {
		f.turn[row-f.first] = -1
	}
	if len(came) > 0 {
		if err := s.settle(); err != nil {
			return false, err
		}
		b, err := s.p.readSized(s.parts[sh.Name])
		if err != nil || anyNoHeight(b) {
			return false, err // rows of no height stay hidden
		}
		f.open = unfolded(sh.Outline.FoldedRows, func(row int) int { return sh.Outline.LevelOf(false, row) }, sh.Outline.Above, came)
	}
	if f.Table != "" {
		for _, t := range s.tablesNow(sh.Name) {
			if strings.EqualFold(t.name, f.Table) {
				f.part, f.table = t.was.part, t.partFilter(f.tablePart(t.xml))
			}
		}
		return f.part != "" && bytes.Contains(f.table, []byte("<autoFilter")) == (f.want != nil), nil
	}
	if f.want != nil && !f.anew {
		return true, nil
	}
	// Its name, and what the record says of it.
	if b, err := s.p.raw(s.wbPath); err != nil || !asExcel(b) {
		return false, err
	}
	var wbx xWorkbook
	if err := s.p.decode(s.wbPath, &wbx); err != nil {
		return false, err
	}
	f.index = slices.IndexFunc(wbx.Sheets, func(x xSheet) bool { return x.Name == sh.Name })
	recs, gone, err := rawRecords(s.data)
	if err != nil || f.index < 0 {
		return false, err
	}
	var at *grid.Range
	if f.want != nil {
		at = &f.want.Ref
	}
	rec := filterRecord(sh.Name, at)
	f.entry = &rec
	f.name, f.drop = rec.among(recs)
	f.drop = append(f.drop, gone...)
	for _, n := range wbx.Names {
		if n.LocalSheetID == "" && slices.Contains(f.drop, n.Name) {
			f.gone++
		}
	}
	return true, nil
}

// anyNoHeight tells whether a sheet's part has a row of height 0.
func anyNoHeight(b []byte) bool {
	const ht = ` ht="`
	for {
		i := bytes.Index(b, []byte(ht+"0"))
		if i < 0 {
			return false
		}
		b = b[i+len(ht):]
		if end := bytes.IndexByte(b, '"'); end > 0 && noHeight(string(b[:end])) {
			return true
		}
	}
}

// filterDone works out the sheet after it, as reading the file would give it.
func (s *StreamEditor) filterDone(f *rowsFiltered, sh *grid.Sheet) error {
	now, wb := *sh, *s.wb
	now.HiddenRows = nil
	hidden := func(from, to int) {
		if from <= to {
			for _, h := range sh.HiddenRows {
				if a, b := max(h.From, from), min(h.To, to); a <= b {
					now.HiddenRows = grid.AddRun(now.HiddenRows, a, b)
				}
			}
		}
	}
	if last := f.first + len(f.show) - 1; len(f.show) == 0 {
		now.HiddenRows = sh.HiddenRows
	} else {
		hidden(1, f.first-1)
		for i, yes := range f.show {
			if !yes {
				now.HiddenRows = grid.AddRun(now.HiddenRows, f.first+i, f.first+i)
			}
		}
		hidden(last+1, grid.MaxRows)
	}
	if len(f.open) > 0 {
		now.Outline.FoldedRows = slices.DeleteFunc(slices.Clone(sh.Outline.FoldedRows), func(row int) bool { return slices.Contains(f.open, row) })
	}
	if f.Table != "" {
		t, ok := readTable(f.part, f.table)
		if !ok {
			return errUpgrade
		}
		now.Tables = slices.Clone(sh.Tables)
		for i := range now.Tables {
			if x := &now.Tables[i]; strings.EqualFold(x.Name, f.Table) {
				x.Filter, x.Choice, x.FilterXML = t.filter && t.headers > 0, t.choice, chosenFilter(t)
			}
		}
	} else {
		read := grid.NewSheet(sh.Name)
		if f.want != nil {
			const part = "filter.xml"
			p := &pkg{now: map[string][]byte{part: slices.Concat([]byte(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData></sheetData>`), f.element([]byte(sh.FilterXML)), []byte(`</worksheet>`))}}
			if _, err := p.worksheet(part, math.MaxInt, read, &layout{spills: map[[2]int]grid.Range{}}, nil, nil, nil, nil, nil); err != nil {
				return err
			}
			if read.Filter != f.want.Ref || read.FilterChoice != f.want.Active() {
				return errUpgrade
			}
		}
		now.Filter, now.FilterXML, now.FilterChoice, now.FilterMode = read.Filter, read.FilterXML, read.FilterChoice, read.FilterChoice
	}
	if f.entry != nil {
		wb.Styled += 1 - f.gone
	}
	wb.Sheets = slices.Clone(wb.Sheets)
	wb.Sheets[slices.Index(wb.Sheets, sh)] = &now
	f.wb, f.now = &wb, &now
	return nil
}

// filterResults has the workbook after it hold the results worked out.
func (s *StreamEditor) filterResults(f *rowsFiltered, res calcResult) {
	wb, cells := f.wb, map[string]map[[2]int]grid.Cell{}
	for i, sh := range s.wb.Sheets {
		k := strings.ToLower(sh.Name)
		cells[k] = map[[2]int]grid.Cell{}
		for ref, v := range res.results[k] {
			if r, c, ok := grid.ParseCell(ref); ok {
				if x := sh.At(r, c); x != nil {
					cells[k][[2]int{r, c}] = withResult(s.wb.AsRead(sh, r, c, x), v)
				}
			}
		}
		if len(cells[k]) > 0 {
			wb.Sheets[i] = wb.Sheets[i].With(cells[k])
		}
	}
	wb.Resolver = nil
	if s.wb.Resolver != nil {
		if wb = asRead(s.wb, wb, cells); anyPending(wb) {
			wb.Resolver = &calc{wb: wb}
		}
	}
	f.wb, f.now = wb, wb.Sheet(f.now.Name)
}

// known gives the state the filter was saved to what is known of it, but where
// charts may be drawn otherwise now.
func (f *rowsFiltered) known(st, was *State) {
	for _, sh := range f.wb.Sheets {
		if len(sh.Charts) > 0 {
			return
		}
	}
	if f.wb.Resolver != nil {
		return
	}
	wb := *f.wb
	wb.Path, wb.Size = "", 0
	st.grid = &wb
	if was == nil || !was.gridMu.TryLock() {
		return
	}
	defer was.gridMu.Unlock()
	if was.lays == nil {
		return
	}
	st.lays = maps.Clone(was.lays)
	if l := st.lays[f.now.Name]; l != nil {
		c := *l
		if c.sight, c.unseen, c.fitted = nil, nil, nil; l.sighted() != nil {
			c.sight = f.sight(l.sighted())
		}
		st.lays[f.now.Name] = &c
	}
	if l := st.lays[f.now.Name]; l != nil && f.Table != "" {
		c := *l
		c.tables = slices.Clone(l.tables)
		for i, t := range c.tables {
			if now, ok := readTable(f.part, f.table); ok && strings.EqualFold(t.name, now.name) {
				c.tables[i] = now
			}
		}
		st.lays[f.now.Name] = &c
	}
}

// sight is what the sheet looks like after it, as reading its part would give it;
// nil where that has to be read.
func (f *rowsFiltered) sight(was *sightPart) *sightPart {
	if was.err != nil || !was.whole || was.cells.every {
		return nil
	}
	p := *was
	p.head, p.tail = f.head(bytes.Clone(was.head)), f.tail(was.tail)
	c := &p.cells
	c.sizes = make([]RowSize, 0, len(was.cells.sizes)+16)
	last := f.first + len(f.turn) - 1
	// Rows first to last one by one, those before and after as they are.
	keep := func(z RowSize, from, to int) {
		if z.From, z.To = max(z.From, from), min(z.To, to); z.From <= z.To {
			c.sizes = append(c.sizes, z)
		}
	}
	for _, z := range was.cells.sizes {
		keep(z, 1, f.first-1)
	}
	at := 0
	for i, turn := range f.turn {
		row := f.first + i
		for at < len(was.cells.sizes) && was.cells.sizes[at].To < row {
			at++
		}
		z := RowSize{Style: -1}
		if at < len(was.cells.sizes) && was.cells.sizes[at].From <= row {
			z = was.cells.sizes[at]
		}
		z.From, z.To = row, row
		if turn != 0 {
			z.Hidden = turn < 0
		}
		if z.Hidden || z.Height > 0 || z.Style >= 0 {
			c.sizes = append(c.sizes, z)
		}
	}
	for _, z := range was.cells.sizes {
		keep(z, last+1, grid.MaxRows)
	}
	c.sort()
	if len(f.open) > 0 {
		c.outline.FoldedRows = slices.DeleteFunc(slices.Clone(c.outline.FoldedRows), func(row int) bool { return slices.Contains(f.open, row) })
	}
	return &p
}

// The parts, as they are written. A nil rowsFiltered leaves them as they are.

// head is what stands before the sheet's rows.
func (f *rowsFiltered) head(b []byte) []byte {
	switch {
	case f == nil || f.Table != "":
		return b
	case f.want != nil && f.want.Active():
		return filterInUse(b, "1")
	}
	return filterMode.ReplaceAll(b, nil)
}

// row is a row's tag, one's own to change, where it comes to show or goes, or its
// group is no longer folded; nil where it stays.
func (f *rowsFiltered) row(row int, tag []byte) []byte {
	if f == nil {
		return nil
	}
	turn, open := int8(0), slices.Contains(f.open, row)
	if i := row - f.first; i >= 0 && i < len(f.turn) {
		turn = f.turn[i]
	}
	if turn == 0 && !open {
		return nil
	}
	drop := func(name string) {
		if _, from, to, ok := attrIn(tag, name); ok {
			tag = append(tag[:from-len(name)-3], tag[to+1:]...)
		}
	}
	const hidden = ` hidden="1"`
	tag = append(make([]byte, 0, len(tag)+len(hidden)), tag...)
	if turn != 0 {
		drop("hidden")
	}
	if open {
		drop("collapsed")
	}
	if turn < 0 {
		end := len(tag) - 1
		if tag[end-1] == '/' {
			end--
		}
		tag = slices.Insert(tag, end, []byte(hidden)...)
	}
	return tag
}

// missing writes those of rows from..to, which the part does not have, that go.
func (f *rowsFiltered) missing(q *rowQueue, from, to int) {
	if f == nil {
		return
	}
	for row := max(from, f.first); row <= min(to, f.first+len(f.turn)-1); row++ {
		if f.turn[row-f.first] < 0 {
			q.write([]byte(`<row r="` + strconv.Itoa(row) + `" hidden="1"></row>`))
		}
	}
}

// beforeFilter are the elements that stand between a sheet's rows and its filter.
var beforeFilter = []string{"sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios"}

// tail is what stands after the sheet's rows.
func (f *rowsFiltered) tail(b []byte) []byte {
	if f == nil || f.Table != "" {
		return b
	}
	if f.want == nil {
		return autoFilter.ReplaceAll(b, nil)
	}
	if f.has { // it stands before those of custom views
		if at := filterEl.FindIndex(b); at != nil {
			return slices.Concat(b[:at[0]], f.element(b[at[0]:at[1]]), b[at[1]:])
		}
	}
	at := 0
	for next := true; next; {
		next = false
		rest := bytes.TrimLeft(b[at:], " \t\r\n")
		if i := bytes.Index(rest, []byte("-->")); i > 0 && bytes.HasPrefix(rest, []byte("<!--")) {
			at, next = len(b)-len(rest)+i+len("-->"), true
			continue
		}
		for _, name := range beforeFilter {
			if tag := openTag.Find(rest); bytes.HasPrefix(rest, []byte("<"+name)) && bytes.HasPrefix(rest, tag) {
				end := len(tag)
				if !bytes.HasSuffix(tag, []byte("/>")) {
					end = bytes.Index(rest, []byte("</"+name+">")) + len("</"+name+">")
				}
				at, next = len(b)-len(rest)+end, true
				break
			}
		}
	}
	return slices.Concat(b[:at], f.element(nil), b[at:])
}

// element is the filter's element; el is the one it had. How the rows were sorted
// under it is of that range.
func (f *rowsFiltered) element(el []byte) []byte {
	if f.anew || len(el) == 0 {
		el = []byte(`<autoFilter ref=""/>`)
	}
	return filterElement(el, f.want)
}

// names are those of the workbook's part: Excel's own of the sheet's filter, and
// the record's.
func (f *rowsFiltered) names(b []byte) []byte {
	if f == nil || f.entry == nil {
		return b
	}
	const own = "_xlnm._FilterDatabase"
	index := strconv.Itoa(f.index)
	placed := f.want == nil
	b = definedNameEl.ReplaceAllFunc(b, func(m []byte) []byte {
		g := definedNameEl.FindSubmatch(m)
		name := html.UnescapeString(string(g[2]))
		at, one := attrOf(g[1], "localSheetId")
		if !one && slices.Contains(f.drop, name) { // a sheet's own names are the charts'
			return nil
		}
		if name != own || at != index {
			return m
		}
		if placed {
			return nil
		}
		placed = true
		return slices.Concat([]byte(setAttr(string(g[1]), "hidden", "1")), xmlEscape(absRef(f.now.Name, f.want.Ref)), g[4])
	})
	var add bytes.Buffer
	if !placed {
		add.WriteString(`<definedName name="` + own + `" localSheetId="` + index + `" hidden="1">`)
		add.Write(xmlEscape(absRef(f.now.Name, f.want.Ref)))
		add.WriteString(`</definedName>`)
	}
	add.WriteString(`<definedName name="` + f.name + `" comment="`)
	_ = xml.EscapeText(&add, []byte(f.entry.Text()))
	add.WriteString(`" hidden="1">`)
	add.Write(xmlEscape(areasRef(f.entry.Sheet, f.entry.Areas)))
	add.WriteString(`</definedName>`)
	b = noNamesEl.ReplaceAll(b, []byte("<definedNames></definedNames>"))
	if i := bytes.Index(b, []byte("</definedNames>")); i >= 0 {
		return slices.Concat(b[:i], add.Bytes(), b[i:])
	}
	for _, after := range []string{"</externalReferences>", "</functionGroups>", "<functionGroups/>", "</sheets>"} {
		if i := bytes.Index(b, []byte(after)); i >= 0 {
			i += len(after)
			return slices.Concat(b[:i], []byte("<definedNames>"), add.Bytes(), []byte("</definedNames>"), b[i:])
		}
	}
	return b
}

var noNamesEl = regexp.MustCompile(`<definedNames\s*/>`)
