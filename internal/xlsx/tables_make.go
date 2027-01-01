package xlsx

import (
	"bytes"
	"cmp"
	"errors"
	"fmt"
	"html"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// Excel tables made, resized, renamed, given a total row or a style, and
// turned back into ranges, as desktop Excel does it. What it does is recorded
// in internal/cli/testdata/excel-edits (table-*).

// TableOptions say what a new table is like.
type TableOptions struct {
	Name     string // "": Table1, or the first number free
	NoHeader bool   // the range is data alone: a header row goes in above it
	Total    bool
	Style    string // "": the workbook's own for new tables; "none"
}

// TableChange is what making or changing a table did.
type TableChange struct {
	Table    string   `json:"table"`
	Range    string   `json:"range"` // with its sheet
	Unmerged []string `json:"unmerged,omitempty"`
	Columns  []string `json:"columns,omitempty"`
	// Moved are the cells below the table that made room for a row of it, or
	// closed up after one, and where they are now.
	Moved []MovedCells `json:"moved,omitempty"`
	Notes []string     `json:"notes,omitempty"`
}

// MovedCells are cells an act moved: From, and To where they are now. Beside
// are cells of the same rows that stayed, when what moved was part of a wider
// block: its rows do not line up any more.
type MovedCells struct {
	From   string `json:"from"`
	To     string `json:"to"`
	Beside string `json:"beside,omitempty"`
}

func (c *TableChange) note(format string, args ...any) {
	c.Notes = append(c.Notes, fmt.Sprintf(format, args...))
}

// tablesFresh settles the changes made before one of tables, which works on
// the workbook as saved.
func (e *Editor) tablesFresh() error {
	if !e.fresh() || e.lines != nil || e.patches.renameName != nil || e.patches.cellFormulas != nil {
		return e.settleEdits()
	}
	return nil
}

// tableIs finds a table by its name.
func (e *Editor) tableIs(name string) (tableNow, int, error) {
	t, i, err := e.tableNamed(name)
	if err != nil && strings.Contains(err.Error(), "is not an Excel table") {
		var names []string
		for _, t := range e.allTables() {
			names = append(names, t.name)
		}
		if len(names) == 0 {
			return t, i, &CannotDo{fmt.Sprintf("%q is not an Excel table: the workbook has none", name), "sheets table add makes one"}
		}
		return t, i, fmt.Errorf("%q is not an Excel table (tables: %s)", name, strings.Join(names, ", "))
	}
	return t, i, err
}

// checkTableName refuses a name Excel would, for the table at place own of
// the list (-1 for a new one).
func (e *Editor) checkTableName(name string, own int) error {
	if own >= 0 {
		// Its own name is free to it, in another case.
		if t := e.patches.tables[own]; strings.EqualFold(t.name, name) {
			return nil
		}
	}
	if err := e.checkName(name); err != nil {
		return err
	}
	for _, n := range e.namesList() {
		if strings.EqualFold(n.name, name) {
			return fmt.Errorf("%q is a name in this workbook already (%s), and Excel has one of a name: choose another", n.name, n.text)
		}
	}
	return nil
}

// mergesReaching are a sheet's merged cells that touch r.
func (e *Editor) mergesReaching(sheet string, r grid.Range) ([]grid.Range, error) {
	ws, err := e.worksheet(sheet)
	if err != nil {
		return nil, err
	}
	// GetMergeCells first checks each merge against every other merge.
	ms := ws.FieldByName("MergeCells")
	if ms.IsNil() {
		return nil, nil
	}
	list := ms.Elem().FieldByName("Cells")
	var out []grid.Range
	for i := range list.Len() {
		mr, err := grid.ParseRange(list.Index(i).Elem().FieldByName("Ref").String())
		if err != nil {
			return nil, err
		}
		if !mr.Intersect(r).Empty() {
			out = append(out, mr)
		}
	}
	return out, nil
}

// Unmerge the table's cells in one pass. UnmergeCell would test every
// pair of remaining merges after each one.
func (e *Editor) unmergeTable(sheet string, merged []grid.Range) error {
	ws, err := e.worksheet(sheet)
	if err != nil {
		return err
	}
	taken := make(map[grid.Range]bool, len(merged))
	for _, r := range merged {
		taken[r] = true
	}
	ms := ws.FieldByName("MergeCells")
	list := ms.Elem().FieldByName("Cells")
	n := 0
	for i := range list.Len() {
		m := list.Index(i)
		r, err := grid.ParseRange(m.Elem().FieldByName("Ref").String())
		if err != nil {
			return err
		}
		if !taken[r] {
			list.Index(n).Set(m)
			n++
		}
	}
	if n == 0 {
		ms.SetZero()
	} else {
		list.SetLen(n)
		ms.Elem().FieldByName("Count").SetInt(int64(n))
	}
	if s := e.f.on(sheet); s != nil {
		s.mergesKnown = false
	}
	e.mergesChanged(sheet, merged...)
	return nil
}

// checkTableCells refuses cells an Excel table cannot take in.
func (e *Editor) checkTableCells(sheet string, r grid.Range, own string) error {
	if err := e.checkPivot(sheet, r); err != nil {
		return err
	}
	for _, t := range e.tablesOn(sheet) {
		if t.name != own && !t.ref.Intersect(r).Empty() {
			return &CannotDo{fmt.Sprintf("%s overlaps Excel table %s, and a cell belongs to one table at most", r, t), fmt.Sprintf("sheets table resize %s, or sheets table remove %s", t.name, t.name)}
		}
	}
	for _, a := range e.arraysOn(sheet) {
		if a.Rows()*a.Cols() > 1 && !a.Intersect(r).Empty() {
			return fmt.Errorf("%s takes in the array formula %s (entered with Ctrl+Shift+Enter), which an Excel table cannot hold", r, a)
		}
	}
	spills := e.spillsOn(sheet)
	for _, a := range inOrder(spills) {
		if sp := spills[a]; sp.Rows()*sp.Cols() > 1 && !sp.Intersect(r).Empty() {
			return &CannotDo{fmt.Sprintf("%s takes in the dynamic array formula in %s, which fills %s: no formula spills in an Excel table; turn it into values first", r, grid.CellName(a[0], a[1]), sp), "sheets copy --values"}
		}
	}
	return nil
}

// AddTable makes an Excel table of a range, its first row the headers.
func (e *Editor) AddTable(sheet string, r grid.Range, o TableOptions) (TableChange, error) {
	var res TableChange
	if err := e.tablesFresh(); err != nil {
		return res, err
	}
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return res, err
	}
	r = e.stretch(sheet, r)
	if o.Name != "" {
		if err := e.checkTableName(o.Name, -1); err != nil {
			return res, err
		}
	} else {
		for n := 1; ; n++ {
			if o.Name = "Table" + strconv.Itoa(n); e.checkTableName(o.Name, -1) == nil {
				break
			}
		}
	}
	style, err := e.tableStyle(o.Style)
	if err != nil {
		return res, err
	}
	// Merged cells it touches: it takes them in whole, and they are
	// unmerged.
	asked := r
	var merged []grid.Range
	for {
		if merged, err = e.mergesReaching(sheet, r); err != nil {
			return res, err
		}
		was := r
		for _, m := range merged {
			r = r.Union(m)
		}
		if r == was {
			break
		}
	}
	if r != asked {
		res.note("it takes in %s, as the merged cells reach there", r)
	}
	alone := false
	if r.R1 == r.R2 && !o.NoHeader {
		if r.R2 == grid.MaxRows {
			return res, fmt.Errorf("%s is the sheet's last row, and an Excel table needs one below its header", r)
		}
		alone = true
		r.R2++ // a header alone: Excel puts a row in below it
	}
	if alone {
		if err := e.checkTableCells(sheet, grid.Range{R1: r.R1, C1: r.C1, R2: r.R1, C2: r.C2}, ""); err != nil {
			return res, err
		}
		if err := e.checkBand(band{sheet, r.C1, r.C2, r.R2, ""}, 1, "putting in the row a table needs below its header"); err != nil {
			return res, err
		}
	} else if err := e.checkTableCells(sheet, r, ""); err != nil {
		return res, err
	}
	filter, err := e.filterFor(sheet, r)
	if err != nil {
		return res, err
	}
	if o.NoHeader {
		if err := e.checkBand(band{sheet, r.C1, r.C2, r.R1, ""}, 1, "putting a header row in"); err != nil {
			return res, err
		}
		if filter != "" {
			return res, fmt.Errorf("the sheet's filter is over %s, whose first row holds its buttons: that is its header row", r)
		}
	}
	if o.Total {
		at := r.R2 + 1
		if o.NoHeader {
			at++
		}
		if err := e.checkBand(band{sheet, r.C1, r.C2, r.R2 + 1, ""}, 1, "adding a total row"); err != nil {
			return res, err
		}
	}
	// Nothing was changed until here.
	if err := e.unshareSheet(sheet); err != nil {
		return res, err
	}
	if len(merged) > 0 {
		if err := e.unmergeTable(sheet, merged); err != nil {
			return res, err
		}
		for _, m := range merged {
			res.Unmerged = append(res.Unmerged, m.String())
		}
	}
	if filter != "" {
		if err := e.filter(sheet, nil); err != nil {
			return res, err
		}
		res.note("the sheet's filter over it is the table's now")
	}
	if alone {
		if err := e.shiftSaid(band{sheet, r.C1, r.C2, r.R2, ""}, 1, &res); err != nil {
			return res, err
		}
		if len(res.Moved) > 0 {
			res.note("the range was a header alone, and a table needs a row below it: an empty one went in")
		}
	}
	if o.NoHeader {
		if err := e.shiftSaid(band{sheet, r.C1, r.C2, r.R1, ""}, 1, &res); err != nil {
			return res, err
		}
		for c := r.C1; c <= r.C2; c++ {
			if err := e.Set(sheet, r.R1, c, input.Value{Kind: grid.Text, Text: "Column" + strconv.Itoa(c-r.C1+1)}); err != nil {
				return res, err
			}
		}
		res.note("a header row went in at %s", grid.FormatRef(sheet, grid.Range{R1: r.R1, C1: r.C1, R2: r.R1, C2: r.C2}))
		r.R2++
	}
	heads, err := e.headerTexts(sheet, grid.Range{R1: r.R1, C1: r.C1, R2: r.R1, C2: r.C2}, nil, &res)
	if err != nil {
		return res, err
	}
	// Named now, not when saving: the total row's formula names its column.
	for i, name := range headerNames(heads) {
		if name == heads[i] {
			continue
		}
		if err := e.Set(sheet, r.R1, r.C1+i, input.Value{Kind: grid.Text, Text: name}); err != nil {
			return res, err
		}
		e.warnings = append(e.warnings, headerNamed(grid.CellName(r.R1, r.C1+i), o.Name, heads[i], name))
		heads[i] = name
	}
	calc, err := e.filledAlike(sheet, r)
	if err != nil {
		return res, err
	}
	id := 0
	for _, t := range e.patches.tables {
		id = max(id, tableNumber(t.xml))
	}
	var cols strings.Builder
	for i, h := range heads {
		fmt.Fprintf(&cols, `<tableColumn id="%d" name="%s"`, i+1, attrEscape(encodeColumnName(h)))
		if calc[i] != "" {
			cols.WriteString("><calculatedColumnFormula>" + string(xmlEscape(formula.ToFile(calc[i]))) + "</calculatedColumnFormula></tableColumn>")
		} else {
			cols.WriteString("/>")
		}
	}
	if filter == "" {
		filter = `<autoFilter ref="` + r.String() + `"/>`
	}
	xml := xmlHead + fmt.Sprintf(`<table xmlns="%s" id="%d" name="%[3]s" displayName="%[3]s" ref="%[4]s" totalsRowShown="0">%[5]s<tableColumns count="%[6]d">%[7]s</tableColumns>%[8]s</table>`,
		mainNS, id+1, attrEscape(o.Name), r, filter, len(heads), cols.String(), styleInfo(style))
	if err := e.placeTable(sheet, []byte(xml)); err != nil {
		return res, err
	}
	if o.Total {
		if err := e.totalRow(len(e.patches.tables)-1, true, false, &res); err != nil {
			return res, err
		}
	}
	return res, e.told(len(e.patches.tables)-1, &res)
}

const (
	mainNS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
)

func (e *Editor) tableAt(i int) (tableNow, error) {
	t, ok := e.patches.tables[i].now(e.patches.rangeRewrites)
	if !ok {
		return t, fmt.Errorf("internal error: Excel table %s lost its place", e.patches.tables[i].name)
	}
	return t, nil
}

// told fills in what a table is now.
func (e *Editor) told(i int, res *TableChange) error {
	t, err := e.tableAt(i)
	if err != nil {
		return err
	}
	res.Table, res.Range = t.name, grid.FormatRef(t.sheet, t.ref)
	e.edits++
	return nil
}

// placeTable adds a table's part, to be attached to its sheet when saving.
func (e *Editor) placeTable(sheet string, xml []byte) error {
	n := 0
	for _, t := range e.patches.tables {
		if m := tablePartNo.FindStringSubmatch(t.part); m != nil {
			v, _ := strconv.Atoi(m[1])
			n = max(n, v)
		}
	}
	for k := range e.patches.goneTables {
		if m := tablePartNo.FindStringSubmatch(k); m != nil {
			v, _ := strconv.Atoi(m[1])
			n = max(n, v)
		}
	}
	part := fmt.Sprintf("xl/tables/table%d.xml", n+1)
	t, ok := readTable(part, xml)
	if !ok {
		return errors.New("internal error: a table made cannot be read")
	}
	e.patches.tables = append(e.patches.tables, tableSource{sheet: sheet, tablePart: t, from: len(e.patches.rangeRewrites)})
	if e.patches.newTables == nil {
		e.patches.newTables = map[string]bool{}
	}
	e.patches.newTables[strings.ToLower(part)] = true
	e.edits++
	return nil
}

var (
	tablePartNo  = regexp.MustCompile(`(?i)table(\d+)\.xml$`)
	tableNo      = regexp.MustCompile(`<table\b[^>]*?\sid="(\d+)"`)
	styleInfoEl  = regexp.MustCompile(`(?s)<tableStyleInfo\b[^>]*/>|<tableStyleInfo\b[^>]*>.*?</tableStyleInfo>`)
	styleNames   = regexp.MustCompile(`<tableStyle\b[^>]*?\sname="([^"]*)"`)
	defaultStyle = regexp.MustCompile(`\sdefaultTableStyle="([^"]*)"`)
	builtInStyle = regexp.MustCompile(`(?i)^(?:TableStyle)?(Light|Medium|Dark)(\d{1,2})$`)
	totalFormula = regexp.MustCompile(`(?s)<totalsRowFormula\b[^>]*>.*?</totalsRowFormula>`)
)

func tableNumber(xml []byte) int {
	if m := tableNo.FindSubmatch(xml); m != nil {
		n, _ := strconv.Atoi(string(m[1]))
		return n
	}
	return 0
}

// tableStyleName is the style a table's part names, "" for none.
func tableStyleName(xml []byte) string {
	tag, _ := splitTag(string(styleInfoEl.Find(xml)) + ">")
	return attrText(tag, "name")
}

func styleInfo(style string) string {
	name := ""
	if style != "" {
		name = ` name="` + attrEscape(style) + `"`
	}
	return `<tableStyleInfo` + name + ` showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>`
}

// tableStyle reads a style's name: one of Excel's, Medium9 for short, or one
// the workbook has; "" is what it gives new tables, and none is no style.
func (e *Editor) tableStyle(name string) (string, error) {
	var part []byte
	if e.data != nil {
		if p, _, err := openPkg(e.data); err == nil {
			part, _ = p.read("xl/styles.xml")
		}
	}
	own := map[string]string{}
	for _, m := range styleNames.FindAllSubmatch(part, -1) {
		n := html.UnescapeString(string(m[1]))
		own[strings.ToLower(n)] = n
	}
	const usual = "TableStyleMedium2"
	given := name
	if name == "" {
		m := defaultStyle.FindSubmatch(part)
		if m == nil {
			return usual, nil
		}
		name = html.UnescapeString(string(m[1]))
	}
	if n, ok := own[strings.ToLower(name)]; ok {
		return n, nil
	}
	if strings.EqualFold(name, "none") {
		return "", nil
	}
	if m := builtInStyle.FindStringSubmatch(name); m != nil {
		n, _ := strconv.Atoi(m[2])
		kind := strings.ToUpper(m[1][:1]) + strings.ToLower(m[1][1:])
		if n >= 1 && n <= map[string]int{"Light": 21, "Medium": 28, "Dark": 11}[kind] {
			return "TableStyle" + kind + strconv.Itoa(n), nil
		}
	}
	if given == "" {
		return usual, nil
	}
	return "", fmt.Errorf("%q is no table style: Excel has TableStyleLight1 to 21, TableStyleMedium1 to 28 and TableStyleDark1 to 11, or none", given)
}

// filterFor gives the sheet's filter as the table's, where it is over the
// range exactly; "" when it is elsewhere. Excel refuses one that cuts it.
func (e *Editor) filterFor(sheet string, r grid.Range) (string, error) {
	s := e.wb.Sheet(sheet)
	if s == nil || s.Filter.R1 == 0 || e.patches.noFilter[sheet] || s.Filter.Intersect(r).Empty() {
		return "", nil
	}
	if s.Filter != r {
		return "", &CannotDo{fmt.Sprintf("the sheet's filter is over %s, which is not the table's range %s: take it off first, or make the table of %s", s.Filter, r, s.Filter), fmt.Sprintf("sheets view %s --filter off", cliSheet(sheet))}
	}
	b, err := e.sheetPart(sheet)
	if err != nil {
		return "", err
	}
	if m := autoFilter.Find(b); m != nil {
		// The table is a new part. A filter can use revision ids
		// and extensions declared only on the old worksheet root.
		return string(withInheritedNamespaces(m, nil, b)), nil
	}
	return "", nil
}

func cliSheet(sheet string) string { return shellWord(sheet) }

// headerTexts makes header cells text, as a table's are: a number or date the
// text it shows, a formula the text of its result. Empty and repeated ones
// are named when saving (nameColumns). keep are cells that are headers already.
func (e *Editor) headerTexts(sheet string, r grid.Range, keep func(col int) bool, res *TableChange) ([]string, error) {
	var out []string
	for c := r.C1; c <= r.C2; c++ {
		cell := grid.CellName(r.R1, c)
		raw, err := e.f.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true})
		if err != nil {
			return nil, err
		}
		if keep != nil && keep(c) {
			out = append(out, raw)
			continue
		}
		f := e.formulaNow(sheet, r.R1, c)
		typ, err := e.f.GetCellType(sheet, cell)
		if err != nil {
			return nil, err
		}
		if f == "" && (raw == "" || typ == excelize.CellTypeSharedString || typ == excelize.CellTypeInlineString) {
			out = append(out, raw)
			continue
		}
		var text string
		if f != "" {
			v, why, ok := e.Evaluate(sheet, r.R1, c)
			if !ok {
				return nil, fmt.Errorf("the header %s holds =%s, whose result is unknown (%s), and a table's header is text: write the header first", grid.FormatRef(sheet, grid.Range{R1: r.R1, C1: c, R2: r.R1, C2: c}), formula.ShowAt(f), why)
			}
			text = grid.Display(&v, grid.Format{}, false)
			if v.Kind == grid.Number {
				if text, err = e.shownAs(sheet, cell, v.Num); err != nil {
					return nil, err
				}
			}
			res.note("header %s was =%s; it is now the text %q", cell, formula.ShowAt(f), text)
		} else {
			if text, err = e.f.GetCellValue(sheet, cell); err != nil {
				return nil, err
			}
			if text != raw {
				res.note("header %s was a number or date; it is now the text %q", cell, text)
			}
		}
		if err := e.Set(sheet, r.R1, c, input.Value{Kind: grid.Text, Text: text}); err != nil {
			return nil, err
		}
		out = append(out, text)
	}
	return out, nil
}

// shownAs is a number as a cell shows it.
func (e *Editor) shownAs(sheet, cell string, n float64) (string, error) {
	f := excelize.NewFile()
	defer f.Close()
	id, err := e.f.GetCellStyle(sheet, cell)
	if err != nil {
		return "", err
	}
	st, err := CellStyle(e.f.beside(), id)
	if err != nil {
		return "", err
	}
	sid, err := f.NewStyle(&excelize.Style{NumFmt: st.NumFmt, CustomNumFmt: st.CustomNumFmt})
	if err != nil {
		return "", err
	}
	if err := errors.Join(f.SetCellFloat("Sheet1", "A1", n, -1, 64), f.SetCellStyle("Sheet1", "A1", "A1", sid)); err != nil {
		return "", err
	}
	return f.GetCellValue("Sheet1", "A1")
}

// filledAlike gives, for each column of a range with a header row, the
// formula all its data rows have, as its first row has it: a calculated
// column's. "" for others.
func (e *Editor) filledAlike(sheet string, r grid.Range) ([]string, error) {
	out := make([]string, r.Cols())
	now, err := e.formulasNow()
	if err != nil {
		return nil, err
	}
	for i := range out {
		col, key := r.C1+i, ""
		for row := r.R1 + 1; row <= r.R2; row++ {
			f := now[keyOf(sheet, row, col)]
			if f == nil || e.wasDynamic(sheet, grid.CellName(row, col)) {
				out[i] = ""
				break
			}
			if _, legacy := e.legacyArrays()[keyOf(sheet, row, col)]; legacy {
				out[i] = ""
				break
			}
			k, _ := formula.Pattern(f.text, row, col)
			if row == r.R1+1 {
				out[i], key = f.text, k
			} else if k != key {
				out[i] = ""
				break
			}
		}
	}
	return out, nil
}

// settle takes a table's part up to now: later changes go on from it.
func (e *Editor) settle(i int) (*tableSource, tableNow, error) {
	t := &e.patches.tables[i]
	tn, err := e.tableAt(i)
	if err != nil {
		return nil, tn, err
	}
	if b, ok := tablePartNow(*t, e.patches.rangeRewrites); ok {
		t.xml = b
	}
	t.sheet, t.ref, t.totals, t.from = tn.sheet, tn.ref, tn.totals, len(e.patches.rangeRewrites)
	tn, _ = t.now(e.patches.rangeRewrites)
	return t, tn, nil
}

// setRef gives a table's part its range, its filter's following.
func (t *tableSource) setRef(r grid.Range) {
	t.ref = r
	t.xml = tableRoot.ReplaceAllFunc(t.xml, func(m []byte) []byte { return refAttr.ReplaceAll(m, []byte("${1}"+r.String()+"${3}")) })
	f := r
	f.R2 -= t.totals
	t.xml = autoFilterEl.ReplaceAllFunc(t.xml, func(m []byte) []byte {
		end := bytes.IndexByte(m, '>') + 1
		return append(refAttr.ReplaceAll(append([]byte{}, m[:end]...), []byte("${1}"+f.String()+"${3}")), m[end:]...)
	})
}

// setAttr sets an attribute of a tag, or with value "" takes it off, whichever quotes
// it stands in.
func setAttr(tag, name, value string) string {
	re := regexp.MustCompile(`\s+` + name + `\s*=\s*(?:"[^"]*"|'[^']*')`)
	tag = re.ReplaceAllString(tag, "")
	if value == "" {
		return tag
	}
	end := len(tag) - 1
	if strings.HasSuffix(tag, "/>") {
		end--
	}
	return tag[:end] + " " + name + `="` + attrEscape(value) + `"` + tag[end:]
}

// eachColumn rewrites the columns of a table's part.
func (t *tableSource) eachColumn(fn func(i int, el string) string) {
	i := -1
	t.xml = tableColumnElem.ReplaceAllFunc(t.xml, func(m []byte) []byte {
		i++
		return []byte(fn(i, string(m)))
	})
}

// splitTag splits an element into its start tag and the rest.
func splitTag(el string) (tag, rest string) {
	end := strings.IndexByte(el, '>') + 1
	return el[:end], el[end:]
}

// totalFunctions are the functions a total row offers, by the name its part
// gives them, with SUBTOTAL's number.
var totalFunctions = map[string]int{"average": 101, "countNums": 102, "count": 103, "max": 104, "min": 105, "stdDev": 107, "sum": 109, "var": 110}

// subtotal is the formula of a total row's function, naming the column as the
// table's part does.
func subtotal(n int, table, column string) string {
	return fmt.Sprintf("SUBTOTAL(%d,%s[%s])", n, table, formula.EscapeColumn(encodeColumnName(column)))
}

// totalOf is a column's total as its part says: a text or a formula.
func totalOf(table, column, el string) (label, text string) {
	tag, _ := splitTag(el)
	if l := attrText(tag, "totalsRowLabel"); l != "" {
		return l, ""
	}
	fn := attrText(tag, "totalsRowFunction")
	if n := totalFunctions[fn]; n > 0 {
		return "", subtotal(n, table, column)
	}
	if m := totalFormula.FindString(el); fn == "custom" && m != "" {
		_, rest := splitTag(m)
		return "", html.UnescapeString(strings.TrimSuffix(rest, "</totalsRowFormula>"))
	}
	return "", ""
}

func attrText(tag, name string) string {
	return html.UnescapeString(tagText([]byte(tag), " "+name))
}

// setTotal says in a column's element what its total is: a label, a function
// of the list or custom with its formula; "" for none.
func setTotal(el, label, fn, custom string) string {
	el = totalFormula.ReplaceAllString(el, "")
	tag, rest := splitTag(el)
	tag = setAttr(setAttr(tag, "totalsRowLabel", label), "totalsRowFunction", fn)
	if custom == "" {
		return tag + rest
	}
	add := "<totalsRowFormula>" + string(xmlEscape(formula.ToFile(custom))) + "</totalsRowFormula>"
	if strings.HasSuffix(tag, "/>") {
		return strings.TrimSuffix(tag, "/>") + ">" + add + "</tableColumn>"
	}
	if i := strings.Index(rest, "</calculatedColumnFormula>"); i >= 0 {
		i += len("</calculatedColumnFormula>")
		return tag + rest[:i] + add + rest[i:]
	}
	return tag + add + rest
}

// totalRow shows a table's total row, as Excel makes one (the first column
// says Total, the last is summed, or counted where it is not numbers) or as it
// was before it was taken away; or takes it away.
// bare is a new one without the total Excel gives the last column.
func (e *Editor) totalRow(i int, on, bare bool, res *TableChange) error {
	t, tn, err := e.settle(i)
	if err != nil {
		return err
	}
	if err := checkTable(tn); err != nil {
		return err
	}
	if on == (tn.totals > 0) {
		return nil
	}
	if on {
		b := band{tn.sheet, tn.ref.C1, tn.ref.C2, tn.ref.R2 + 1, tn.name}
		if b.at > grid.MaxRows {
			return fmt.Errorf("Excel table %s ends at the sheet's last row; there is no room for a total row", tn)
		}
		if err := e.checkBand(b, 1, "adding a total row to Excel table "+tn.String()); err != nil {
			return err
		}
		// Excel moves cells of a filtered table only out of its way.
		way := !filterCol.Match(t.xml)
		for c := b.c1; c <= b.c2 && !way; c++ {
			way = e.contentNow(b.sheet, b.at, c)
		}
		if way {
			if err := e.shiftSaid(b, 1, res); err != nil {
				return err
			}
			if t, tn, err = e.settle(i); err != nil {
				return err
			}
		}
		t.totals = 1
		ref := tn.ref
		ref.R2++
		t.setRef(ref)
		t.xml = tableRoot.ReplaceAllFunc(t.xml, func(m []byte) []byte {
			return []byte(setAttr(setAttr(string(m), "totalsRowShown", ""), "totalsRowCount", "1"))
		})
		some := false
		t.eachColumn(func(_ int, el string) string {
			label, text := totalOf("", "", el)
			some = some || label+text != ""
			return el
		})
		if !some {
			last := len(tn.columns) - 1
			fn, err := e.totalFor(tn, tn.ref.C1+last)
			if err != nil {
				return err
			}
			t.eachColumn(func(k int, el string) string {
				switch k {
				case last:
					if bare {
						return el
					}
					return setTotal(el, "", fn, "")
				case 0:
					return setTotal(el, "Total", "", "")
				}
				return el
			})
		}
		return e.writeTotals(i)
	}
	// Away: what the cells hold is kept in the part, for when it is put back.
	row := tn.ref.R2
	var gone []string
	var cells []input.Value
	var held []int // the columns of those with something
	for c := tn.ref.C1; c <= tn.ref.C2; c++ {
		v := input.Value{Formula: e.formulaNow(tn.sheet, row, c)}
		if v.Formula == "" {
			raw, err := e.f.GetCellValue(tn.sheet, grid.CellName(row, c))
			if err != nil {
				return err
			}
			v = input.Value{Kind: grid.Text, Text: raw}
			if raw != "" {
				gone = append(gone, fmt.Sprintf("%s %q", grid.CellName(row, c), raw))
			}
		} else {
			gone = append(gone, fmt.Sprintf("%s =%s", grid.CellName(row, c), formula.ShowAt(v.Formula)))
		}
		if v.Formula != "" || v.Text != "" {
			held = append(held, c)
		}
		cells = append(cells, v)
	}
	b := band{tn.sheet, tn.ref.C1, tn.ref.C2, row, tn.name}
	if err := e.checkBand(b, -1, "taking the total row off Excel table "+tn.String()); err != nil {
		return err
	}
	readers, err := e.readersOf(tn, row)
	if err != nil {
		return err
	}
	if len(readers) > 0 {
		e.warnings = append(e.warnings, fmt.Sprintf("%s read the total row that went, and %s #REF! now, as in Excel: %s", countOf(len(readers), "formula"),
			map[bool]string{true: "is", false: "are"}[len(readers) == 1], listOf(readers, 5)))
	}
	t.eachColumn(func(k int, el string) string {
		v := cells[k]
		label, text := totalOf(tn.name, tn.columns[k], el)
		switch {
		case v.Formula == "":
			if v.Text == label && text == "" {
				return el
			}
			return setTotal(el, v.Text, "", "")
		case text != "" && strings.EqualFold(formula.FromFile(text), v.Formula):
			return el
		}
		for fn, n := range totalFunctions {
			if strings.EqualFold(v.Formula, subtotal(n, tn.name, tn.columns[k])) {
				return setTotal(el, "", fn, "")
			}
		}
		return setTotal(el, "", "custom", v.Formula)
	})
	// Off the table first: its range must not follow the cells below up.
	ref := tn.ref
	ref.R2--
	t.totals = 0
	t.setRef(ref)
	t.xml = tableRoot.ReplaceAllFunc(t.xml, func(m []byte) []byte { return []byte(setAttr(string(m), "totalsRowCount", "")) })
	if err := e.shiftSaid(b, -1, res); err != nil {
		return err
	}
	for _, c := range held { // emptied, where no cell came up from below
		if !e.contentNow(b.sheet, row, c) {
			e.give(b.sheet, grid.Range{R1: row, C1: c, R2: row, C2: c})
		}
	}
	if len(gone) > 0 {
		res.note("the total row held %s", strings.Join(gone, ", "))
	}
	return nil
}

// readersOf lists the formulas that read a table's total row: by name, or
// its cells by address.
func (e *Editor) readersOf(t tableNow, row int) ([]string, error) {
	now, err := e.formulasNow()
	if err != nil {
		return nil, err
	}
	var out []*formulaAt
	for _, f := range now {
		if strings.EqualFold(f.sheet, t.sheet) && f.row == row && f.col >= t.ref.C1 && f.col <= t.ref.C2 {
			continue // goes too
		}
		text := formula.TableToCells(f.text, f.sheet, f.row, f.col, t.formulaTable())
		cut := formula.DeleteCellsUp(text, f.sheet, t.sheet, t.ref.C1, t.ref.C2, row, row)
		if strings.Count(cut, "#REF!") > strings.Count(f.text, "#REF!") {
			out = append(out, f)
		}
	}
	sortFormulas(out, e.sheetIndex)
	var refs []string
	for _, f := range out {
		refs = append(refs, grid.FormatRef(f.sheet, grid.Range{R1: f.row, C1: f.col, R2: f.row, C2: f.col}))
	}
	return refs, nil
}

// totalFor is the function Excel gives the last column's total: a sum of
// numbers, a count of anything else.
func (e *Editor) totalFor(t tableNow, col int) (string, error) {
	s, err := e.stateNow()
	if err != nil {
		return "", err
	}
	sh := s.Sheet(t.sheet)
	numbers, others, unknown := 0, 0, 0
	for row := t.ref.R1 + t.headers; row <= t.ref.R2; row++ {
		var c grid.Cell
		if e.formulaNow(t.sheet, row, col) != "" {
			v, _, ok := e.Evaluate(t.sheet, row, col)
			if !ok {
				unknown++
				continue // as if it were not there
			}
			c = v
		} else if sh != nil {
			c = sh.Get(row, col)
		}
		switch {
		case c.IsEmpty():
		case c.Kind != grid.Number:
			others++
		default:
			id, err := e.styleAt(t.sheet, row, col)
			if err != nil {
				return "", err
			}
			if grid.ClassifyFormat(e.xfsNow().code(id)).Kind == grid.Date {
				others++
			} else {
				numbers++
			}
		}
	}
	if numbers > 0 && others == 0 || numbers+others == 0 && unknown > 0 {
		return "sum", nil
	}
	return "count", nil
}

// writeTotals writes a table's total row from what its part says.
func (e *Editor) writeTotals(i int) error {
	t := &e.patches.tables[i]
	tn, _ := t.now(e.patches.rangeRewrites)
	var err error
	t.eachColumn(func(k int, el string) string {
		label, text := totalOf(tn.name, tn.columns[k], el)
		v := input.Value{Kind: grid.Empty}
		if text != "" {
			v = input.Value{Formula: formula.FromFile(text)}
		} else if label != "" {
			v = input.Value{Kind: grid.Text, Text: label}
		}
		row, col := tn.ref.R2, tn.ref.C1+k
		if err == nil && (v.Formula != "" || v.Text != "" || e.contentNow(tn.sheet, row, col)) {
			err = e.setTotalCell(tn.sheet, row, col, v, attrText(el[:strings.IndexByte(el, '>')+1], "totalsRowFunction"))
		}
		return el
	})
	return err
}

// setTotalCell writes a cell of a total row. A count is no date or price,
// whatever its column holds: Excel gives it the General format.
func (e *Editor) setTotalCell(sheet string, row, col int, v input.Value, fn string) error {
	if err := e.Set(sheet, row, col, v); err != nil || fn != "count" && fn != "countNums" {
		return err
	}
	return e.applyNumFmt(sheet, grid.CellName(row, col), "General")
}

// TotalFunction reads the name of a total row's function; none is "".
func TotalFunction(s string) (string, error) {
	switch low := strings.ToLower(strings.TrimSpace(s)); low {
	case "none", "":
		return "", nil
	case "avg":
		return "average", nil
	case "counta":
		return "count", nil
	default:
		for fn := range totalFunctions {
			if strings.EqualFold(fn, low) {
				return fn, nil
			}
		}
	}
	return "", fmt.Errorf("%q is not a total row's function: sum, average, count, countNums, max, min, stdDev, var or none (any other formula goes in its cell with sheets set)", s)
}

// ColumnTotal is the function a table's column gets in the total row.
type ColumnTotal struct{ Column, Function string }

// SetTotals shows a table's total row, with functions for the columns given,
// or takes it away.
func (e *Editor) SetTotals(table string, on bool, fns []ColumnTotal) (TableChange, error) {
	var res TableChange
	if err := e.tablesFresh(); err != nil {
		return res, err
	}
	t, i, err := e.tableIs(table)
	if err != nil {
		return res, err
	}
	want := map[int]string{}
	for _, f := range fns {
		at := t.column(f.Column)
		if at < 0 {
			return res, fmt.Errorf("Excel table %s has no column %q (columns: %s)", t, f.Column, strings.Join(t.columns, ", "))
		}
		fn, err := TotalFunction(f.Function)
		if err != nil {
			return res, err
		}
		if was, twice := want[at]; twice && was != fn {
			return res, fmt.Errorf("column %q is given two functions, %s and %s: a total row has one of each column", t.columns[at], cmp.Or(was, "none"), cmp.Or(fn, "none"))
		}
		want[at] = fn
	}
	if on == (t.totals > 0) && len(want) == 0 {
		return res, fmt.Errorf("Excel table %s has %s total row already", t, map[bool]string{true: "a", false: "no"}[on])
	}
	if err := e.unshareSheet(t.sheet); err != nil {
		return res, err
	}
	if err := e.totalRow(i, on, len(want) > 0, &res); err != nil {
		return res, err
	}
	if len(want) > 0 {
		src, tn, err := e.settle(i)
		if err != nil {
			return res, err
		}
		src.eachColumn(func(k int, el string) string {
			if fn, ok := want[k]; ok {
				return setTotal(el, "", fn, "")
			}
			return el
		})
		for k, fn := range want {
			row, col := tn.ref.R2, tn.ref.C1+k
			v := input.Value{Kind: grid.Empty}
			if fn != "" {
				v = input.Value{Formula: subtotal(totalFunctions[fn], tn.name, tn.columns[k])}
			}
			if err := e.setTotalCell(tn.sheet, row, col, v, fn); err != nil {
				return res, err
			}
		}
	}
	return res, e.told(i, &res)
}

// SetTableStyle gives a table another style.
func (e *Editor) SetTableStyle(table, style string) (TableChange, error) {
	var res TableChange
	if err := e.tablesFresh(); err != nil {
		return res, err
	}
	_, i, err := e.tableIs(table)
	if err != nil {
		return res, err
	}
	name, err := e.tableStyle(style)
	if err != nil {
		return res, err
	}
	t, _, err := e.settle(i)
	if err != nil {
		return res, err
	}
	if styleInfoEl.Match(t.xml) {
		t.xml = styleInfoEl.ReplaceAllFunc(t.xml, func(m []byte) []byte {
			tag, rest := splitTag(string(m))
			return []byte(setAttr(tag, "name", name) + rest)
		})
	} else {
		at := bytes.Index(t.xml, []byte("</tableColumns>")) + len("</tableColumns>")
		t.xml = slices.Concat(t.xml[:at], []byte(styleInfo(name)), t.xml[at:])
	}
	return res, e.told(i, &res)
}

// RenameTable renames a table, and the formulas that name it.
func (e *Editor) RenameTable(table, to string) (TableChange, error) {
	var res TableChange
	if err := e.tablesFresh(); err != nil {
		return res, err
	}
	t, i, err := e.tableIs(table)
	if err != nil {
		return res, err
	}
	to = strings.TrimSpace(to)
	if err := e.checkTableName(to, i); err != nil {
		return res, err
	}
	if t.name == to {
		return res, fmt.Errorf("Excel table %s is called that already", t)
	}
	now, err := e.formulasNow()
	if err != nil {
		return res, err
	}
	uses := 0
	for _, f := range now {
		if formula.NamesTable(f.text, t.name) {
			uses++
		}
	}
	if text := e.namedAsText(t.name, true); len(text) > 0 {
		res.note("INDIRECT still names %s as text, which no rename follows: %s", t.name, firstFew(text))
	}
	src, _, err := e.settle(i)
	if err != nil {
		return res, err
	}
	src.xml = tableRoot.ReplaceAllFunc(src.xml, func(m []byte) []byte {
		return []byte(setAttr(setAttr(string(m), "name", to), "displayName", to))
	})
	src.name = to
	from := t.name
	rewrite := func(f, _ string) string { return formula.RenameTable(f, from, to) }
	e.rewriteEverywhere(rewrite)
	// Readers (including INDIRECT) are found by calcState.rereadTables.
	e.patches.renameName = rewrite
	if uses > 0 {
		res.note("%s now %s it", countOf(uses, "formula"), map[bool]string{true: "names", false: "name"}[uses == 1])
	}
	return res, e.told(i, &res)
}

// rewriteEverywhere rewrites the formulas of names, recorded rules, tables'
// parts and the cells as read.
func (e *Editor) rewriteEverywhere(rewrite func(f, home string) string) {
	for _, n := range e.namesList() {
		if text := rewrite(n.text, n.sheet); text != n.text {
			e.f.beside().WorkBook.DefinedNames.DefinedName[n.at].Data = text
			defer e.namesChanged()
		}
	}
	for i, t := range e.patches.tables {
		e.patches.tables[i].xml = tableFormula.ReplaceAllFunc(t.xml, func(m []byte) []byte {
			return rewriteGroup(tableFormula, m, func(f string) string { return rewrite(f, t.sheet) })
		})
	}
	for _, s := range e.wb.Sheets {
		e.asRewritten(s, func(f string, _, _ int) string { return rewrite(f, s.Name) })
	}
	e.edits++
}

// RemoveTable turns a table back into a range: its cells stay, and formulas
// that named it read them by address.
func (e *Editor) RemoveTable(table string) (TableChange, error) {
	var res TableChange
	if err := e.tablesFresh(); err != nil {
		return res, err
	}
	t, i, err := e.tableIs(table)
	if err != nil {
		return res, err
	}
	if oddTable.Match(t.xml) {
		return res, fmt.Errorf("Excel table %s is filled from a query or an XML map; turn it into a range in Excel", t)
	}
	if err := e.unslicedTable(t); err != nil {
		return res, err
	}
	if filterCol.Match(t.xml) {
		// Its filter goes, and the rows it hid show again.
		var shown []string
		for row := t.ref.R1 + t.headers; row <= t.ref.R2-t.totals; row++ {
			if v, err := e.f.GetRowVisible(t.sheet, row); err == nil && !v {
				if err := e.f.SetRowVisible(t.sheet, row, true); err != nil {
					return res, err
				}
				shown = append(shown, strconv.Itoa(row))
			}
		}
		e.rowsShown(t.sheet)
		if len(shown) > 0 {
			res.note("its filter went with it, and rows it hid show again: %s", listOf(shown, 10))
		}
	}
	now, err := e.formulasNow()
	if err != nil {
		return res, err
	}
	ft := t.formulaTable()
	rewrite := func(f, sheet string, row, col int) string { return formula.TableToCells(f, sheet, row, col, ft) }
	uses := 0
	for _, f := range now {
		text := rewrite(f.text, f.sheet, f.row, f.col)
		if text == f.text {
			continue
		}
		uses++
		if !strings.EqualFold(f.sheet, t.sheet) && formula.NamesOwnRow(f.text, t.name) {
			// On another sheet a table's own row (@) is no cell, and #VALUE!;
			// the cells of that row are, once they are named.
			if err := e.rewriteFormula(f.sheet, f.row, f.col, text); err != nil {
				return res, err
			}
			e.touch(f.sheet, f.row, f.col)
			if e.regrown == nil {
				e.regrown = map[cellKey]bool{}
			}
			e.regrown[keyOf(f.sheet, f.row, f.col)] = true
		}
	}
	if text := e.namedAsText(t.name, true); len(text) > 0 {
		res.note("INDIRECT still names %s as text, and gives #REF! now: %s", t.name, firstFew(text))
	}
	var left []string
	e.eachOther(func(kind, where, _, f string) {
		if kind == "pivot table" && strings.EqualFold(strings.TrimSpace(f), t.name) {
			left = append(left, where)
		}
	})
	if len(left) > 0 {
		res.note("%s read from %s by name, and cannot be refreshed until given another source: Change Data Source in Excel", map[bool]string{true: "a pivot table", false: fmt.Sprintf("%d pivot tables", len(left))}[len(left) == 1], t.name)
	}
	for _, n := range e.namesList() {
		if text := rewrite(n.text, n.sheet, 0, 0); text != n.text {
			e.f.beside().WorkBook.DefinedNames.DefinedName[n.at].Data = text
			defer e.namesChanged()
		}
	}
	for k, o := range e.patches.tables {
		if k == i {
			continue
		}
		on, ok := o.now(e.patches.rangeRewrites)
		if !ok {
			continue
		}
		e.patches.tables[k].xml = tableFormula.ReplaceAllFunc(o.xml, func(m []byte) []byte {
			return rewriteGroup(tableFormula, m, func(f string) string { return rewrite(f, on.sheet, on.ref.R1+on.headers, on.ref.C1) })
		})
	}
	for _, s := range e.wb.Sheets {
		e.asRewritten(s, func(f string, row, col int) string { return rewrite(f, s.Name, row, col) })
	}
	// The formulas read what they read before: their results stand.
	e.patches.cellFormulas = rewrite
	if note, err := e.bakeLook(t); err != nil {
		return res, err
	} else if note != "" {
		res.note("%s", note)
	}
	src := e.patches.tables[i]
	e.patches.tables = slices.Delete(e.patches.tables, i, i+1)
	if e.patches.goneTables == nil {
		e.patches.goneTables = map[string]bool{}
	}
	e.patches.goneTables[strings.ToLower(src.part)] = true
	e.edits++
	res.Table, res.Range = t.name, grid.FormatRef(t.sheet, t.ref)
	if uses > 0 {
		res.note("%s that named it now %s its cells", countOf(uses, "formula"), map[bool]string{true: "reads", false: "read"}[uses == 1])
	}
	return res, nil
}

// ResizeTable gives a table another range, over the same header row.
func (e *Editor) ResizeTable(table string, r grid.Range) (TableChange, error) {
	var res TableChange
	if err := e.tablesFresh(); err != nil {
		return res, err
	}
	t, i, err := e.tableIs(table)
	if err != nil {
		return res, err
	}
	if err := checkTable(t); err != nil {
		return res, err
	}
	first := r.R1 + t.headers
	switch {
	case r == t.ref:
		return res, fmt.Errorf("Excel table %s covers that already", t)
	case r.R1 != t.ref.R1:
		return res, fmt.Errorf("Excel table %s has its header in row %d, and a table keeps it there: give a range that begins at row %d", t, t.ref.R1, t.ref.R1)
	case r.Intersect(t.ref).Empty():
		return res, &CannotDo{fmt.Sprintf("%s shares no cell with Excel table %s: Excel resizes a table over part of itself", r, t), "sheets table remove, then add, moves it"}
	case r.R2-t.totals < first:
		return res, fmt.Errorf("%s leaves Excel table %s no data row, and a table keeps one", r, t)
	case t.totals > 0 && r.R2 < t.ref.R2:
		return res, &CannotDo{fmt.Sprintf("Excel table %s has a total row, and Excel does not make such a table shorter: take it off, resize, and put it back", t), fmt.Sprintf("sheets table total %s --off", t.name)}
	}
	if err := e.checkTableCells(t.sheet, r, t.name); err != nil {
		return res, err
	}
	if s := e.wb.Sheet(t.sheet); s != nil && s.Filter.R1 > 0 && !e.patches.noFilter[t.sheet] && !s.Filter.Intersect(r).Empty() {
		return res, &CannotDo{fmt.Sprintf("the sheet's filter is over %s, which the table would cut into; take it off first", s.Filter), fmt.Sprintf("sheets view %s --filter off", cliSheet(t.sheet))}
	}
	merged, err := e.mergesReaching(t.sheet, r)
	if err != nil {
		return res, err
	}
	for _, m := range merged {
		if t.ref.Intersect(m).Empty() {
			return res, &CannotDo{fmt.Sprintf("%s is merged, and a table's cells are not; unmerge it first", m), fmt.Sprintf("sheets style %s unmerge", cliRange(t.sheet, m))}
		}
	}
	lo, hi := max(r.C1, t.ref.C1)-t.ref.C1, min(r.C2, t.ref.C2)-t.ref.C1 // the columns that stay
	if lo > 0 {
		if err := checkFilter(t, 0, lo-1); err != nil {
			return res, err
		}
	}
	if hi < len(t.columns)-1 {
		if err := checkFilter(t, hi+1, len(t.columns)-1); err != nil {
			return res, err
		}
	}
	was, now := t.ref.R2-t.totals, r.R2-t.totals // the last data rows
	if t.totals > 0 {
		// Excel moves what stands between the total row and its new place up
		// into the table, a row; sheets has it moved out of the way first.
		for row := t.ref.R2 + 1; row <= r.R2; row++ {
			for c := r.C1; c <= r.C2; c++ {
				if e.contentNow(t.sheet, row, c) {
					return res, &CannotDo{fmt.Sprintf("%s holds a value, and the total row moves down past it: move it first, or take the total row off, resize, and put it back", grid.FormatRef(t.sheet, grid.Range{R1: row, C1: c, R2: row, C2: c})), "sheets move"}
				}
			}
		}
	}
	if err := e.unshareSheet(t.sheet); err != nil {
		return res, err
	}

	// The columns that leave: what named them has nothing to read.
	dropped := append(slices.Clone(t.columns[:lo]), t.columns[hi+1:]...)
	if lo > 0 {
		if err := e.dropColumnRefs(t, 0, lo-1); err != nil {
			return res, err
		}
	}
	if hi < len(t.columns)-1 {
		if err := e.dropColumnRefs(t, hi+1, len(t.columns)-1); err != nil {
			return res, err
		}
	}
	src, t, err := e.settle(i)
	if err != nil {
		return res, err
	}
	calc := t.calculated() // #REF! by now for a column that leaves
	// Cells that leave name the table where they did not have to: [Price]
	// alone is a column of the table a cell is in.
	if r.Intersect(t.ref) != t.ref {
		all, err := e.formulasNow()
		if err != nil {
			return res, err
		}
		for _, f := range all {
			if !strings.EqualFold(f.sheet, t.sheet) || !t.ref.Contains(f.row, f.col) || r.Contains(f.row, f.col) {
				continue
			}
			if text := formula.QualifyTable(f.text, t.name); text != f.text {
				if err := e.rewriteFormula(f.sheet, f.row, f.col, text); err != nil {
					return res, err
				}
				e.touch(f.sheet, f.row, f.col)
			}
		}
	}
	// The total row's cells go to where it is now; those of columns that leave
	// stay with them.
	if t.totals > 0 && r.R2 > t.ref.R2 {
		row := grid.Range{R1: t.ref.R2, C1: t.ref.C1 + lo, R2: t.ref.R2, C2: t.ref.C1 + hi}
		b, err := e.take(t.sheet, row)
		if err != nil {
			return res, err
		}
		for k, h := range b.cells.all() {
			if err := e.put(t.sheet, r.R2, row.C1+k[1], h, h.formula, pasteAll); err != nil {
				return res, err
			}
		}
		if err := e.wipe(t.sheet, row, nil, pasteWhat{contents: true}); err != nil {
			return res, err
		}
	}
	// References over all of a column's rows follow its end, in formulas and
	// charts, and those to the total row follow that.
	if now != was {
		body := grid.Range{R1: first, C1: t.ref.C1, R2: was, C2: t.ref.C2}
		total := func(f, home string) string {
			if t.totals == 0 {
				return f
			}
			return formula.MoveTotal(f, home, t.sheet, t.ref.C1+lo, t.ref.C1+hi, t.ref.R2, r.R2)
		}
		grown := func(f, home string) string {
			f = total(f, home)
			return formula.GrowRanges(f, home, t.sheet, body.R1, body.R2, now, body.C1, body.C2)
		}
		outside := func(f, home string) string {
			f = total(f, home)
			return formula.GrowAllRanges(f, home, t.sheet, body.R1, body.R2, now, body.C1, body.C2)
		}
		all, err := e.formulasNow()
		if err != nil {
			return res, err
		}
		for _, f := range all {
			grow := outside
			if strings.EqualFold(f.sheet, t.sheet) && t.ref.Union(r).Contains(f.row, f.col) {
				grow = grown // a running total reaches its own row
			}
			if text := grow(f.text, f.sheet); text != f.text {
				if err := e.rewriteFormula(f.sheet, f.row, f.col, text); err != nil {
					return res, err
				}
				e.touch(f.sheet, f.row, f.col)
				if e.regrown == nil {
					e.regrown = map[cellKey]bool{}
				}
				e.regrown[keyOf(f.sheet, f.row, f.col)] = true
			}
		}
		e.patches.rangeRewrites = append(e.patches.rangeRewrites, func(f string) string { return outside(f, "") })
		if err := e.regrow(func(f, home string) string {
			if home != "" && !strings.EqualFold(home, t.sheet) {
				return total(f, home)
			}
			return outside(f, home)
		}); err != nil {
			return res, err
		}
		// The cells of the total row went down, and those it passed up a row.
		cells := func(f string) string {
			sheet, at, ok := splitRef(f)
			rg, err := grid.ParseRange(strings.ReplaceAll(at, "$", ""))
			if t.totals == 0 || !ok || err != nil || !strings.EqualFold(sheet, t.sheet) || rg.C1 < t.ref.C1+lo || rg.C2 > t.ref.C1+hi || rg.R1 != rg.R2 {
				return f
			}
			switch row := rg.R1; {
			case row == t.ref.R2:
				rg.R1, rg.R2 = r.R2, r.R2
			case row > t.ref.R2 && row <= r.R2:
				rg.R1, rg.R2 = row-1, row-1
			}
			return grid.FormatRef(sheet, rg)
		}
		e.follow(followStep{refs: func(f string) string { return outside(f, "") }, cells: cells})
		// Its own columns' formulas too, as their cells have them now.
		own := func(f string) string { return grown(f, t.sheet) }
		src.xml = tableFormula.ReplaceAllFunc(src.xml, func(m []byte) []byte { return rewriteGroup(tableFormula, m, own) })
		for k := range calc {
			calc[k] = own(calc[k])
		}
	}
	src.from = len(e.patches.rangeRewrites)

	// The part: columns that stay as they are, new ones named after their
	// headers.
	els := tableColumnElem.FindAllString(string(src.xml), -1)
	id := 0
	for _, el := range els {
		if g := tableColID.FindStringSubmatch(el); g != nil {
			v, _ := strconv.Atoi(g[1])
			id = max(id, v)
		}
	}
	old := t.ref
	heads := make([]string, r.Cols())
	if t.headers > 0 {
		// Headers left empty beside one that counts count on: Q1, Q2.
		prev, err := e.f.GetCellValue(t.sheet, grid.CellName(r.R1, old.C2), excelize.Options{RawCellValue: true})
		if err != nil {
			return res, err
		}
		for c := old.C2 + 1; c <= r.C2; c++ {
			next := nextInSeries(prev)
			if e.contentNow(t.sheet, r.R1, c) {
				if next, err = e.f.GetCellValue(t.sheet, grid.CellName(r.R1, c)); err != nil {
					return res, err
				}
			} else if next == "" {
				break
			} else if err := e.Set(t.sheet, r.R1, c, input.Value{Kind: grid.Text, Text: next}); err != nil {
				return res, err
			}
			prev = next
		}
		if heads, err = e.headerTexts(t.sheet, grid.Range{R1: r.R1, C1: r.C1, R2: r.R1, C2: r.C2}, func(c int) bool { return c >= old.C1 && c <= old.C2 }, &res); err != nil {
			return res, err
		}
	}
	var cols strings.Builder
	for c := r.C1; c <= r.C2; c++ {
		if c >= old.C1 && c <= old.C2 {
			cols.WriteString(els[c-old.C1])
			continue
		}
		id++
		h := heads[c-r.C1]
		if t.headers == 0 {
			h = "Column" + strconv.Itoa(id)
		}
		fmt.Fprintf(&cols, `<tableColumn id="%d" name="%s"/>`, id, attrEscape(encodeColumnName(h)))
	}
	a, z := bytes.Index(src.xml, []byte("<tableColumns")), bytes.Index(src.xml, []byte("</tableColumns>"))
	if a < 0 || z < a {
		return res, fmt.Errorf("Excel table %s is not written as expected", t)
	}
	src.xml = slices.Concat(src.xml[:a], []byte(fmt.Sprintf(`<tableColumns count="%d">%s`, r.Cols(), cols.String())), src.xml[z:])
	if d := old.C1 - r.C1; d != 0 {
		src.xml = filterCol.ReplaceAllFunc(src.xml, func(el []byte) []byte {
			g := filterColID.FindSubmatch(el)
			if g == nil {
				return el
			}
			n, _ := strconv.Atoi(string(g[2]))
			return filterColID.ReplaceAll(el, []byte("${1}"+strconv.Itoa(n+d)+"${3}"))
		})
	}
	src.setRef(r)
	src.xml = sortStateEl.ReplaceAll(src.xml, nil)
	e.edits++

	// New rows of calculated columns.
	filled, own := 0, []string{}
	for k, f := range calc {
		c := old.C1 + k
		if f == "" || c < r.C1 || c > r.C2 {
			continue
		}
		f = formula.FromFile(f)
		for row := was + 1; row <= now; row++ {
			if e.contentNow(t.sheet, row, c) && !(t.totals > 0 && row == old.R2) {
				own = append(own, grid.CellName(row, c)) // stays, as in Excel
				continue
			}
			if err := e.SetLike(t.sheet, row, c, first, input.Value{Formula: formula.Shift(f, row-first, 0)}); err != nil {
				return res, err
			}
			filled++
		}
	}
	if filled > 0 {
		res.note("%s of its calculated columns filled", countOf(filled, "new cell"))
	}
	if len(own) > 0 {
		res.note("%s kept its own value in a calculated column, as in Excel: %s", countOf(len(own), "cell"), listOf(own, 5))
	}
	if now < was {
		if was == now+1 {
			res.note("row %d is out of it, its cells as they were", was)
		} else {
			res.note("rows %d:%d are out of it, their cells as they were", now+1, was)
		}
	}
	if len(dropped) > 0 {
		res.note("%s out of it, %s cells as they were: %s", map[bool]string{true: "a column is", false: countOf(len(dropped), "column") + " are"}[len(dropped) == 1],
			map[bool]string{true: "its", false: "their"}[len(dropped) == 1], strings.Join(dropped, ", "))
	}
	return res, e.told(i, &res)
}

var countsUp = regexp.MustCompile(`^(.*?)(\d+)$`)

// inSeries are the lists Excel counts on from, a name or its short form.
var inSeries = [][]string{
	{"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"},
	{"January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"},
	{"Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"},
	{"Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"},
	{"Q1", "Q2", "Q3", "Q4"},
}

// nextInSeries is the header Excel gives a new column beside one that counts
// (Q1, Units2, Jan); "" beside any other.
func nextInSeries(h string) string {
	for _, l := range inSeries {
		for i, n := range l {
			if strings.EqualFold(n, h) {
				return l[(i+1)%len(l)]
			}
		}
	}
	m := countsUp.FindStringSubmatch(h)
	if m == nil || len(m[2]) > 15 {
		return ""
	}
	n, _ := strconv.Atoi(m[2])
	return m[1] + fmt.Sprintf("%0*d", len(m[2]), n+1)
}

var slicerOf = regexp.MustCompile(`<(?:\w+:)?tableSlicerCache\b[^>]*?\stableId="(\d+)"`)

// unslicedTable refuses to take apart, or copy, a table that slicers filter.
func (e *Editor) unslicedTable(t tableNow) error {
	if e.data == nil {
		return nil
	}
	p, _, err := openPkg(e.data)
	if err != nil {
		return err
	}
	for name := range p.files {
		if !strings.HasPrefix(name, "xl/slicercaches/") {
			continue
		}
		b, err := p.read(name)
		if err != nil {
			return err
		}
		for _, m := range slicerOf.FindAllSubmatch(b, -1) {
			if string(m[1]) == strconv.Itoa(tableNumber(t.xml)) {
				return fmt.Errorf("Excel table %s has slicers, which sheets does not know how to keep right; take them away in Excel first", t)
			}
		}
	}
	return nil
}
