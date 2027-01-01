package xlsx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"html"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"sync/atomic"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// Excel tables (Insert › Table) are parts of their own: a range whose
// first row names the columns, perhaps a totals row at the bottom. excelize
// does not keep them right through edits: it skips tables stored under an
// absolute part path (as openpyxl writes them) and resets totals rows. So
// sheets rebuilds every table part from the file's original XML when
// saving. Its ranges follow moved rows and columns through the same
// rewrites as charts. Its column names follow the header cells, as Excel
// requires.

// tableSource is a table as the file had it when opened.
type tableSource struct {
	sheet string
	tablePart
	// from counts the range rewrites its range and part follow already
	// (see Editor.rebase).
	from int
}

// tableNow is where a table stands after the edits so far.
type tableNow struct {
	name    string
	sheet   string
	ref     grid.Range
	headers int
	totals  int // 0 once its totals row is deleted
	columns []string
	xml     []byte // its part as opened

	// was and rewrites are what it comes from (see formulasNow).
	was      tableSource
	rewrites []func(string) string
}

// formulaNow brings a formula of the table's part (a calculated column's),
// which is written for its first data row, to where the table is now: the
// formula most of its rows have by now. One row alone may not have it: in a
// running balance (N(C3)+B4) the row under one put in still reads the row
// it read before, and the row under one deleted reads #REF!, while the
// column goes on as it was, as in Excel.
func (t tableNow) formulaNow(f string) string {
	// Even without a cell address a sheet name may change (Jan:Mar!Tax).
	if len(t.rewrites) == 0 || !strings.Contains(f, "!") && !formula.HasRefs(f) {
		return f
	}
	first, last := t.was.ref.R1+t.was.headers, t.was.ref.R2-t.was.totals
	head := t.ref.R1 + t.headers
	// What a row's formula has become, written for the first data row.
	at := func(r int) (string, bool) {
		var sheet string
		var now grid.Range
		ok := false
		// A cell of the row, for a range of one could grow; any that stayed.
		for c := t.was.ref.C1; c <= t.was.ref.C2 && !ok; c++ {
			sheet, now, ok = locate(t.was.sheet, grid.Range{R1: r, C1: c, R2: r, C2: c}, t.rewrites)
		}
		if !ok {
			return "", false // deleted
		}
		g := formula.OnSheet(formula.Shift(f, r-first, 0), t.was.sheet)
		for _, fn := range t.rewrites {
			g = fn(g)
		}
		// The rows of another sheet it reads did not move with the table's: the
		// first data row reads the one it did, whichever row it is by now
		// (excel-edits/table-insert-first-elsewhere).
		return formula.ShiftRows(formula.OffSheet(g, sheet), head-now.R1, first-r), true
	}
	same := formula.OffSheet(formula.OnSheet(f, t.was.sheet), t.was.sheet)
	as := func(g string) string {
		if g == same {
			return f
		}
		return g
	}
	mid := (first + last) / 2
	a, okA := at(first)
	b, okB := at(mid)
	c, okC := at(last)
	if okA && okB && okC && a == b && b == c && last-first >= 2 {
		return as(a)
	}
	// Those at its start, its middle and its end.
	var rows []int
	for _, from := range []int{first, max(first, mid-5), last - 9} {
		for r := max(first, from); r < from+10 && r <= last; r++ {
			if len(rows) == 0 || r > rows[len(rows)-1] {
				rows = append(rows, r)
			}
		}
	}
	lost := strings.Count(f, "#REF!")
	votes := map[string]int{}
	best, broken := "", ""
	vote := func(r int) {
		g, ok := at(r)
		switch {
		case !ok:
		case strings.Count(g, "#REF!") > lost:
			if broken == "" {
				broken = g
			}
		default:
			// Of two as common, the one the later rows have: rows are added
			// after those.
			if votes[g]++; votes[g] >= votes[best] {
				best = g
			}
		}
	}
	for _, r := range rows {
		vote(r)
	}
	if len(votes) == 1 && broken == "" {
		return as(best) // whatever is below: a table of one row has no more of it
	}
	for r := last + 1; r <= last+3; r++ { // where it would go on
		vote(r)
	}
	switch {
	case best != "":
		return as(best)
	case broken != "":
		return as(broken)
	}
	return f
}

// calculated are the formulas of its calculated columns, as they are now.
func (t tableNow) calculated() []string {
	out := calculatedFormulas(t.xml)
	for i, f := range out {
		out[i] = t.formulaNow(f)
	}
	return out
}

// partFilter keeps the filter of a table's part off its totals row only: a
// row put in just above that one is filtered too, as in Excel.
func (t tableNow) partFilter(data []byte) []byte {
	return autoFilterEl.ReplaceAllFunc(data, func(m []byte) []byte {
		g := refAttr.FindSubmatch(m)
		if g == nil {
			return m
		}
		r, err := grid.ParseRange(string(g[2]))
		if err != nil || r.R1 != t.ref.R1 || r.R2 >= t.ref.R2-t.totals {
			return m
		}
		r.R2 = t.ref.R2 - t.totals
		return refAttr.ReplaceAll(m, []byte("${1}"+r.String()+"${3}"))
	})
}

// partMoved is a table's part with its ranges moved by rewrites; false when the
// table is gone. A sort by a column deleted goes with it, as in Excel.
func (t tableSource) partMoved(rewrites []func(string) string) ([]byte, bool) {
	moved := func(m []byte) ([]byte, bool) {
		sub := refAttr.FindSubmatch(m)
		if sub == nil {
			return m, true
		}
		rg, err := grid.ParseRange(string(sub[2]))
		if err != nil {
			return m, true
		}
		_, now, ok := locate(t.sheet, rg, rewrites)
		if !ok {
			return nil, false
		}
		return refAttr.ReplaceAll(m, []byte("${1}"+now.String()+"${3}")), true
	}
	data := sortStateEl.ReplaceAllFunc(t.xml, func(el []byte) []byte {
		el = sortByEl.ReplaceAllFunc(el, func(by []byte) []byte {
			if _, ok := moved(by); !ok {
				return nil
			}
			return by // moved with the rest, below
		})
		if !sortByEl.Match(el) {
			return nil
		}
		return el
	})
	whole := true
	data = refAttr.ReplaceAllFunc(data, func(m []byte) []byte {
		now, ok := moved(m)
		if !ok {
			whole = false
			return m
		}
		return now
	})
	return data, whole
}

// partFormulas are the formulas of a table's part brought up to now.
func (t tableNow) partFormulas(data []byte) []byte {
	// A total's formula, kept while the table shows no totals too, reads what a
	// cell's does.
	data = totalsFormula.ReplaceAllFunc(data, func(m []byte) []byte {
		return rewriteGroup(totalsFormula, m, func(f string) string {
			same := formula.OffSheet(formula.OnSheet(f, t.was.sheet), t.was.sheet)
			g := formula.OnSheet(f, t.was.sheet)
			for _, fn := range t.rewrites {
				g = fn(g)
			}
			if g = formula.OffSheet(g, t.sheet); g == same {
				return f
			}
			return g
		})
	})
	return calculatedFormula.ReplaceAllFunc(data, func(m []byte) []byte {
		g := calculatedFormula.FindSubmatch(m)
		text := html.UnescapeString(string(g[1]))
		out := t.formulaNow(text)
		if out == text {
			return m
		}
		return bytes.Replace(m, append(append([]byte(">"), g[1]...), "</"...), append(append([]byte(">"), xmlEscape(out)...), "</"...), 1)
	})
}

// columnNames reads the column names of a table part, in order.
func columnNames(data []byte) []string {
	var out []string
	for _, tag := range tableColumn.FindAll(data, -1) {
		if m := nameAttr.FindSubmatch(tag); m != nil {
			out = append(out, grid.UnescapedText(html.UnescapeString(string(m[2]))))
		}
	}
	return out
}

// calculatedFormulas reads the formulas of a table part's calculated
// columns, one per column ("" for the others); nil when there are none.
func calculatedFormulas(data []byte) []string {
	var out []string
	found := false
	for _, m := range tableColumnElem.FindAllSubmatch(data, -1) {
		f := ""
		if c := calculatedFormula.FindSubmatch(m[1]); c != nil {
			f, found = strings.TrimPrefix(html.UnescapeString(string(c[1])), "="), true
		}
		out = append(out, f)
	}
	if !found {
		return nil
	}
	return out
}

// formulaTable is the table as structured references see it.
func (t tableNow) formulaTable() formula.Table {
	return formula.Table{Name: t.name, Sheet: t.sheet, Ref: t.ref, Headers: t.headers, Totals: t.totals, Columns: t.columns}
}

// locate follows a range of sheet through the range rewrites: the sheet it
// is now on, and where. ok is false when the range was deleted.
func locate(sheet string, rg grid.Range, rewrites []func(string) string) (string, grid.Range, bool) {
	f := ChartRef(sheet, rg)
	for _, fn := range rewrites {
		f = fn(f)
	}
	i := strings.LastIndex(f, "!")
	if i < 0 {
		return "", grid.Range{}, false
	}
	moved, err := grid.ParseRange(strings.ReplaceAll(f[i+1:], "$", ""))
	if err != nil {
		return "", grid.Range{}, false
	}
	name := f[:i]
	if strings.HasPrefix(name, "'") && strings.HasSuffix(name, "'") && len(name) >= 2 {
		name = strings.ReplaceAll(name[1:len(name)-1], "''", "'")
	}
	return name, moved, true
}

// now locates the table after the rewrites.
func (t tableSource) now(rewrites []func(string) string) (tableNow, bool) {
	rewrites = rewrites[min(t.from, len(rewrites)):]
	sheet, ref, ok := locate(t.sheet, t.ref, rewrites)
	if !ok {
		return tableNow{}, false
	}
	tn := tableNow{name: t.name, sheet: sheet, ref: ref, headers: t.headers, columns: columnNames(t.xml), xml: t.xml, was: t, rewrites: rewrites}
	if t.totals > 0 {
		totals := t.ref
		totals.R1 = totals.R2 - t.totals + 1
		if _, _, ok := locate(t.sheet, totals, rewrites); ok {
			tn.totals = t.totals
		}
	}
	return tn, true
}

// ExtendTable makes the charts and the Excel table of a table whose data
// is body take in n rows written right below it: their ranges within its
// columns that end at its last row grow by n. Call it after inserting the
// rows, when there was something below to move.
func (e *Editor) ExtendTable(sheet string, body grid.Range, n int) {
	if err := e.lookAppended(sheet, body, n); err != nil {
		e.warnings = append(e.warnings, "could not give the new rows their table's look: "+err.Error())
	}
	e.touchHanded(sheet, grid.Range{R1: body.R2 + 1, C1: body.C1, R2: body.R2 + n, C2: body.C2})
	extended := func(f string) string {
		return formula.ExtendRangesIn(f, "", sheet, body.R2, body.R2+n, body.C1, body.C2)
	}
	e.patches.rangeRewrites = append(e.patches.rangeRewrites, extended)
	e.follow(followStep{refs: extended, cells: func(f string) string { return f }})
	// Formulas reading a column of the table whole take in the new rows,
	// as Excel's references to a table's columns do.
	if all, err := e.formulasNow(); err == nil {
		for _, f := range all {
			grown := formula.GrowRanges(f.text, f.sheet, sheet, body.R1, body.R2, body.R2+n, body.C1, body.C2)
			if grown == f.text {
				continue
			}
			if err := e.rewriteFormula(f.sheet, f.row, f.col, grown); err != nil {
				e.warnings = append(e.warnings, "could not extend "+grid.FormatRef(f.sheet, grid.Range{R1: f.row, C1: f.col, R2: f.row, C2: f.col})+": "+err.Error())
				continue
			}
			k := keyOf(f.sheet, f.row, f.col)
			wrote := e.changed.has(k) && !e.regrown[k]
			e.touch(f.sheet, f.row, f.col)
			if !wrote {
				// Excel grows it; the command did not write it. Its result
				// before is the one it stored (see effectOf).
				if e.regrown == nil {
					e.regrown = map[cellKey]bool{}
				}
				e.regrown[k] = true
			}
		}
	}
	if err := e.growRecords(sheet, body, n); err != nil {
		e.warnings = append(e.warnings, "could not extend recorded styling: "+err.Error())
	}
}

// touchHanded takes the cells of r that the streaming editor wrote before
// handing over as written now, as an Excel table takes them in: only from
// then on does what reads the table read them.
func (e *Editor) touchHanded(sheet string, r grid.Range) {
	for k, name := range e.handed.all() {
		if k.sheet == strings.ToLower(sheet) && r.Contains(k.row, k.col) {
			e.touch(name, k.row, k.col)
		}
	}
}

// tablesOn lists the Excel tables on a sheet where they stand now.
func (e *Editor) tablesOn(sheet string) []tableNow {
	var out []tableNow
	for _, t := range e.patches.tables {
		if tn, ok := t.now(e.patches.rangeRewrites); ok && strings.EqualFold(tn.sheet, sheet) {
			out = append(out, tn)
		}
	}
	return out
}

// allTables lists the workbook's tables as they are now.
func (e *Editor) allTables() []tableNow {
	var out []tableNow
	for _, t := range e.patches.tables {
		if tn, ok := t.now(e.patches.rangeRewrites); ok {
			out = append(out, tn)
		}
	}
	return out
}

// holds tells whether a cell is in the table's data rows.
func (t tableNow) holds(row, col int) bool {
	return col >= t.ref.C1 && col <= t.ref.C2 && row >= t.ref.R1+t.headers && row <= t.ref.R2-t.totals
}

func (t tableNow) String() string { return fmt.Sprintf("%q (%s)", t.name, t.ref) }

// checkTableRows refuses deleting rows a table cannot do without: its
// header row, or all of its data rows.
func (e *Editor) checkTableRows(sheet string, from, to int) error {
	for _, t := range e.tablesOn(sheet) {
		if err := t.keepsRows(from, to); err != nil {
			return err
		}
	}
	return nil
}

// keepsRows is checkTableRows for one table.
func (t tableNow) keepsRows(from, to int) error {
	if t.headers > 0 && from <= t.ref.R1 && to >= t.ref.R1 {
		return fmt.Errorf("row %d is the header row of Excel table %s; sheets cannot delete it (Excel would remove the table)", t.ref.R1, t)
	}
	first, last := t.ref.R1+t.headers, t.ref.R2-t.totals
	if first <= last && from <= first && to >= last {
		return fmt.Errorf("rows %d:%d are all the data rows of Excel table %s; a table keeps at least one", first, last, t)
	}
	return nil
}

var (
	tableRoot   = regexp.MustCompile(`<table\b[^>]*>`)
	displayAttr = regexp.MustCompile(`\sdisplayName="([^"]*)"`)
	refAttr     = regexp.MustCompile(`(\sref=")([^"]*)(")`)
	totalsAttr  = regexp.MustCompile(`\stotalsRowCount="\d+"`)
	tableColumn = regexp.MustCompile(`<tableColumn\b[^>]*>`)
	// A whole tableColumn element, with what it holds.
	tableColumnElem   = regexp.MustCompile(`(?s)<tableColumn\b(?:[^>]*/>|[^>]*>(.*?)</tableColumn>)`)
	calculatedFormula = regexp.MustCompile(`(?s)<calculatedColumnFormula\b[^>]*>([^<]*)</calculatedColumnFormula>`)
	nameAttr          = regexp.MustCompile(`(\sname=")([^"]*)(")`)
	// Formulas a table part keeps: of calculated columns and totals.
	totalsFormula = regexp.MustCompile(`(<totalsRowFormula\b[^>]*>)([^<]*)(</totalsRowFormula>)`)
	tableFormula  = regexp.MustCompile(`(<(?:calculatedColumnFormula|totalsRowFormula)\b[^>]*>)([^<]*)(</[a-zA-Z]+>)`)
)

// renameColumnsIn applies the column renames to the cell formulas of a
// worksheet part.
func renameColumnsIn(b []byte, sheet string, p *patches) []byte {
	return rewriteCells(b, func(string) bool { return true }, func(m []byte, ref string) []byte {
		if !bytes.Contains(m, []byte("<f")) || !bytes.Contains(m, []byte("[")) {
			return m
		}
		r, c, _ := grid.ParseCell(ref)
		return rewriteFormulas(m, func(f string) string {
			return p.renameColumns(f, func(cr *columnRename) bool {
				return strings.EqualFold(cr.sheet, sheet) && cr.ref.Contains(r, c)
			})
		})
	})
}

// fixTables rebuilds the table parts for saving: ranges moved with the
// rows and columns, column names taken from the header cells. Header cells
// left empty or repeating a name get one, as Excel does.
func (e *Editor) fixTables() error {
	e.patches.tableXML = map[string][]byte{}
	e.patches.columnRenames = nil
	names := map[string]string{} // part → table name
	for _, t := range e.patches.tables {
		tn, ok := t.now(e.patches.rangeRewrites)
		if i, err := e.f.GetSheetIndex(tn.sheet); !ok || err != nil || i < 0 {
			continue // gone with its sheet; excelize has dropped it
		}
		data, ok := t.partMoved(e.patches.rangeRewrites[t.from:])
		if !ok {
			continue
		}
		if tn.totals == 0 && t.totals > 0 {
			data = totalsAttr.ReplaceAll(data, nil)
		}
		data = tn.partFilter(tn.partFormulas(data))
		if tn.headers > 0 && !e.namedAlready(t, tn) {
			var err error
			if data, err = e.nameColumns(tn, data); err != nil {
				return err
			}
		}
		e.patches.tableXML[strings.ToLower(t.part)] = data
		names[strings.ToLower(t.part)] = t.name
	}

	// Formulas kept in table parts (calculated columns, totals) follow
	// renamed columns too; formulas in cells follow when saving.
	if len(e.patches.columnRenames) > 0 {
		for part, data := range e.patches.tableXML {
			e.patches.tableXML[part] = tableFormula.ReplaceAllFunc(data, func(m []byte) []byte {
				g := tableFormula.FindSubmatch(m)
				text := html.UnescapeString(string(g[2]))
				out := e.patches.renameColumns(text, func(cr *columnRename) bool { return strings.EqualFold(cr.table, names[part]) })
				if out == text {
					return m
				}
				return append(append(append([]byte{}, g[1]...), xmlEscape(out)...), g[3]...)
			})
		}
	}
	return nil
}

// namedAlready tells whether a table's columns are named after its header
// cells and excelize has not read its sheet, so that nothing in it changed:
// it need not be read for the names, and stays as it was in the file.
func (e *Editor) namedAlready(t tableSource, tn tableNow) bool {
	part, sh := e.parts[tn.sheet], e.wb.Sheet(tn.sheet)
	if _, read := e.f.beside().Sheet.Load(part); read || part == "" || sh == nil || e.out != nil || e.structural || e.sheetsChanged || t.from > 0 || len(tn.columns) != tn.ref.Cols() {
		return false
	}
	for i, name := range tn.columns {
		c := sh.Get(tn.ref.R1, tn.ref.C1+i)
		if c.Kind != grid.Text || c.Formula != "" || c.Text != name || headerText(name) != name {
			return false
		}
	}
	return slices.Equal(headerNames(tn.columns), tn.columns)
}

// columnRename is a table's columns renamed after their headers.
type columnRename struct {
	sheet, table string
	ref          grid.Range
	renames      map[string]string // lower-cased old name → new
	pairs        []string          // "Units" → "Qty", for the output
	used         atomic.Bool       // a formula named one of them
}

// renameColumns applies the column renames to a formula; inside tells
// whether the formula sits inside a table (where [Units] means its column).
func (p *patches) renameColumns(f string, inside func(*columnRename) bool) string {
	for _, cr := range p.columnRenames {
		if g := formula.RenameTableColumns(f, cr.table, inside(cr), cr.renames); g != f {
			f = g
			cr.used.Store(true)
		}
	}
	return f
}

// renameNotes describes the renamed columns, after saving has applied them.
func (p *patches) renameNotes() []string {
	var out []string
	for _, cr := range p.columnRenames {
		note := fmt.Sprintf("columns of Excel table %q renamed after their headers: %s", cr.table, strings.Join(cr.pairs, ", "))
		if cr.used.Load() {
			note += "; formulas naming them now use the new names, as Excel would"
		}
		out = append(out, note)
	}
	return out
}

// headerNames gives a table's columns names, from what its headers say: an
// empty one is Column1, or the first number free; of a name two have, the
// leftmost keeps it, whichever was typed, and the next is Price2, as in Excel
// (internal/cli/testdata/excel-edits/table-header-renamed*).
func headerNames(texts []string) []string {
	owner := map[string]int{}
	for i, text := range texts {
		if _, taken := owner[strings.ToLower(text)]; !taken {
			owner[strings.ToLower(text)] = i
		}
	}
	names := slices.Clone(texts)
	for i, text := range texts {
		if text != "" && owner[strings.ToLower(text)] == i {
			continue
		}
		base, n := text, 2
		if text == "" {
			base, n = "Column", 1
		}
		for ; ; n++ {
			names[i] = base + strconv.Itoa(n)
			if _, taken := owner[strings.ToLower(names[i])]; !taken {
				break
			}
		}
		owner[strings.ToLower(names[i])] = i
	}
	return names
}

func headerNamed(cell, table, was, now string) string {
	why := "was empty"
	if was != "" {
		why = fmt.Sprintf("repeated %q", was)
	}
	return fmt.Sprintf("header %s of Excel table %q %s; it is now %q, as Excel would name it", cell, table, why, now)
}

// nameColumns sets each table column's name to its header cell's text.
func (e *Editor) nameColumns(t tableNow, data []byte) ([]byte, error) {
	cols := tableColumn.FindAllIndex(data, -1)
	if len(cols) != t.ref.Cols() {
		return data, nil // not the shape sheets knows; leave it be
	}
	texts := make([]string, len(cols))
	typed := map[int]string{} // headers as typed, where Excel does not keep them so
	for i := range cols {
		cell := grid.CellName(t.ref.R1, t.ref.C1+i)
		text, err := e.f.GetCellValue(t.sheet, cell, excelize.Options{RawCellValue: true})
		if err != nil {
			return nil, err
		}
		if f, _ := e.f.GetCellFormula(t.sheet, cell); f != "" {
			text = "" // header cells hold text, not formulas
		}
		if kept := headerText(text); kept != text && !namedSo(data[cols[i][0]:cols[i][1]], text) {
			if err := setText(e.f, t.sheet, cell, kept); err != nil {
				return nil, err
			}
			e.touch(t.sheet, t.ref.R1, t.ref.C1+i)
			e.warnings = append(e.warnings, fmt.Sprintf("header %s of Excel table %q held a control character, which Excel does not keep in one; it is now %q, as in Excel", cell, t.name, kept))
			typed[i], text = text, kept
		}
		texts[i] = text
	}
	names := headerNames(texts)
	for i, text := range names {
		cell := grid.CellName(t.ref.R1, t.ref.C1+i)
		switch typ, _ := e.f.GetCellType(t.sheet, cell); {
		case text != texts[i]:
			if err := setText(e.f, t.sheet, cell, text); err != nil {
				return nil, err
			}
			e.touch(t.sheet, t.ref.R1, t.ref.C1+i)
			// The new heading can be the first value beyond the old extent.
			// Aggregates use that extent to skip empty cells.
			e.grow(t.sheet, grid.Range{R1: t.ref.R1, C1: t.ref.C1 + i, R2: t.ref.R1, C2: t.ref.C1 + i})
			e.warnings = append(e.warnings, headerNamed(cell, t.name, texts[i], text))
		case typ != excelize.CellTypeSharedString && typ != excelize.CellTypeInlineString:
			// A number or date as a header: Excel keeps header cells as text.
			if err := setText(e.f, t.sheet, cell, text); err != nil {
				return nil, err
			}
			e.touch(t.sheet, t.ref.R1, t.ref.C1+i)
		}
	}

	// Rebuild from the end so earlier offsets stay valid.
	out := append([]byte(nil), data...)
	cr := &columnRename{sheet: t.sheet, table: t.name, ref: t.ref, renames: map[string]string{}}
	for i := len(cols) - 1; i >= 0; i-- {
		tag := out[cols[i][0]:cols[i][1]]
		sub := nameAttr.FindSubmatchIndex(tag)
		if sub == nil {
			continue
		}
		stored := html.UnescapeString(string(tag[sub[4]:sub[5]]))
		old, want := grid.UnescapedText(stored), encodeColumnName(names[i])
		if old == names[i] {
			continue
		}
		if old != "" { // "": a column just added
			// Formulas name the column as the part does, or as it is typed.
			cr.renames[strings.ToLower(stored)], cr.renames[strings.ToLower(old)] = want, want
			if was, ok := typed[i]; ok {
				cr.renames[strings.ToLower(was)], cr.renames[strings.ToLower(encodeColumnName(was))] = want, want
			}
			cr.pairs = append([]string{fmt.Sprintf("%q → %q", old, names[i])}, cr.pairs...)
		}
		newTag := string(tag[:sub[4]]) + attrEscape(want) + string(tag[sub[5]:])
		out = append(out[:cols[i][0]], append([]byte(newTag), out[cols[i][1]:]...)...)
	}
	if len(cr.renames) > 0 {
		e.patches.columnRenames = append(e.patches.columnRenames, cr)
	}
	return out, nil
}

// headerText is the text Excel keeps of one typed into a table's header: a
// control character becomes U+FFFD there (in another cell it stays).
func headerText(s string) string {
	return strings.Map(func(r rune) rune {
		if r < 0x20 && r != '\t' && r != '\n' && r != '\r' {
			return '\uFFFD'
		}
		return r
	}, s)
}

// namedSo tells whether a table column (its tag) had a name when opened: a
// file's own stay as they are, control characters too, as Excel opens them.
func namedSo(tag []byte, name string) bool {
	m := nameAttr.FindSubmatch(tag)
	return m != nil && grid.UnescapedText(html.UnescapeString(string(m[2]))) == name
}

// encodeColumnName writes a table column's name the way Excel stores it:
// line breaks, tabs and control characters, and what would read as one of
// those escaped, as _xHHHH_.
func encodeColumnName(s string) string {
	return grid.EscapeChars(s, "_x%04x_", func(r rune) bool { return r < 0x20 || r == 0xFFFE || r == 0xFFFF })
}

func xmlEscape(s string) []byte {
	var b bytes.Buffer
	xml.EscapeText(&b, []byte(s))
	return b.Bytes()
}

func attrEscape(s string) string {
	return strings.NewReplacer("&", "&amp;", "<", "&lt;", ">", "&gt;", `"`, "&quot;").Replace(s)
}

// TableRanges is where the Excel tables of a workbook stand, by name in
// lower case.
func TableRanges(data []byte) (map[string]string, error) {
	p, _, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	out := map[string]string{}
	for name := range p.files {
		if !strings.HasPrefix(name, "xl/tables/") || !strings.HasSuffix(name, ".xml") {
			continue
		}
		b, err := p.read(name)
		if err != nil {
			return nil, err
		}
		if el := tableRoot.Find(b); el != nil {
			n, r := displayAttr.FindSubmatch(el), refAttr.FindSubmatch(el)
			if n != nil && r != nil {
				out[strings.ToLower(html.UnescapeString(string(n[1])))] = string(r[2])
			}
		}
	}
	return out, nil
}
