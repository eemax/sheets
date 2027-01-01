package xlsx

import (
	"errors"
	"fmt"
	"html"
	"maps"
	"reflect"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// Columns of an Excel table added and removed, as Excel does it from the
// table's own menu: only the cells in the table's rows move sideways, the
// table's and what stands beside it, and what lies above or below stays.
// References wholly within those rows follow; the table's part gains or
// loses the column. What cannot be moved right is refused before anything
// is touched (checkShift).
//
// Whole sheet columns inserted or deleted through a table change its
// columns too (tableLines).

// TableColumn is what adding or removing a table column did.
type TableColumn struct {
	Table  string // the table, and its range now
	Range  string
	Column string // the column's cells: now, or before it went
	Filled int    // rows given the formula
	Like   string // the column whose look it took, "" for none, and its
	Code   string // number format
	Bare   bool   // it has no look, where the column after it has one
	Moved  string // the cells beside the table that moved, "" for none
}

// tableNamed finds a table by its name, or by its sheet's when that holds
// one table.
func (e *Editor) tableNamed(name string) (tableNow, int, error) {
	var names []string
	var on []int
	var all []tableNow
	for i, t := range e.patches.tables {
		tn, ok := t.now(e.patches.rangeRewrites)
		all = append(all, tn)
		if !ok {
			continue
		}
		if strings.EqualFold(tn.name, name) {
			return tn, i, nil
		}
		if strings.EqualFold(tn.sheet, name) {
			on = append(on, i)
		}
		names = append(names, tn.name)
	}
	switch {
	case len(on) == 1:
		return all[on[0]], on[0], nil
	case len(on) > 1:
		return tableNow{}, 0, fmt.Errorf("sheet %s holds %d Excel tables; name the table", grid.QuoteSheet(name), len(on))
	case len(names) == 0:
		return tableNow{}, 0, fmt.Errorf("%q is not an Excel table: the workbook has none (for a plain range, insert or delete the sheet's column: Sheet!C)", name)
	}
	return tableNow{}, 0, fmt.Errorf("%q is not an Excel table (tables: %s; for a plain range, insert or delete the sheet's column: Sheet!C)", name, strings.Join(names, ", "))
}

func (t tableNow) column(name string) int {
	for i, c := range t.columns {
		if strings.EqualFold(c, strings.TrimSpace(name)) {
			return i
		}
	}
	return -1
}

var (
	oddTable    = regexp.MustCompile(`\s(?:tableType="(?:queryTable|xml)"|queryTableFieldId=|connectionId=)|<xmlColumnPr\b`)
	tableColID  = regexp.MustCompile(`\sid="(\d+)"`)
	tableCols   = regexp.MustCompile(`(<tableColumns\b[^>]*?\scount=")\d+(")`)
	filterCol   = regexp.MustCompile(`(?s)<filterColumn\b[^>]*/>|<filterColumn\b[^>]*>.*?</filterColumn>`)
	filterColID = regexp.MustCompile(`(\scolId=")(\d+)(")`)
	sortByEl    = element("sortCondition")
	sortStateEl = regexp.MustCompile(`(?s)<sortState\b[^>]*/>|<sortState\b[^>]*>.*?</sortState>`)
)

// checkTable refuses to change the columns of a table whose part sheets
// does not know well enough.
func checkTable(t tableNow) error {
	if oddTable.Match(t.xml) {
		return fmt.Errorf("Excel table %s is filled from a query or an XML map, whose fields its columns match; change its columns in Excel", t)
	}
	if n := len(tableColumnElem.FindAllIndex(t.xml, -1)); n != t.ref.Cols() || len(t.columns) != n {
		return fmt.Errorf("Excel table %s lists %d columns over %d; sheets cannot tell them apart", t, n, t.ref.Cols())
	}
	return nil
}

// AddTableColumn adds a column to an Excel table: before one of its columns
// (at the end, for ""), with a header and, if given, a formula filled down.
func (e *Editor) AddTableColumn(table, name, before, text string) (TableColumn, error) {
	t, i, err := e.tableNamed(table)
	if err != nil {
		return TableColumn{}, err
	}
	name = strings.TrimSpace(name)
	at := len(t.columns)
	text = strings.TrimPrefix(strings.TrimSpace(text), "=")
	switch {
	case t.headers == 0:
		return TableColumn{}, fmt.Errorf("Excel table %s shows no header row; sheets cannot name a new column in it", t)
	case name == "":
		return TableColumn{}, errors.New("a table column needs a name, like 'Sales[Net]'")
	case len([]rune(name)) > 255:
		return TableColumn{}, errors.New("a table column's name has at most 255 characters")
	case t.column(name) >= 0:
		return TableColumn{}, fmt.Errorf("Excel table %s already has a column %q", t, t.columns[t.column(name)])
	}
	if before != "" {
		if at = t.column(before); at < 0 {
			return TableColumn{}, fmt.Errorf("Excel table %s has no column %q (columns: %s)", t, before, strings.Join(t.columns, ", "))
		}
	}
	if text != "" {
		if err := formula.Check(text); err != nil {
			return TableColumn{}, fmt.Errorf("=%s is not a valid formula: %v", text, err)
		}
		if err := formula.Enterable(text); err != nil {
			return TableColumn{}, formula.Explain(text, err)
		}
		stored := formula.ToFile(text)
		if engine.Spills(formula.TableShapes(stored)) || formula.Spills(stored) {
			return TableColumn{}, fmt.Errorf("=%s gives an array, which cannot spill inside an Excel table; use a formula with one result per row", text)
		}
		var tables, was []formula.Table
		for _, o := range e.allTables() {
			ft := o.formulaTable()
			was = append(was, ft)
			if o.name == t.name {
				ft.Columns = append(ft.Columns[:len(ft.Columns):len(ft.Columns)], name)
			}
			tables = append(tables, ft)
		}
		switch other, col := formula.Unknown(text, t.name, tables); {
		case col != "":
			return TableColumn{}, fmt.Errorf("=%s names a column %q that Excel table %s does not have (columns: %s)", text, col, other, strings.Join(columnsOf(was, other), ", "))
		case other != "":
			return TableColumn{}, fmt.Errorf("=%s names an Excel table %q that the workbook does not have", text, other)
		}
	}
	if err := checkTable(t); err != nil {
		return TableColumn{}, err
	}
	col := t.ref.C1 + at
	moved, err := e.checkShift(t, col, col, true)
	if err != nil {
		return TableColumn{}, err
	}
	if err := e.shiftCells(t, col, 1); err != nil {
		return TableColumn{}, err
	}
	// The table's part, then the column's cells: the look of the cells left
	// of it, in the table or not, as cells put in take; its total cell none.
	if err := e.rebase(i, at, 1, name); err != nil {
		return TableColumn{}, err
	}
	t.ref.C2++
	x := e.xfsNow()
	last := t.ref.R2 - t.totals
	looked, plain := false, true
	for r := t.ref.R1; r <= last; r++ {
		id := 0
		if col > 1 {
			if id, err = e.styleAt(t.sheet, r, col-1); err != nil {
				return TableColumn{}, err
			}
		}
		if col < grid.MaxCols {
			with, err := e.styleAt(t.sheet, r, col+1)
			if err != nil {
				return TableColumn{}, err
			}
			id = x.shave(id, with)
			plain = plain && (id != 0 || with == 0)
		}
		looked = looked || id != 0 && r > t.ref.R1
		cell := grid.CellName(r, col)
		if err := e.setCellStyle(t.sheet, cell, cell, id); err != nil {
			return TableColumn{}, err
		}
		if id == 0 {
			if err := e.setPlain(t.sheet, grid.Range{R1: r, C1: col, R2: r, C2: col}); err != nil {
				return TableColumn{}, err
			}
		}
	}
	if last < t.ref.R2 {
		if err := e.setPlain(t.sheet, grid.Range{R1: last + 1, C1: col, R2: t.ref.R2, C2: col}); err != nil {
			return TableColumn{}, err
		}
	}
	res := TableColumn{Table: t.name, Range: grid.FormatRef(t.sheet, t.ref), Moved: moved,
		Column: grid.FormatRef(t.sheet, grid.Range{R1: t.ref.R1, C1: col, R2: t.ref.R2, C2: col})}
	res.Bare = !looked && !plain
	if looked {
		if res.Like = "left of the table"; at > 0 {
			res.Like = t.columns[at-1]
		}
		id, _ := e.styleAt(t.sheet, last, col-1)
		res.Code = x.code(id)
	}
	if err := e.Set(t.sheet, t.ref.R1, col, input.Value{Kind: grid.Text, Text: name}); err != nil {
		return res, err
	}
	if text == "" {
		return res, nil
	}
	first := t.ref.R1 + t.headers
	calc := formula.FillRow(formula.QualifyTable(text, t.name), first)
	if err := e.calculated(i, at, calc); err != nil {
		return res, err
	}
	for r := first; r <= last; r++ {
		if err := e.Set(t.sheet, r, col, input.Value{Formula: formula.Shift(calc, r-first, 0), Entered: true}); err != nil {
			return res, err
		}
		res.Filled++
	}
	return res, nil
}

// DeleteTableColumn removes a column of an Excel table. References to it
// become #REF!, as in Excel.
func (e *Editor) DeleteTableColumn(table, name string) (TableColumn, error) {
	t, i, err := e.tableNamed(table)
	if err != nil {
		return TableColumn{}, err
	}
	at := t.column(name)
	switch {
	case at < 0:
		return TableColumn{}, fmt.Errorf("Excel table %s has no column %q (columns: %s)", t, name, strings.Join(t.columns, ", "))
	case len(t.columns) == 1:
		return TableColumn{}, fmt.Errorf("%q is the only column of Excel table %s; a table keeps at least one", name, t)
	}
	if err := checkTable(t); err != nil {
		return TableColumn{}, err
	}
	if err := e.rejudge(t.sheet, t.name, t.ref.C1+at, t.ref.C1+at, false); err != nil {
		return TableColumn{}, err
	}
	if err := e.checkSlicers(t, at, at); err != nil {
		return TableColumn{}, err
	}
	col := t.ref.C1 + at
	moved, err := e.checkShift(t, col, col, false)
	if err != nil {
		return TableColumn{}, err
	}
	res := TableColumn{Table: t.name, Column: grid.FormatRef(t.sheet, grid.Range{R1: t.ref.R1, C1: col, R2: t.ref.R2, C2: col}), Moved: moved}
	if err := e.rejudge(t.sheet, t.name, col, col, true); err != nil {
		return res, err
	}
	if err := e.dropColumnRefs(t, at, at); err != nil {
		return res, err
	}
	if err := e.shiftCells(t, col, -1); err != nil {
		return res, err
	}
	if err := e.rebase(i, at, -1, ""); err != nil {
		return res, err
	}
	t.ref.C2--
	res.Range = grid.FormatRef(t.sheet, t.ref)
	return res, nil
}

// checkFilter refuses to remove a column whose filter hides rows, or is
// set: its rows would stay hidden, with nothing to show them again.
func checkFilter(t tableNow, from, to int) error {
	for _, el := range filterCol.FindAll(t.xml, -1) {
		if g := filterColID.FindSubmatch(el); g != nil {
			if id, _ := strconv.Atoi(string(g[2])); id >= from && id <= to {
				return &CannotDo{fmt.Sprintf("Excel table %s is filtered by its column %q; clear that filter first", t, t.columns[id]), fmt.Sprintf("sheets filter <file> %s --clear", t.name)}
			}
		}
	}
	return nil
}

// checkShift refuses a sideways move of the cells of a table's rows from
// column from on (or, deleting, of what follows column to) that sheets
// cannot make as Excel would, before anything is changed. It returns the
// cells beside the table that move ("" for none).
func (e *Editor) checkShift(t tableNow, from, to int, insert bool) (string, error) {
	area := grid.Range{R1: t.ref.R1, C1: from, R2: t.ref.R2, C2: grid.MaxCols}
	what := map[bool]string{true: "adding a column to", false: "removing a column of"}[insert]
	refuse := func(why string, args ...any) error {
		return fmt.Errorf("%s Excel table %s moves the cells right of it in rows %d:%d, and %s; nothing was changed", what, t, t.ref.R1, t.ref.R2, fmt.Sprintf(why, args...))
	}
	for _, o := range e.tablesOn(t.sheet) {
		if o.name != t.name && !o.ref.Intersect(area).Empty() {
			return "", refuse("they reach into Excel table %s", o)
		}
	}
	if err := e.checkPivot(t.sheet, area); err != nil {
		return "", err
	}
	ms, err := e.f.GetMergeCells(t.sheet)
	if err != nil {
		return "", err
	}
	for _, m := range ms {
		if r, err := grid.ParseRange(m.GetStartAxis() + ":" + m.GetEndAxis()); err == nil && !r.Intersect(area).Empty() {
			return "", refuse("%s is merged (unmerge it first: sheets style <file> %s unmerge)", r, cliRange(t.sheet, r))
		}
	}
	for _, r := range e.arraysOn(t.sheet) {
		if !r.Intersect(area).Empty() {
			return "", refuse("%s holds an array formula (entered with Ctrl+Shift+Enter)", r)
		}
	}
	if r, ok := e.whatIfIn(t.sheet, area); ok {
		return "", refuse("%s is a what-if data table", r)
	}
	spills := e.spillsOn(t.sheet)
	for _, a := range inOrder(spills) {
		r := spills[a]
		if !r.Intersect(area).Empty() {
			return "", refuse("the dynamic array formula in %s fills %s", grid.CellName(a[0], a[1]), r)
		}
	}
	// Arrays entered in this session: excelize knows them.
	for k, on := range e.patches.dynamic[t.sheet] {
		if r, c, ok := grid.ParseCell(k); ok && on && area.Contains(r, c) {
			return "", refuse("%s holds a dynamic array formula", k)
		}
	}
	ext := e.used(t.sheet)
	if lay := e.layouts[t.sheet]; lay != nil {
		for _, c := range lay.styledCells() {
			ext.C2 = max(ext.C2, c.C2)
		}
	}
	if insert && ext.C2 >= grid.MaxCols {
		return "", refuse("they reach the sheet's last column")
	}
	if s := e.wb.Sheet(t.sheet); s != nil && s.Filter.R1 > 0 && !e.patches.noFilter[t.sheet] && !s.Filter.Intersect(area).Empty() {
		return "", refuse("the sheet's filter is over %s", s.Filter)
	}
	// Rules over cells that move and cells that stay are split, which is
	// right only when nothing they say depends on where a cell stands.
	crosses := func(sqref string) (grid.Range, bool) {
		for _, r := range sqrefRanges(sqref) {
			if !r.Intersect(area).Empty() && (r.R1 < area.R1 || r.R2 > area.R2) {
				return r, true
			}
		}
		return grid.Range{}, false
	}
	why := "%s over %s covers cells above or below the table too, and its formula reads cells by their address: it cannot hold for both"
	if sec := e.patches.conds[t.sheet]; sec != nil {
		sec.each(func(el []byte) []byte {
			withSqref(el, func(sq string) string {
				if r, ok := crosses(sq); ok && err == nil && refersTo(el) {
					err = refuse(why, "a conditional format", r)
				}
				return sq
			})
			return el
		})
	}
	for _, rec := range e.Records() {
		if rec.Kind == "cond" && strings.EqualFold(rec.Sheet, t.sheet) && err == nil {
			if r, ok := crosses(sqrefOfRanges(rec.Areas)); ok {
				err = refuse("a conditional format over %s, which sheets keeps through fmt, covers cells above or below the table too (remove it with sheets cond --clear, and add it again after)", r)
			}
		}
	}
	dvs, dverr := e.f.beside().GetDataValidations(t.sheet)
	if dverr != nil {
		return "", dverr
	}
	for _, dv := range dvs {
		if r, ok := crosses(dv.Sqref); ok && err == nil && (formula.HasRelativeRefs(unescapeXML(dv.Formula1)) || formula.HasRelativeRefs(unescapeXML(dv.Formula2))) {
			err = refuse(why, "a validation", r)
		}
	}
	if err != nil {
		return "", err
	}
	if b, rerr := e.sheetPart(t.sheet); rerr == nil {
		for _, el := range x14DvEl.FindAll(b, -1) {
			withSqref(el, func(sq string) string {
				if r, ok := crosses(sq); ok && err == nil {
					err = refuse(why, "a validation", r)
				}
				return sq
			})
		}
	}
	beside := ""
	if s, r := t.ref.C2+1, (grid.Range{R1: t.ref.R1, C1: t.ref.C2 + 1, R2: t.ref.R2, C2: ext.C2}); s <= ext.C2 {
		for row := r.R1; row <= r.R2 && beside == ""; row++ {
			for col := r.C1; col <= r.C2; col++ {
				if e.contentNow(t.sheet, row, col) {
					beside = grid.FormatRef(t.sheet, r)
					break
				}
			}
		}
	}
	return beside, err
}

// sheetPart is a sheet's part as opened.
func (e *Editor) sheetPart(sheet string) ([]byte, error) {
	if e.data == nil {
		return nil, errors.New("a new file")
	}
	s, _, _, ok := e.then(sheet, 1, 1)
	if !ok {
		if s = e.wb.Sheet(sheet); s == nil {
			return nil, errors.New("a new sheet")
		}
	}
	p, parts, err := openPkg(e.data)
	if err != nil {
		return nil, err
	}
	return p.read(parts[s.Name])
}

// refersTo tells whether a rule's formulas read cells relative to its own.
func refersTo(el []byte) bool {
	found := false
	ruleFormulas(el, func(f string) string {
		found = found || formula.HasRelativeRefs(f)
		return f
	})
	return found
}

// shiftCells moves the cells of a table's rows from column at on one
// column right (n 1), or takes column at out and moves what follows left
// (n -1), with all that refers to them.
func (e *Editor) shiftCells(t tableNow, at, n int) error {
	r1, r2 := t.ref.R1, t.ref.R2
	rewrite := func(f, home string) string { return formula.InsertCells(f, home, t.sheet, r1, r2, at, 1) }
	if n < 0 {
		rewrite = func(f, home string) string { return formula.DeleteCells(f, home, t.sheet, r1, r2, at, at) }
	}
	// Rules reaching over the table's rows first part into what moves and
	// what stays.
	split := func(sq string) string {
		var out []string
		for _, part := range strings.Fields(sq) {
			r, err := grid.ParseRange(strings.ReplaceAll(part, "$", ""))
			if err != nil || r.C2 < at || r.R2 < r1 || r.R1 > r2 || r.R1 >= r1 && r.R2 <= r2 {
				out = append(out, part)
				continue
			}
			if r.R1 < r1 {
				out = append(out, grid.Range{R1: r.R1, C1: r.C1, R2: r1 - 1, C2: r.C2}.String())
			}
			out = append(out, grid.Range{R1: max(r.R1, r1), C1: r.C1, R2: min(r.R2, r2), C2: r.C2}.String())
			if r.R2 > r2 {
				out = append(out, grid.Range{R1: r2 + 1, C1: r.C1, R2: r.R2, C2: r.C2}.String())
			}
		}
		return strings.Join(out, " ")
	}
	if err := e.splitRules(t.sheet, split); err != nil {
		return err
	}
	var ins *lineInsert
	if n > 0 {
		ins = &lineInsert{cols: true, at: at, n: 1, r1: r1, r2: r2}
	}
	err := e.relines(t.sheet, true, false, ins, rewrite,
		func(rg grid.Range) bool {
			if rg.R1 > r2 || rg.R2 < r1 {
				return false
			}
			if rg.R1 < r1 || rg.R2 > r2 {
				// It stays, and cells it reads come or go.
				return rg.C2 >= at
			}
			return rg.C1 < at && at <= rg.C2 || n < 0 && rg.C1 <= at && at <= rg.C2
		},
		func(r, c int) (int, int, bool) {
			switch {
			case r < r1 || r > r2 || c < at:
			case n > 0:
				c++
			case c == at:
				return 0, 0, false
			default:
				c--
			}
			return r, c, true
		},
		func() error { return e.slide(t.sheet, r1, r2, at, n) })
	if err != nil {
		return err
	}
	e.shiftExtent(t.sheet, func(r grid.Range) grid.Range {
		if n > 0 {
			r.C2++
		}
		return r
	})
	e.recordOp(LineOp{Sheet: t.sheet, Cols: true, At: at, N: n, R1: r1, R2: r2})
	return nil
}

// slide moves the cells themselves, whole (value, type, style, rich text),
// and the links on them. excelize moves whole columns only, and reading and
// writing cells through its functions would lose what they do not show, so
// it is done on the sheet as excelize holds it: File.Sheet, exported, whose
// type is not.
func (e *Editor) slide(sheet string, r1, r2, at, n int) error {
	ws, err := e.worksheet(sheet)
	if err != nil {
		return err
	}
	columns, wide := columnStyles(ws)
	rows := e.f.sheetData(ws).FieldByName("Row")
	if len(columns) > 0 && rows.Len() < r2 {
		// Rows that hold nothing have looks to move too: excelize makes them.
		if err := e.f.SetRowVisible(sheet, r2, true); err != nil {
			return err
		}
	}
	for i := 0; i < rows.Len(); i++ {
		row := rows.Index(i)
		r := int(row.FieldByName("R").Int())
		if r < r1 || r > r2 {
			continue
		}
		cells := row.FieldByName("C")
		out := reflect.MakeSlice(cells.Type(), 0, cells.Len()+1)
		for j := 0; j < cells.Len(); j++ {
			c := reflect.New(cells.Type().Elem()).Elem()
			c.Set(cells.Index(j))
			_, col, ok := grid.ParseCell(c.FieldByName("R").String())
			if !ok {
				return fmt.Errorf("a cell of row %d of sheet %s has no place", r, grid.QuoteSheet(sheet))
			}
			if n < 0 && col == at {
				continue
			}
			if col >= at {
				if n > 0 && col == at {
					blank := reflect.New(cells.Type().Elem()).Elem()
					blank.FieldByName("R").SetString(grid.CellName(r, at))
					out = reflect.Append(out, blank)
				}
				c.FieldByName("R").SetString(grid.CellName(r, col+n))
			}
			out = reflect.Append(out, c)
		}
		// A cell takes its look along where the column it comes to has one
		// of its own, and so does a place without a cell.
		if len(columns) > 0 {
			whole := int(row.FieldByName("S").Int())
			look := func(col int) int {
				if whole != 0 {
					return whole
				}
				return columns[col]
			}
			there, end := map[int]reflect.Value{}, wide+1
			for j := 0; j < out.Len(); j++ {
				_, col, _ := grid.ParseCell(out.Index(j).FieldByName("R").String())
				there[col], end = out.Index(j), max(end, col)
			}
			first := max(at, at+n)
			for col := first; col <= min(end, grid.MaxCols); col++ {
				id, own := look(col-n), look(col)
				c, ok := there[col]
				// (Without a style it is excelize's filling, not a cell of
				// the file: see markPlain.)
				if ok && c.FieldByName("S").Int() != 0 || id == own {
					continue
				}
				if id == 0 {
					id = e.xfsNow().plain()
				}
				if !ok {
					c = reflect.New(cells.Type().Elem()).Elem()
					c.FieldByName("R").SetString(grid.CellName(r, col))
				}
				c.FieldByName("S").SetInt(int64(id))
				if !ok {
					there[col] = c
				}
			}
			sorted := reflect.MakeSlice(cells.Type(), 0, len(there))
			for _, col := range slices.Sorted(maps.Keys(there)) {
				// excelize finds a cell by its place in the row: no gaps.
				for gap := sorted.Len() + 1; gap < col; gap++ {
					blank := reflect.New(cells.Type().Elem()).Elem()
					blank.FieldByName("R").SetString(grid.CellName(r, gap))
					sorted = reflect.Append(sorted, blank)
				}
				sorted = reflect.Append(sorted, there[col])
			}
			out = sorted
		}
		cells.Set(out)
	}
	links := ws.FieldByName("Hyperlinks")
	if links.IsNil() {
		return nil
	}
	list := links.Elem().FieldByName("Hyperlink")
	kept := reflect.MakeSlice(list.Type(), 0, list.Len())
	for i := 0; i < list.Len(); i++ {
		ref := list.Index(i).FieldByName("Ref")
		text := formula.InsertCells(ref.String(), sheet, sheet, r1, r2, at, 1)
		if n < 0 {
			text = formula.DeleteCells(ref.String(), sheet, sheet, r1, r2, at, at)
		}
		if strings.Contains(text, "#REF!") {
			continue
		}
		ref.SetString(text)
		kept = reflect.Append(kept, list.Index(i))
	}
	list.Set(kept)
	if kept.Len() == 0 {
		links.Set(reflect.Zero(links.Type()))
	}
	return nil
}

// columnStyles are the styles of a sheet's columns that have one, and the
// last column where they change.
func columnStyles(ws reflect.Value) (map[int]int, int) {
	out, last := map[int]int{}, 0
	cols := ws.FieldByName("Cols")
	if cols.IsNil() {
		return out, 0
	}
	list := cols.Elem().FieldByName("Col")
	for i := 0; i < list.Len(); i++ {
		c := list.Index(i)
		lo, hi, id := int(c.FieldByName("Min").Int()), int(c.FieldByName("Max").Int()), int(c.FieldByName("Style").Int())
		if id == 0 {
			continue
		}
		for col := lo; col <= hi; col++ {
			out[col] = id
		}
		if last = max(last, hi); hi == grid.MaxCols {
			last = lo
		}
	}
	return out, last
}

// worksheet is a sheet as excelize holds it: found by a dimension set on it
// for the while.
func (e *Editor) worksheet(sheet string) (reflect.Value, error) {
	_, ws, err := e.worksheetPart(sheet)
	return ws, err
}

// worksheetPart is worksheet, with the name of its part.
func (e *Editor) worksheetPart(sheet string) (string, reflect.Value, error) {
	return worksheetIn(e.f.beside(), sheet)
}

func worksheetIn(f *excelize.File, sheet string) (string, reflect.Value, error) {
	was, err := f.GetSheetDimension(sheet)
	if err != nil {
		return "", reflect.Value{}, err
	}
	const mark = "XFC1048575:XFD1048576"
	if err := f.SetSheetDimension(sheet, mark); err != nil {
		return "", reflect.Value{}, err
	}
	var found reflect.Value
	part := ""
	f.Sheet.Range(func(k, v any) bool {
		p := reflect.ValueOf(v)
		if p.Kind() != reflect.Pointer || p.Elem().Kind() != reflect.Struct {
			return true
		}
		if d := p.Elem().FieldByName("Dimension"); d.IsValid() && !d.IsNil() && d.Elem().FieldByName("Ref").String() == mark {
			found, part = p.Elem(), k.(string)
			return false
		}
		return true
	})
	if err := f.SetSheetDimension(sheet, was); err != nil {
		return "", reflect.Value{}, err
	}
	if !found.IsValid() || !found.FieldByName("SheetData").IsValid() || !found.FieldByName("Hyperlinks").IsValid() {
		return "", reflect.Value{}, fmt.Errorf("internal error: sheet %s is not held as expected", grid.QuoteSheet(sheet))
	}
	return part, found, nil
}

// dropColumnRefs turns the references by name to a table's columns
// from..to into #REF!, everywhere formulas are.
func (e *Editor) dropColumnRefs(t tableNow, from, to int) error {
	gone := map[string]bool{}
	for i := from; i <= to; i++ {
		// Formulas name the column as it is typed, or as the part does.
		gone[strings.ToLower(t.columns[i])], gone[strings.ToLower(encodeColumnName(t.columns[i]))] = true, true
	}
	drop := func(f string, inside bool) string { return formula.DropTableColumns(f, t.name, inside, gone) }
	all, err := e.formulasNow()
	if err != nil {
		return err
	}
	// Once a name says #REF!, rereadTables can no longer see the
	// column it read. Reach its readers now, before the lines move.
	lost := map[string]bool{}
	for _, n := range e.namesList() {
		if text := drop(n.text, false); text != n.text {
			lost[strings.ToLower(n.name)] = true
			e.f.beside().WorkBook.DefinedNames.DefinedName[n.at].Data = text
		}
	}
	var named func(string) bool
	if len(lost) > 0 {
		named = tableReaders(lost, e.wb.Names)
		defer e.namesChanged()
	}
	for _, f := range all {
		inside := strings.EqualFold(f.sheet, t.sheet) && t.ref.Contains(f.row, f.col)
		if text := drop(f.text, inside); text != f.text {
			if err := e.rewriteFormula(f.sheet, f.row, f.col, text); err != nil {
				return err
			}
			e.touch(f.sheet, f.row, f.col)
			if e.regrown == nil {
				e.regrown = map[cellKey]bool{}
			}
			e.regrown[keyOf(f.sheet, f.row, f.col)] = true
		} else if named != nil && slices.ContainsFunc(formula.DepsOf(f.text).Names, named) {
			e.mustRecompute(f.sheet, f.row, f.col)
		}
	}
	for i := range e.patches.tables {
		p := &e.patches.tables[i]
		p.xml = tableFormula.ReplaceAllFunc(p.xml, func(m []byte) []byte {
			g := tableFormula.FindSubmatch(m)
			text := html.UnescapeString(string(g[2]))
			out := drop(text, strings.EqualFold(p.name, t.name))
			if out == text {
				return m
			}
			return append(append(append([]byte{}, g[1]...), xmlEscape(out)...), g[3]...)
		})
	}
	return nil
}

// rebase makes a table's part what it is now, with n columns added (or,
// n < 0, removed) at index at of its columns: later edits go on from it.
// The cells have moved already.
func (e *Editor) rebase(i, at, n int, name string) error {
	t := &e.patches.tables[i]
	data := *t
	if b, ok := tablePartNow(data, e.patches.rangeRewrites); ok {
		t.xml = b
	}
	tn, ok := data.now(e.patches.rangeRewrites)
	if !ok {
		return fmt.Errorf("internal error: Excel table %s lost its place", t.name)
	}
	cols := len(tn.columns) + n
	lead := 0 // columns put before its first one moved it: it takes them in
	if n > 0 && at == 0 {
		lead = n
	}
	grow := tn.ref.C1 - lead + cols - 1 - tn.ref.C2 // a column at its end is not in its range yet
	t.sheet, t.ref, t.totals, t.from = tn.sheet, tn.ref, tn.totals, len(e.patches.rangeRewrites)
	if grow != 0 || lead != 0 {
		end := t.ref.C2
		t.ref.C1, t.ref.C2 = t.ref.C1-lead, t.ref.C2+grow
		t.xml = refAttr.ReplaceAllFunc(t.xml, func(m []byte) []byte {
			g := refAttr.FindSubmatch(m)
			r, err := grid.ParseRange(string(g[2]))
			if err != nil || r.C2 != end || r.C1 != tn.ref.C1 {
				return m
			}
			r.C1, r.C2 = r.C1-lead, r.C2+grow
			return []byte(string(g[1]) + r.String() + string(g[3]))
		})
	}
	els := tableColumnElem.FindAllIndex(t.xml, -1)
	b := t.xml
	if n > 0 {
		id := 0
		for _, el := range els {
			if g := tableColID.FindSubmatch(b[el[0]:el[1]]); g != nil {
				v, _ := strconv.Atoi(string(g[1]))
				id = max(id, v)
			}
		}
		var add string
		for k := 0; k < n; k++ {
			add += fmt.Sprintf(`<tableColumn id="%d" name="%s"/>`, id+k+1, attrEscape(encodeColumnName(name)))
		}
		pos := els[len(els)-1][1]
		if at < len(els) {
			pos = els[at][0]
		}
		b = append(append(append([]byte{}, b[:pos]...), add...), b[pos:]...)
	} else {
		b = append(append([]byte{}, b[:els[at][0]]...), b[els[at-n-1][1]:]...)
	}
	b = tableCols.ReplaceAll(b, []byte("${1}"+strconv.Itoa(cols)+"${2}"))
	b = filterCol.ReplaceAllFunc(b, func(el []byte) []byte {
		g := filterColID.FindSubmatch(el)
		if g == nil {
			return el
		}
		id, _ := strconv.Atoi(string(g[2]))
		switch {
		case n < 0 && id >= at && id < at-n:
			return nil
		case id >= at:
			id += n
		}
		return filterColID.ReplaceAll(el, []byte("${1}"+strconv.Itoa(id)+"${3}"))
	})
	t.xml = b
	return nil
}

// syncTables gives excelize the tables' parts as they are now: it writes
// headers where its own copy says they are.
func (e *Editor) syncTables() {
	for _, t := range e.patches.tables {
		if _, held := e.f.beside().Pkg.Load(t.part); !held {
			continue
		}
		if b, ok := tablePartNow(t, e.patches.rangeRewrites); ok {
			e.f.beside().Pkg.Store(t.part, b)
		} else {
			e.f.beside().Pkg.Store(t.part, t.xml)
		}
	}
}

// withoutTables runs an edit of columns with the sheet's Excel tables out of
// excelize's sight: it writes headers of its own (Column1), beside the table
// when its first column goes, where sheets keeps the tables itself.
func (e *Editor) withoutTables(sheet string, op func() error) error {
	ws, err := e.worksheet(sheet)
	if err != nil {
		return err
	}
	parts := ws.FieldByName("TableParts")
	if parts.IsNil() {
		return op()
	}
	was := reflect.ValueOf(parts.Interface())
	parts.SetZero()
	defer parts.Set(was)
	return op()
}

// calculated makes a table column a calculated one.
func (e *Editor) calculated(i, at int, text string) error {
	t := &e.patches.tables[i]
	els := tableColumnElem.FindAllIndex(t.xml, -1)
	if at >= len(els) {
		return fmt.Errorf("internal error: Excel table %s has no column %d", t.name, at+1)
	}
	el := string(t.xml[els[at][0]:els[at][1]])
	el = setCalculated(el, text)
	t.xml = append(append(append([]byte{}, t.xml[:els[at][0]]...), el...), t.xml[els[at][1]:]...)
	return nil
}

// tableLines changes the columns of the tables that whole sheet columns
// were inserted into (n > 0 before column at) or deleted from (n < 0, from
// at on), once the cells have moved. were are the tables before.
func (e *Editor) tableLines(sheet string, at, n int, were map[int]tableNow) error {
	for _, i := range slices.Sorted(maps.Keys(were)) {
		t := were[i]
		first, count := at-t.ref.C1, n
		if n < 0 {
			lo, hi := max(at, t.ref.C1), min(at-n-1, t.ref.C2)
			first, count = lo-t.ref.C1, -(hi - lo + 1)
		}
		if err := e.rebase(i, first, count, ""); err != nil {
			return err
		}
	}
	return nil
}

// tablesAcross are the tables on a sheet that columns from..to go through
// (inserted before from; or deleted), checked: their columns can change.
func (e *Editor) tablesAcross(sheet string, from, to int, insert bool) (map[int]tableNow, error) {
	out := map[int]tableNow{}
	for i, src := range e.patches.tables {
		t, ok := src.now(e.patches.rangeRewrites)
		if !ok || !strings.EqualFold(t.sheet, sheet) {
			continue
		}
		if insert && (from <= t.ref.C1 || from > t.ref.C2) || !insert && (from > t.ref.C2 || to < t.ref.C1) {
			continue
		}
		if err := checkTable(t); err != nil {
			return nil, err
		}
		if !insert {
			if from <= t.ref.C1 && to >= t.ref.C2 {
				return nil, fmt.Errorf("columns %s:%s are all the columns of Excel table %s; a table keeps at least one", grid.ColName(from), grid.ColName(to), t)
			}
			if err := e.rejudge(t.sheet, t.name, from, to, false); err != nil {
				return nil, err
			}
			if err := e.checkSlicers(t, max(from, t.ref.C1)-t.ref.C1, min(to, t.ref.C2)-t.ref.C1); err != nil {
				return nil, err
			}
		} else if t.headers == 0 {
			return nil, fmt.Errorf("Excel table %s shows no header row; sheets cannot name a new column in it", t)
		}
		out[i] = t
	}
	return out, nil
}

// growBeside lets the Excel tables of a sheet take in the headers typed
// right of them, with the cells below.
func (e *Editor) growBeside(sheet string) error {
	for i, src := range e.patches.tables {
		t, ok := src.now(e.patches.rangeRewrites)
		if !ok || !strings.EqualFold(t.sheet, sheet) || checkTable(t) != nil {
			continue
		}
		n := typedBeside(e, sheet, t)
		for _, o := range e.tablesOn(sheet) {
			if o.name != t.name && !o.ref.Intersect(grid.Range{R1: t.ref.R1, C1: t.ref.C2 + 1, R2: t.ref.R2, C2: t.ref.C2 + n}).Empty() {
				n = 0
			}
		}
		if n == 0 {
			continue
		}
		if err := e.checkPivot(sheet, grid.Range{R1: t.ref.R1, C1: t.ref.C2 + 1, R2: t.ref.R2, C2: t.ref.C2 + n}); err != nil {
			return err
		}
		if err := e.rebase(i, len(t.columns), n, ""); err != nil {
			return err
		}
		e.touchHanded(sheet, grid.Range{R1: t.ref.R1, C1: t.ref.C2 + 1, R2: t.ref.R2, C2: t.ref.C2 + n})
		t.ref.C2 += n
		e.note(fmt.Sprintf("Excel table %s took in the %s right of it, as in Excel: it is now %s", t.name, map[bool]string{true: "column", false: countOf(n, "column")}[n == 1], t.ref))
	}
	return nil
}

func columnsOf(ts []formula.Table, name string) []string {
	for _, t := range ts {
		if t.Name == name {
			return t.Columns
		}
	}
	return nil
}
