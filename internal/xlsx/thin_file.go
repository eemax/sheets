package xlsx

import (
	"cmp"
	"fmt"
	"reflect"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
	"github.com/xuri/excelize/v2"
)

// sheetFile is the workbook as the full editor works on it: excelize's, with every
// call the editor makes written out here, none let through unseen.
//
// Of a workbook a program holds, the rows are left out of what excelize is given: they
// are most of the file, and reading and writing them most of what a small act takes.
// They are in memory as the program sees them, so the calls about cells and rows are
// answered from there (thinRows), as excelize would have. What cannot be answered from
// there has the command done the full way (thinRows.whole).
//
// So a method here is one of two kinds. Those about cells and rows ask x.rows first.
// The others have nothing to do with them, and beside gives excelize's file for more
// of that kind: TestThinCalls knows which.
type sheetFile struct {
	notes map[string]*noteIndex
	f     *excelize.File
	rows  *thinRows // nil: excelize has them

	aside  *excelize.File // see shown
	styles map[int]int    // its styles, by the file's
	texts  map[shownAs]string
}

func plainFile(f *excelize.File) *sheetFile { return &sheetFile{f: f} }

// asFile is plainFile of what opening gave.
func asFile(f *excelize.File, err error) (*sheetFile, error) {
	if err != nil {
		return nil, err
	}
	return plainFile(f), nil
}

// beside is excelize's file for what is no cell and no row: styles, names, drawings.
func (x *sheetFile) beside() *excelize.File { return x.f }

// whole is excelize's file, rows and all.
func (x *sheetFile) whole(why string) *excelize.File {
	x.rows.whole(why)
	return x.f
}

// on is the sheet whose rows are left out; nil where excelize has them.
func (x *sheetFile) on(sheet string) *thinSheet {
	if x.rows == nil {
		return nil
	}
	s := x.rows.sheet(sheet)
	if s != nil && !s.loaded { // it would read it to answer, and write it anew
		s.loaded = true
		_, _ = x.f.GetSheetProps(sheet)
	}
	return s
}

// at is on, with the place of a cell: where values are asked for or put, that of the
// first of the merged cells it lies in, as excelize takes it.
func (x *sheetFile) at(sheet, cell string, merged bool) (s *thinSheet, row, col int, err error) {
	if s = x.on(sheet); s == nil {
		return nil, 0, 0, nil
	}
	row, col, ok := grid.ParseCell(cell)
	if !ok {
		return nil, 0, 0, fmt.Errorf("%q is no cell", cell)
	}
	if merged {
		row, col = s.first(x, row, col)
	}
	return s, row, col, nil
}

// Cells.

func (x *sheetFile) GetCellStyle(sheet, cell string) (int, error) {
	s, row, col, err := x.at(sheet, cell, false)
	if s == nil {
		if err == nil {
			return x.f.GetCellStyle(sheet, cell)
		}
		return 0, err
	}
	return s.styleOf(x, row, col)
}

// styleAt and styleOver are GetCellStyle and SetCellStyle by the numbers of rows and
// columns: a whole column asks for its cells one by one.
func (x *sheetFile) styleAt(sheet string, row, col int) (int, error) {
	if s := x.on(sheet); s != nil {
		return s.styleOf(x, row, col)
	}
	return x.f.GetCellStyle(sheet, grid.CellName(row, col))
}

func (x *sheetFile) styleOver(sheet string, r grid.Range, id int) error {
	if s := x.on(sheet); s != nil {
		if err := x.isStyle(id); err != nil {
			return err
		}
		s.style(r, int32(id))
		return nil
	}
	return x.f.SetCellStyle(sheet, grid.CellName(r.R1, r.C1), grid.CellName(r.R2, r.C2), id)
}

func (x *sheetFile) SetCellStyle(sheet, from, to string, id int) error {
	s, r1, c1, err := x.at(sheet, from, false)
	if s == nil {
		if err == nil {
			return x.f.SetCellStyle(sheet, from, to, id)
		}
		return err
	}
	_, r2, c2, err := x.at(sheet, to, false)
	if err != nil {
		return err
	}
	if err := x.isStyle(id); err != nil {
		return err
	}
	s.style(grid.Range{R1: min(r1, r2), C1: min(c1, c2), R2: max(r1, r2), C2: max(c1, c2)}, int32(id))
	return nil
}

func (x *sheetFile) isStyle(id int) error {
	if x.f.Styles == nil || x.f.Styles.CellXfs == nil {
		if _, err := CellStyle(x.f, 0); err != nil {
			return err
		}
	}
	if s := x.f.Styles; id < 0 || s == nil || s.CellXfs == nil || id >= len(s.CellXfs.Xf) {
		return fmt.Errorf("invalid style ID %d", id)
	}
	return nil
}

// wideCell finds a cell in a loaded row by column number. Excelize fills the
// gaps when loading or extending a row, but its getters search from the left
// each time: asking what was there before a write, then which formulas are
// there after it, takes the square of the width. Leave short rows, merges
// and anything not in its expected place to the getters. A missing cell
// past the end of a row gives an invalid Value and true.
func (x *sheetFile) wideCell(sheet, cell string) (reflect.Value, bool) {
	var none reflect.Value
	row, col, ok := grid.ParseCell(cell)
	if !ok || col < 256 || cell != grid.CellName(row, col) {
		return none, false
	}
	parts := reflect.ValueOf(x.f).Elem().FieldByName("sheetMap")
	if parts.Kind() != reflect.Map {
		return none, false
	}
	part := parts.MapIndex(reflect.ValueOf(sheet))
	if !part.IsValid() {
		return none, false
	}
	loaded, ok := x.f.Sheet.Load(part.String())
	if !ok || loaded == nil {
		return none, false
	}
	ws := reflect.ValueOf(loaded).Elem()
	if !ws.FieldByName("MergeCells").IsNil() {
		return none, false
	}
	rows := ws.FieldByName("SheetData").FieldByName("Row")
	if row > rows.Len() || int(rows.Index(row-1).FieldByName("R").Int()) != row {
		return none, false
	}
	cells := rows.Index(row - 1).FieldByName("C")
	if n := cells.Len(); col > n {
		return none, n == 0 || cells.Index(n-1).FieldByName("R").String() == grid.CellName(row, n)
	}
	c := cells.Index(col - 1)
	return c, c.FieldByName("R").String() == cell
}

func (x *sheetFile) GetCellValue(sheet, cell string, opts ...excelize.Options) (string, error) {
	raw := len(opts) > 0 && opts[0].RawCellValue
	s, row, col, err := x.at(sheet, cell, true)
	switch {
	case err != nil:
		return "", err
	case s == nil && !raw:
		return x.shownOf(sheet, cell)
	case s == nil:
		if c, ok := x.wideCell(sheet, cell); ok {
			if !c.IsValid() {
				return "", nil
			}
			// The first read of any existing cell loads the string table.
			if x.f.SharedStrings != nil {
				switch c.FieldByName("T").String() {
				case "", "n", "b", "d", "e", "str":
					return c.FieldByName("V").String(), nil
				}
			}
		}
		return x.f.GetCellValue(sheet, cell, opts...)
	}
	text := s.text(row, col, raw)
	c := s.sh.At(row, col)
	if raw || c == nil || c.Kind != grid.Number && (c.Kind != grid.Text || c.Formula != "") {
		return text, nil
	}
	id := 0 // its own, no row's
	if l := s.look(row); col <= len(l.cells) {
		id = int(max(l.cells[col-1], 0))
	}
	return x.shown(shownAs{id, c.Kind, text})
}

// shownOf is the value of a cell of the file as excelize shows it. Asked for that of a
// number, excelize writes into the cell what it made of it: rounded to 15 digits, or a
// day told in letters as a number. What the cell had is put back.
func (x *sheetFile) shownOf(sheet, cell string) (string, error) {
	was, err := x.f.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true})
	if err != nil {
		return "", err
	}
	out, err := x.f.GetCellValue(sheet, cell)
	if err != nil {
		return "", err
	}
	if now, err := x.f.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true}); err != nil || now == was {
		return out, err
	}
	row, col, _ := grid.ParseCell(cell)
	merged, err := x.f.GetMergeCells(sheet, true)
	if err != nil {
		return "", err
	}
	for _, m := range merged {
		if r, err := grid.ParseRange(m.GetStartAxis() + ":" + m.GetEndAxis()); err == nil && r.Contains(row, col) {
			row, col = r.R1, r.C1
		}
	}
	_, ws, err := worksheetIn(x.f, sheet)
	if err != nil {
		return "", err
	}
	name := grid.CellName(row, col)
	rows := ws.FieldByName("SheetData").FieldByName("Row")
	for i := min(row, rows.Len()) - 1; i >= 0; i-- {
		cells := rows.Index(i).FieldByName("C")
		if n := min(col, cells.Len()) - 1; n >= 0 && cells.Index(n).FieldByName("R").String() == name {
			cells.Index(n).FieldByName("V").SetString(was)
			return out, nil
		}
	}
	return "", fmt.Errorf("%s!%s cannot be kept as it is", sheet, cell)
}

// shownAs is a value in a style.
type shownAs struct {
	style int
	kind  grid.Kind
	text  string
}

// shown is a value as excelize shows it in a style, in a workbook for that alone.
func (x *sheetFile) shown(v shownAs) (string, error) {
	if out, ok := x.texts[v]; ok {
		return out, nil
	}
	if x.aside == nil {
		x.aside, x.styles, x.texts = excelize.NewFile(), map[int]int{0: 0}, map[shownAs]string{}
		if on := x.is1904(); on {
			if err := x.aside.SetWorkbookProps(&excelize.WorkbookPropsOptions{Date1904: &on}); err != nil {
				return "", err
			}
		}
	}
	const sheet, cell = "Sheet1", "A1"
	id, ok := x.styles[v.style]
	if !ok {
		st, err := CellStyle(x.f, v.style)
		if err != nil {
			return "", err
		}
		if id, err = x.aside.NewStyle(&excelize.Style{NumFmt: st.NumFmt, CustomNumFmt: st.CustomNumFmt}); err != nil {
			return "", err
		}
		x.styles[v.style] = id
	}
	var err error
	if v.kind == grid.Number {
		err = x.aside.SetCellDefault(sheet, cell, v.text)
	} else {
		err = x.aside.SetCellStr(sheet, cell, grid.EscapedText(v.text))
	}
	if err = cmp.Or(err, x.aside.SetCellStyle(sheet, cell, cell, id)); err != nil {
		return "", err
	}
	out, err := x.aside.GetCellValue(sheet, cell)
	if err == nil {
		x.texts[v] = out
	}
	return out, err
}

func (x *sheetFile) is1904() bool {
	p, err := x.f.GetWorkbookProps()
	return err == nil && p.Date1904 != nil && *p.Date1904
}

func (x *sheetFile) GetCellType(sheet, cell string) (excelize.CellType, error) {
	s, row, col, err := x.at(sheet, cell, true)
	if s == nil {
		if err == nil {
			return x.f.GetCellType(sheet, cell)
		}
		return excelize.CellTypeUnset, err
	}
	return s.kind(row, col), nil
}

func (x *sheetFile) GetCellFormula(sheet, cell string) (string, error) {
	s, row, col, err := x.at(sheet, cell, true)
	if s == nil {
		if err == nil {
			if c, ok := x.wideCell(sheet, cell); ok {
				if !c.IsValid() || c.FieldByName("F").IsNil() {
					return "", nil
				}
				f := c.FieldByName("F").Elem()
				if f.FieldByName("T").String() != excelize.STCellFormulaTypeShared {
					return f.FieldByName("Content").String(), nil
				}
			}
			return x.f.GetCellFormula(sheet, cell)
		}
		return "", err
	}
	return s.formula(row, col), nil
}

// put is the cell a value is about to be written to: with the style excelize gives it,
// which is that of its row or column where it has none.
func (x *sheetFile) put(sheet, cell string, v grid.Cell) (done bool, err error) {
	s, row, col, err := x.at(sheet, cell, true)
	if s == nil {
		return err != nil, err
	}
	id, err := s.styleOf(x, row, col)
	if err != nil {
		return true, err
	}
	s.set(row, col, v)
	s.style(grid.Range{R1: row, C1: col, R2: row, C2: col}, int32(id))
	return true, nil
}

func (x *sheetFile) SetCellDefault(sheet, cell, value string) error {
	v := grid.Cell{}
	if value != "" && x.rows != nil {
		n, err := strconv.ParseFloat(value, 64)
		if err != nil || n-n != 0 {
			x.rows.whole("a value is written as a file has it")
		}
		v = grid.Cell{Kind: grid.Number, Num: n}
	}
	if done, err := x.put(sheet, cell, v); done {
		return err
	}
	return x.f.SetCellDefault(sheet, cell, value)
}

// SetCellStr takes text as excelize does: escaped as a file has it.
func (x *sheetFile) SetCellStr(sheet, cell, value string) error {
	if done, err := x.put(sheet, cell, grid.Cell{Kind: grid.Text, Text: grid.UnescapedText(value)}); done {
		return err
	}
	return x.f.SetCellStr(sheet, cell, value)
}

func (x *sheetFile) SetCellBool(sheet, cell string, value bool) error {
	if done, err := x.put(sheet, cell, grid.Cell{Kind: grid.Bool, Bool: value}); done {
		return err
	}
	return x.f.SetCellBool(sheet, cell, value)
}

func (x *sheetFile) SetCellFloat(sheet, cell string, value float64, precision, bits int) error {
	if x.rows != nil && (precision != -1 || bits != 64 || value != value || value-value != 0) {
		x.rows.whole("a number is written shortened, or is none")
	}
	if done, err := x.put(sheet, cell, grid.Cell{Kind: grid.Number, Num: value}); done {
		return err
	}
	return x.f.SetCellFloat(sheet, cell, value, precision, bits)
}

func (x *sheetFile) SetCellFormula(sheet, cell, text string, opts ...excelize.FormulaOpts) error {
	s, row, col, err := x.at(sheet, cell, false)
	if s == nil {
		if err == nil {
			return x.f.SetCellFormula(sheet, cell, text, opts...)
		}
		return err
	}
	if len(opts) > 0 {
		x.rows.whole("an array formula is written")
	}
	s.setFormula(row, col, text)
	return nil
}

func (x *sheetFile) MergeCell(sheet, from, to string) error {
	s, r1, c1, err := x.at(sheet, from, false)
	if s == nil {
		if err == nil {
			return x.f.MergeCell(sheet, from, to)
		}
		return err
	}
	_, r2, c2, err := x.at(sheet, to, false)
	if err != nil {
		return err
	}
	if r2 > 10000 {
		x.rows.whole("very many cells are merged")
		return nil
	}
	s.mergesKnown = false
	for row := min(r1, r2); row <= max(r1, r2); row++ {
		for col := min(c1, c2); col <= max(c1, c2); col++ {
			if row != min(r1, r2) || col != min(c1, c2) {
				s.reach(row, col)
				s.set(row, col, grid.Cell{})
			}
		}
	}
	return x.f.MergeCell(sheet, from, to)
}

func (x *sheetFile) UnmergeCell(sheet, from, to string) error {
	if s := x.on(sheet); s != nil {
		s.mergesKnown = false
	}
	return x.f.UnmergeCell(sheet, from, to)
}

// Rows and columns.

func (x *sheetFile) SetRowVisible(sheet string, row int, visible bool) error {
	if s := x.on(sheet); s != nil && row >= 1 {
		s.reach(row, 0)
		s.show(row, visible)
		return nil
	}
	return x.f.SetRowVisible(sheet, row, visible)
}

func (x *sheetFile) GetRowVisible(sheet string, row int) (bool, error) {
	if s := x.on(sheet); s != nil && row >= 1 {
		if row > s.rowsHeld() { // excelize knows nothing of it, and says so
			return false, nil
		}
		return !s.hidden(row), nil
	}
	return x.f.GetRowVisible(sheet, row)
}

func (x *sheetFile) SetRowHeight(sheet string, row int, height float64) error {
	if s := x.on(sheet); s != nil && row >= 1 && height >= 0 && height <= excelize.MaxRowHeight {
		s.reach(row, 0)
		s.height(row, height)
		return nil
	} else if s != nil {
		x.rows.whole("a row's height is taken off")
	}
	return x.f.SetRowHeight(sheet, row, height)
}

func (x *sheetFile) SetRowStyle(sheet string, from, to, id int) error {
	s := x.on(sheet)
	if s == nil {
		return x.f.SetRowStyle(sheet, from, to, id)
	}
	if err := x.isStyle(id); err != nil {
		return err
	}
	for row := max(min(from, to), 1); row <= max(from, to); row++ {
		s.styleRow(row, int32(id))
	}
	return nil
}

func (x *sheetFile) SetColStyle(sheet, columns string, id int) error {
	if err := x.f.SetColStyle(sheet, columns, id); err != nil {
		return err
	}
	s := x.on(sheet)
	if s == nil {
		return nil
	}
	s.cols = nil
	from, to, _ := strings.Cut(columns, ":")
	c1, ok1 := grid.ColIndex(from)
	c2, ok2 := grid.ColIndex(to)
	if to == "" {
		c2, ok2 = c1, ok1
	}
	if n := s.rowsHeld(); ok1 && ok2 && n > 0 {
		s.style(grid.Range{R1: 1, C1: min(c1, c2), R2: n, C2: max(c1, c2)}, int32(id))
	}
	return nil
}

func (x *sheetFile) GetColStyle(sheet, col string) (int, error) { return x.f.GetColStyle(sheet, col) }

func (x *sheetFile) InsertRows(sheet string, at, n int) error {
	if s := x.on(sheet); s != nil {
		if s.rowsHeld() >= at && s.rowsHeld()+n > grid.MaxRows {
			x.rows.whole("rows go past the last there is")
			return excelize.ErrMaxRows
		}
		s.putRows(at, n)
	}
	endAt(x.f, sheet, false, at, grid.MaxRows-n)
	if at >= grid.MaxRows {
		return nil // nothing is there to move, and excelize refuses it
	}
	return x.f.InsertRows(sheet, at, n)
}

func (x *sheetFile) RemoveRow(sheet string, row int) error {
	if s := x.on(sheet); s != nil {
		if s.sh.Filter.R1 == row {
			x.rows.whole("a filter's header row goes, and with it the filter")
		}
		s.takeRows(row, row)
	}
	return x.f.RemoveRow(sheet, row)
}

// removeRows is called inside relines, with formulas off every sheet. Excelize
// moves the other features one row at a time, looking for formulas in every
// cell each time. Lend it the sheets without their rows and move those once.
// Excelize needs to see table headers and what-if formulas. The latter
// stay on their rows during relines and have a ref that must move too.
func (x *sheetFile) removeRows(sheet string, from, to int, whatIf bool) error {
	if from == to {
		return x.RemoveRow(sheet, from)
	}
	runs := []grid.Run{{From: from, To: to}}
	return x.removeRuns(sheet, runs, grid.Deleted(runs), whatIf)
}

func (x *sheetFile) removeRuns(sheet string, runs []grid.Run, deleted *grid.Deletions, whatIf bool) error {
	_, ws, err := worksheetIn(x.f, sheet)
	if err != nil {
		return err
	}
	kind, ok := worksheetType()
	remove := func(fn func(string, int) error) error {
		for _, run := range runs {
			work.Poll()
			for i := run.To; i >= run.From; i-- {
				if i&255 == 0 {
					work.Poll()
				}
				if err := fn(sheet, i); err != nil {
					return err
				}
			}
		}
		return nil
	}
	if whatIf || !ok || ws.Type() != kind || !ws.FieldByName("TableParts").IsNil() {
		return remove(x.RemoveRow)
	}
	var kept reflect.Value
	if s := x.on(sheet); s != nil {
		for _, run := range runs {
			if run.From <= s.sh.Filter.R1 && s.sh.Filter.R1 <= run.To {
				x.rows.whole("a filter's header row goes, and with it the filter")
			}
			s.takeRows(run.From, run.To)
		}
	} else {
		for _, name := range x.f.GetSheetList() {
			_, _ = x.f.GetSheetProps(name) // loaded by RemoveRow in any case
		}
		rows := x.sheetData(ws).FieldByName("Row")
		kept = reflect.ValueOf(rows.Interface())
		var restore []func()
		defer func() {
			for _, put := range restore {
				put()
			}
			rows.Set(kept)
		}()
		rows.SetZero()
		x.f.Sheet.Range(func(_, v any) bool {
			sheet := reflect.Indirect(reflect.ValueOf(v))
			if !sheet.IsValid() || sheet.Type() != kind {
				return true
			}
			list := x.sheetData(sheet).FieldByName("Row")
			if list.Len() != 0 {
				was := reflect.ValueOf(list.Interface())
				restore = append(restore, func() { list.Set(was) })
				list.SetZero()
			}
			return true
		})
	}
	if err := remove(x.f.RemoveRow); err != nil {
		return err
	}
	if kept.IsValid() {
		n := 0
		for i := range kept.Len() {
			if i&255 == 0 {
				work.Poll()
			}
			row := kept.Index(i)
			r := int(row.FieldByName("R").Int())
			now, ok := deleted.Now(r)
			if !ok {
				continue
			}
			if now != r {
				r = now
				row.FieldByName("R").SetInt(int64(r))
				cells := row.FieldByName("C")
				for j := range cells.Len() {
					ref := cells.Index(j).FieldByName("R")
					_, col, ok := grid.ParseCell(ref.String())
					if !ok {
						return fmt.Errorf("a cell of sheet %s has no place", grid.QuoteSheet(sheet))
					}
					ref.SetString(grid.CellName(r, col))
				}
			}
			if n != i {
				kept.Index(n).Set(row)
			}
			n++
		}
		kept = kept.Slice(0, n)
	}
	return nil
}

func (x *sheetFile) InsertCols(sheet, col string, n int) error {
	if s := x.on(sheet); s != nil {
		at, ok := grid.ColIndex(col)
		if !ok || s.wide() >= at && s.wide()+n > grid.MaxCols {
			x.rows.whole("columns go past the last there is")
			return excelize.ErrColumnNumber
		}
		s.putCols(at, n)
	}
	if at, ok := grid.ColIndex(col); ok {
		endAt(x.f, sheet, true, at, grid.MaxCols-n)
	}
	return x.f.InsertCols(sheet, col, n)
}

func (x *sheetFile) RemoveCol(sheet, col string) error {
	if s := x.on(sheet); s != nil {
		at, ok := grid.ColIndex(col)
		if !ok || s.sh.Filter.C1 == at && s.sh.Filter.C2 == at {
			x.rows.whole("a filter's only column goes, and with it the filter")
		}
		s.takeCols(at, at)
	}
	return x.f.RemoveCol(sheet, col)
}

// Whole sheets: one made, copied, renamed or taken away has rows of its own.

func (x *sheetFile) NewSheet(sheet string) (int, error) {
	if err := CheckNewSheetName(sheet); err != nil {
		return 0, err
	}
	return x.whole("a sheet is added").NewSheet(sheet)
}

func (x *sheetFile) CopySheet(from, to int) error {
	return x.whole("a sheet is copied").CopySheet(from, to)
}

func (x *sheetFile) DeleteSheet(sheet string) error {
	return x.whole("a sheet is deleted").DeleteSheet(sheet)
}

func (x *sheetFile) SetSheetName(from, to string) error {
	if err := CheckNewSheetName(to); err != nil {
		return err
	}
	return x.whole("a sheet is renamed").SetSheetName(from, to)
}

// sheetData is the rows of a sheet as excelize holds it (see Editor.worksheet).
func (x *sheetFile) sheetData(ws reflect.Value) reflect.Value {
	x.rows.whole("the rows are gone through as excelize has them")
	return ws.FieldByName("SheetData")
}

// endAt takes out the rows (or cells of the columns) from line at on that are past last, where
// lines are about to be put in: they hold a look or a height at most (roomFor), which goes off
// the sheet's end, as in Excel. excelize would refuse the whole edit for them.
func endAt(f *excelize.File, sheet string, cols bool, at, last int) {
	_, ws, err := worksheetIn(f, sheet)
	if err != nil {
		return
	}
	data := ws.FieldByName("SheetData")
	if !data.IsValid() || !hasFields(data.Type(), "Row") {
		return
	}
	rows := data.FieldByName("Row")
	if rows.Kind() != reflect.Slice || !rows.CanSet() || !hasFields(rows.Type().Elem(), "R", "C") {
		return
	}
	keep := func(list reflect.Value, line func(reflect.Value) int) {
		n := 0
		for i := range list.Len() {
			if l := line(list.Index(i)); l < at || l <= last {
				if n != i {
					list.Index(n).Set(list.Index(i))
				}
				n++
			}
		}
		if n < list.Len() {
			list.Set(list.Slice(0, n))
		}
	}
	if !cols {
		keep(rows, func(r reflect.Value) int { return int(r.FieldByName("R").Int()) })
		return
	}
	for i := range rows.Len() {
		keep(rows.Index(i).FieldByName("C"), func(c reflect.Value) int {
			_, col, _ := grid.ParseCell(c.FieldByName("R").String())
			return col
		})
	}
}

// AddComment puts a note on a cell. Its box ends where the heights of the rows below have
// it: excelize is given those for it.
func (x *sheetFile) AddComment(sheet string, c excelize.Comment) error {
	if err := noteFits(sheet, c); err != nil {
		return err
	}
	if s := x.on(sheet); s != nil {
		if row, _, ok := grid.ParseCell(c.Cell); ok {
			for r := row; r < min(row+50, grid.MaxRows); r++ {
				ht, given := s.heightOf(r)
				if !given {
					continue
				}
				if err := x.f.SetRowHeight(sheet, r, ht); err != nil {
					return err
				}
			}
		}
	}
	return x.f.AddComment(sheet, c)
}

// The rest is excelize's alone.

func (x *sheetFile) Close() error                               { return x.f.Close() }
func (x *sheetFile) GetSheetList() []string                     { return x.f.GetSheetList() }
func (x *sheetFile) GetSheetName(i int) string                  { return x.f.GetSheetName(i) }
func (x *sheetFile) GetSheetIndex(sheet string) (int, error)    { return x.f.GetSheetIndex(sheet) }
func (x *sheetFile) GetSheetVisible(sheet string) (bool, error) { return x.f.GetSheetVisible(sheet) }
func (x *sheetFile) GetDefinedName() []excelize.DefinedName     { return x.f.GetDefinedName() }
func (x *sheetFile) GetColWidth(sheet, col string) (float64, error) {
	return x.f.GetColWidth(sheet, col)
}

// GetRowHeight is a row's height, that of any row without its own for one that has none.
func (x *sheetFile) GetRowHeight(sheet string, row int) (float64, error) {
	if s := x.on(sheet); s != nil {
		if ht, given := s.heightOf(row); given {
			return ht, nil
		}
		row = grid.MaxRows
	}
	return x.f.GetRowHeight(sheet, row)
}

func (x *sheetFile) SetColWidth(sheet, from, to string, width float64) error {
	return x.f.SetColWidth(sheet, from, to, width)
}
func (x *sheetFile) SetColWidths(sheet string, widths map[int]float64) error {
	return setColWidths(x.f, sheet, widths)
}
func (x *sheetFile) SetColVisible(sheet, cols string, visible bool) error {
	return x.f.SetColVisible(sheet, cols, visible)
}
func (x *sheetFile) GetMergeCells(sheet string, bare ...bool) ([]excelize.MergeCell, error) {
	return x.f.GetMergeCells(sheet, bare...)
}
func (x *sheetFile) NewStyle(s *excelize.Style) (int, error) { return newCellStyle(x.f, s) }
