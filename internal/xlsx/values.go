package xlsx

import (
	"fmt"
	"slices"
	"strings"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/style"
	"github.com/xuri/excelize/v2"
)

// Values edits a sheet that holds values only, a CSV file's, on the cells in
// memory. It does what the full editor does to such a sheet: what is left of a
// look there is the number format, which new cells take from their neighbours
// by the same rules (xfs), asked of a workbook that has styles and no cells.
//
// What it does not do itself (a formula to store, a copy, a move, …) goes to
// the full editor, which makes the session's edits again, one by one, on the
// file as opened, and goes on from there. TestValuesAsFull holds the two
// together.
type Values struct {
	path  string
	sheet string
	base  *grid.Workbook // the file as opened, which nothing changes
	log   []valueEdit    // the edits made on it
	full  *Editor        // set once the full editor took over

	opened  *grid.Workbook // what Workbook gives, and range operations begin from
	now     *grid.Sheet    // the cells as they are; rows are copied to change them
	mine    []bool         // the rows of now, from 1, copied already
	formats []grid.Format  // by a cell's Fmt
	ids     []int          // the style of each format
	fmts    map[int]uint16 // the format of each style
	like    *Editor        // has the styles and the lines moved, and no cells

	asTyped []grid.Format // the formats of values typed (typedFmt)

	earlier []Effects
	changed CellSet // cells written
	fresh   CellSet // of those, the ones that were empty
	blanks  CellSet // and those left so
	typed   CellSet // cells that were empty and hold a value typed
	took    map[cellKey]int
	newRows map[int]bool // rows inserted
	lined   bool         // rows or columns came or went
	went    []Went       // where they put the cells, and a sort
	created bool
	cleared bool // the sheet's contents went as a whole, even if new values followed
}

// valueEdit is one edit, to be made again.
type valueEdit struct {
	op     valueOp
	r1, c1 int32 // or the lines
	r2, c2 int32
	fmt    uint16 // into Values.typedFmts' order, for a value
	kind   grid.Kind
	yes    bool
	result bool
	num    float64
	text   string
	do     func(*Editor) error // for any other
}

type valueOp uint8

const (
	opSet valueOp = iota
	opOther
)

// OpenValues opens a workbook of one sheet of values for editing; path is the
// file it is of, for messages. The workbook's cells are not changed.
func OpenValues(path string, wb *grid.Workbook, created bool) (*Values, error) {
	f := excelize.NewFile()
	v := &Values{path: path, sheet: wb.Sheets[0].Name, base: wb, created: created, fmts: map[int]uint16{}}
	v.like = &Editor{f: plainFile(f), styles: map[string]int{}, values: true}
	for _, fm := range wb.Formats {
		id, err := styleFor(f, fm)
		if err != nil {
			return nil, err
		}
		v.ids = append(v.ids, id)
		v.formats = append(v.formats, v.formatOf(id))
		if _, ok := v.fmts[id]; !ok {
			v.fmts[id] = uint16(len(v.ids) - 1)
		}
	}
	v.now = wb.Sheets[0]
	v.settle()
	return v, nil
}

// styleFor is a style with a number format, as FromWorkbook writes it.
func styleFor(f *excelize.File, fm grid.Format) (int, error) {
	code := fm.Code
	if code == "" {
		code = style.NumFmt(fm, false)
	}
	if code == "" {
		return 0, nil
	}
	return f.NewStyle(&excelize.Style{CustomNumFmt: &code})
}

// formatOf is the number format of a style, as a workbook's is read.
func (v *Values) formatOf(id int) grid.Format {
	n, code := v.like.xfsNow().numFmt(id)
	return formatFor(n, code)
}

// formatFor is a number format, by its id and code, as styles reads it.
func formatFor(id int, code string) grid.Format {
	f := grid.ClassifyFormat(code)
	if f.Kind == grid.General && id != 0 && code != "" && !strings.EqualFold(code, "General") {
		f.Code = code
	}
	if id == 0 {
		return grid.Format{}
	}
	return f
}

// fmtFor is a style as a cell's Fmt.
func (v *Values) fmtFor(id int) uint16 {
	if i, ok := v.fmts[id]; ok {
		return i
	}
	i := uint16(len(v.formats))
	v.formats, v.ids = append(v.formats, v.formatOf(id)), append(v.ids, id)
	v.fmts[id] = i
	return i
}

// settle has range operations begin from the cells as they are now.
func (v *Values) settle() {
	if v.changed.Len() > 0 || v.lined {
		v.earlier = append(v.earlier, v.effects())
	}
	now := grid.NewSheet(v.sheet)
	for r := 1; r <= v.now.Rows(); r++ {
		now.SetRow(r, v.now.Row(r))
	}
	v.opened = &grid.Workbook{Format: "xlsx", Formats: slices.Clone(v.formats), Sheets: []*grid.Sheet{v.now}}
	v.now, v.mine = now, make([]bool, now.Rows())
	v.changed, v.fresh, v.blanks, v.typed = CellSet{}, CellSet{}, CellSet{}, CellSet{}
	v.took, v.newRows, v.lined = map[cellKey]int{}, map[int]bool{}, false
	v.like.lineOps, v.like.wb, v.like.appended, v.went = nil, v.opened, nil, nil
}

func (v *Values) asSaved() {
	if v.changed.Len() > 0 || v.lined {
		v.settle()
	}
}

// cell is a cell to change.
func (v *Values) cell(row, col int) *grid.Cell {
	cells := v.now.Row(row)
	for len(v.mine) < row {
		v.mine = append(v.mine, false)
	}
	if !v.mine[row-1] || col > len(cells) {
		own := make([]grid.Cell, max(col, len(cells)))
		copy(own, cells)
		v.now.SetRow(row, own)
		v.mine[row-1] = true
		cells = own
	}
	return &cells[col-1]
}

// setValue gives a cell a value, leaving its format.
func setValue(c *grid.Cell, x grid.Cell) {
	x.Fmt = c.Fmt
	*c = x
}

func (v *Values) touch(row, col int) {
	v.changed.Add(row, col)
	v.blanks.Drop(row, col)
}

func (v *Values) key(row, col int) cellKey { return cellKey{"", row, col} }

// noted adds an edit made, for the full editor to make again.
func (v *Values) noted(do func(*Editor) error) {
	v.log = append(v.log, valueEdit{op: opOther, do: do})
}

// takeOver opens the file in the full editor and makes the edits so far there.
func (v *Values) takeOver() (*Editor, error) {
	if v.full != nil {
		return v.full, nil
	}
	if err := v.fits(); err != nil {
		return nil, err
	}
	data, err := ValuePackage(v.base)
	if err != nil {
		return nil, err
	}
	e, err := OpenEditorData(v.path, data)
	if err != nil {
		return nil, err
	}
	e.values, e.xfsNow().values = true, true
	for _, ed := range v.log {
		if ed.op == opOther {
			err = ed.do(e)
		} else {
			x := input.Value{Kind: ed.kind, Num: ed.num, Bool: ed.yes, Text: ed.text, Result: ed.result}
			if ed.fmt > 0 {
				x.Fmt = v.typedFmts()[ed.fmt-1]
			}
			err = e.Set(v.sheet, int(ed.r1), int(ed.c1), x)
		}
		if err != nil {
			e.Close()
			return nil, err
		}
	}
	v.full, v.log, v.now, v.opened = e, nil, nil, nil
	return e, nil
}

// fits refuses a file with a text that no workbook holds: the full editor
// would cut it, or put another character in it, in a cell nobody touched.
func (v *Values) fits() error {
	s := v.base.Sheets[0]
	for r := 1; r <= s.Rows(); r++ {
		for c, cell := range s.Row(r) {
			if cell.Kind != grid.Text {
				continue
			}
			why := ""
			if checkText(cell.Text) != nil {
				why = "is longer than the 32,767 characters a workbook's cell holds"
			} else if !utf8.ValidString(cell.Text) || strings.IndexFunc(cell.Text, func(r rune) bool { return !inXML(r) }) >= 0 {
				why = "has a control character, which a workbook's cell cannot hold"
			} else {
				continue
			}
			return fmt.Errorf("%s %s: this edit would change that text, so nothing was changed; "+
				"give the cell another text first, or write the values with sheets set or write, which leave it as it is",
				grid.FormatRef(v.sheet, grid.Range{R1: r, C1: c + 1, R2: r, C2: c + 1}), why)
		}
	}
	return nil
}

// on runs fn on the full editor.
func (v *Values) on(fn func(*Editor) error) error {
	e, err := v.takeOver()
	if err != nil {
		return err
	}
	return fn(e)
}

// Workbook is the file as opened, or as its last range operation began.
func (v *Values) Workbook() *grid.Workbook {
	if v.full != nil {
		return v.full.Workbook()
	}
	return v.opened
}

// Result is the workbook with the edits made: its formulas' results worked
// out, where it was given any.
func (v *Values) Result() (*grid.Workbook, error) {
	if v.full != nil {
		data, err := v.full.Render()
		if err != nil {
			return nil, err
		}
		return ReadBytes(data)
	}
	return &grid.Workbook{Format: "csv", Formats: v.formats, Sheets: []*grid.Sheet{v.now}}, nil
}

func (v *Values) Created() bool       { return v.created }
func (v *Values) Cleared() bool       { return v.cleared }
func (v *Values) SheetList() []string { return []string{v.sheet} }

func (v *Values) Close() error {
	if v.full != nil {
		return v.full.Close()
	}
	return v.like.f.Close()
}

func (v *Values) Warnings() []string {
	if v.full != nil {
		return v.full.Warnings()
	}
	return nil
}

func (v *Values) effects() Effects {
	return Effects{Cells: v.changed, Ops: v.like.lineOps, Went: v.went}
}

// Effects is what the session did; the cells written are in Cells.
func (v *Values) Effects() []Effects {
	if v.full != nil {
		return v.full.Effects()
	}
	return append(slices.Clone(v.earlier), v.effects())
}

// Before and After are files of the full editor's: a CSV file's change is told
// by its cells alone.
func (v *Values) Before() []byte { return nil }
func (v *Values) After() []byte  { return nil }

func (v *Values) sheetName(name string) error {
	if !strings.EqualFold(name, v.sheet) {
		return fmt.Errorf("sheet %q not found (sheets: %s)", name, v.sheet)
	}
	return nil
}

// Set is Editor.Set for a value.
func (v *Values) Set(sheet string, row, col int, x input.Value) error {
	if v.full != nil || x.Formula != "" || row > grid.MaxRows || col > grid.MaxCols {
		return v.on(func(e *Editor) error { return e.Set(sheet, row, col, x) })
	}
	if x.Kind == grid.Text {
		// As the file has it: a byte that is no character is one it shows as
		// such.
		x.Text = strings.ToValidUTF8(x.Text, "\uFFFD")
		if err := checkText(grid.EscapedText(x.Text)); err != nil {
			return fmt.Errorf("%s: %w", grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}), err)
		}
	}
	v.log = append(v.log, valueEdit{op: opSet, r1: int32(row), c1: int32(col), kind: x.Kind, num: x.Num, yes: x.Bool, text: x.Text, result: x.Result, fmt: v.typedFmt(x.Fmt)})
	seen := v.changed.Has(row, col)
	was := v.now.Get(row, col)
	if !seen && (was.Kind == grid.Empty || was.Kind == grid.Text && was.Text == "") {
		v.fresh.Add(row, col)
	}
	empty := v.fresh.Has(row, col)
	first := !seen || v.blanks.Has(row, col)
	v.touch(row, col)
	if x.IsEmpty() {
		if first && empty {
			v.blanks.Add(row, col)
		}
		if !was.IsEmpty() {
			setValue(v.cell(row, col), grid.Cell{})
		}
		return nil
	}
	cur := v.ids[was.Fmt]
	id, err := v.typedLook(row, col, cur, &x, first && empty)
	if err != nil {
		return err
	}
	c := v.cell(row, col)
	switch x.Kind {
	case grid.Text:
		*c = grid.Cell{Kind: grid.Text, Text: x.Text}
	case grid.Error:
		*c = grid.Cell{Kind: grid.Error, Text: x.Text}
	case grid.Bool:
		*c = grid.Cell{Kind: grid.Bool, Bool: x.Bool}
	case grid.Number:
		*c = grid.Cell{Kind: grid.Number, Num: x.Num}
	}
	c.Fmt = v.fmtFor(id)
	return nil
}

// typedLook is Editor.typedLook: the style a cell of style cur takes as x is
// written to it, and x as such a cell holds it. fresh says it was empty, and
// written to for the first time.
func (v *Values) typedLook(row, col, cur int, x *input.Value, fresh bool) (int, error) {
	xf := v.like.xfsNow()
	id := cur
	if fresh && !v.typed.Has(row, col) {
		took := 0
		if v.newRows[row] {
			took = cur
		} else if xf.isPlain(cur) {
			if look := v.inherited(row, col); look != 0 {
				id, took = look, look
			}
		}
		v.typed.Add(row, col)
		if took != 0 {
			v.took[v.key(row, col)] = took
		}
	}
	if text, ok := xf.textUnder(id, *x, false); ok {
		*x = text
	}
	return xf.typed(xf.undated(id, *x), x.Fmt, v.like.withNumFmt)
}

// inherited is Editor.inherited.
func (v *Values) inherited(row, col int) int {
	if row == 1 {
		return 0
	}
	xf := v.like.xfsNow()
	if v.typed.Has(row-1, col) {
		return xf.under(v.took[v.key(row-1, col)], false, false)
	}
	style := func(r int) int { c := v.now.Get(r, col); return v.ids[c.Fmt] }
	a, ok := v.like.appended[v.sheet]
	few := ok && a.Contains(row, col)
	if !few && xf.isPlain(style(row-1)) {
		return 0
	}
	look, _ := xf.inheritLook(few, false, func(k int) (above, bool) {
		if row-k < 1 || v.typed.Has(row-k, col) {
			return above{}, false
		}
		s, r, c, ok := v.like.then(v.sheet, row-k, col)
		if !ok {
			return above{}, false
		}
		was := s.Get(r, c)
		kind := rowKind(s, r, grid.MaxCols)
		return above{style: style(row - k), blank: was.IsEmpty(), data: kind == rowData, empty: kind == rowEmptyKind}, true
	})
	return look
}

// typedFmt numbers the formats values were typed with, from 1; 0 is none.
func (v *Values) typedFmt(f grid.Format) uint16 {
	if f == (grid.Format{}) {
		return 0
	}
	list := v.typedFmts()
	for i, g := range list {
		if g == f {
			return uint16(i + 1)
		}
	}
	v.asTyped = append(list, f)
	return uint16(len(list) + 1)
}

func (v *Values) typedFmts() []grid.Format { return v.asTyped }

// moveLines moves the cells and what is noted of them.
func (v *Values) moveLines(op LineOp, move func(r, c int) (int, int, bool)) {
	v.changed, v.fresh, v.blanks, v.typed = v.changed.Moved(move), v.fresh.Moved(move), v.blanks.Moved(move), v.typed.Moved(move)
	took := map[cellKey]int{}
	for k, id := range v.took {
		if r, c, ok := move(k.row, k.col); ok {
			took[v.key(r, c)] = id
		}
	}
	v.took = took
	if !op.Cols {
		rows := map[int]bool{}
		for r := range v.newRows {
			if n, _, ok := move(r, 1); ok {
				rows[n] = true
			}
		}
		v.newRows = rows
		v.like.appended = nil
	}
	v.lined = true
	v.like.lineOps = append(v.like.lineOps, op)
	v.went = append(v.went, Went{LineOp: op})
}

// InsertRows is Editor.InsertRows.
func (v *Values) InsertRows(sheet string, at, n int) error {
	do := func(e *Editor) error { return e.InsertRows(sheet, at, n) }
	if err := v.sheetName(sheet); v.full != nil || err != nil || max(v.now.Rows(), at-1)+n > grid.MaxRows {
		return v.on(do)
	}
	v.noted(do)
	above := v.now.Row(at - 1)
	now := grid.NewSheet(v.sheet)
	var mine []bool
	keep := func(from, to int) {
		for r := from; r <= to; r++ {
			now.SetRow(now.Rows()+1, v.now.Row(r))
			mine = append(mine, v.mine[r-1])
		}
	}
	last := v.now.Rows()
	keep(1, min(at-1, last))
	if at-1 <= last {
		// The new rows look as the one above them.
		look := make([]grid.Cell, 0, len(above))
		for _, c := range above {
			look = append(look, grid.Cell{Fmt: c.Fmt})
		}
		for len(look) > 0 && look[len(look)-1].Fmt == 0 {
			look = look[:len(look)-1]
		}
		for range n {
			now.SetRow(now.Rows()+1, slices.Clone(look))
			mine = append(mine, true)
		}
		keep(at, last)
	}
	v.now, v.mine = now, mine
	v.moveLines(LineOp{Sheet: v.sheet, At: at, N: n}, func(r, c int) (int, int, bool) {
		if r >= at {
			r += n
		}
		return r, c, true
	})
	for r := at; r < at+n; r++ {
		v.newRows[r] = true
	}
	return nil
}

// DeleteRows is Editor.DeleteRows.
func (v *Values) DeleteRows(sheet string, from, to int) error {
	do := func(e *Editor) error { return e.DeleteRows(sheet, from, to) }
	if err := v.sheetName(sheet); v.full != nil || err != nil {
		return v.on(do)
	}
	v.noted(do)
	now := grid.NewSheet(v.sheet)
	var mine []bool
	for r := 1; r <= v.now.Rows(); r++ {
		if r < from || r > to {
			now.SetRow(now.Rows()+1, v.now.Row(r))
			mine = append(mine, v.mine[r-1])
		}
	}
	v.now, v.mine = now, mine
	n := to - from + 1
	v.moveLines(LineOp{Sheet: v.sheet, At: from, N: -n}, func(r, c int) (int, int, bool) {
		if r > to {
			return r - n, c, true
		}
		return r, c, r < from
	})
	return nil
}

// InsertCols is Editor.InsertCols.
func (v *Values) InsertCols(sheet string, at, n int) error {
	do := func(e *Editor) error { return e.InsertCols(sheet, at, n) }
	wide := 0
	if v.full == nil {
		for r := 1; r <= v.now.Rows(); r++ {
			wide = max(wide, len(v.now.Row(r)))
		}
	}
	if err := v.sheetName(sheet); v.full != nil || err != nil || max(wide, at-1)+n > grid.MaxCols {
		return v.on(do)
	}
	v.noted(do)
	v.eachRow(func(cells []grid.Cell) []grid.Cell {
		if len(cells) < at-1 {
			return cells
		}
		look := uint16(0)
		if at > 1 {
			look = cells[at-2].Fmt // as the column left of them
		}
		if look == 0 && len(cells) == at-1 {
			return cells
		}
		out := make([]grid.Cell, len(cells)+n)
		copy(out, cells[:at-1])
		for c := at - 1; c < at-1+n; c++ {
			out[c].Fmt = look
		}
		copy(out[at-1+n:], cells[at-1:])
		return out
	})
	v.moveLines(LineOp{Sheet: v.sheet, Cols: true, At: at, N: n}, func(r, c int) (int, int, bool) {
		if c >= at {
			c += n
		}
		return r, c, true
	})
	return nil
}

// DeleteCols is Editor.DeleteCols.
func (v *Values) DeleteCols(sheet string, from, to int) error {
	do := func(e *Editor) error { return e.DeleteCols(sheet, from, to) }
	if err := v.sheetName(sheet); v.full != nil || err != nil {
		return v.on(do)
	}
	v.noted(do)
	v.eachRow(func(cells []grid.Cell) []grid.Cell {
		if len(cells) < from {
			return cells
		}
		return append(slices.Clone(cells[:from-1]), cells[min(to, len(cells)):]...)
	})
	n := to - from + 1
	v.moveLines(LineOp{Sheet: v.sheet, Cols: true, At: from, N: -n}, func(r, c int) (int, int, bool) {
		if c > to {
			return r, c - n, true
		}
		return r, c, c < from
	})
	return nil
}

// eachRow gives every row the cells fn makes of its own: the same ones, or a
// copy.
func (v *Values) eachRow(fn func([]grid.Cell) []grid.Cell) {
	now := grid.NewSheet(v.sheet)
	for r := 1; r <= v.now.Rows(); r++ {
		was := v.now.Row(r)
		cells := fn(was)
		now.SetRow(r, cells)
		if len(cells) != len(was) {
			v.mine[r-1] = true
		}
	}
	v.now = now
}

// ExtendTable is Editor.ExtendTable: here, what the rows added look like.
func (v *Values) ExtendTable(sheet string, body grid.Range, n int) {
	if v.full != nil {
		v.full.ExtendTable(sheet, body, n)
		return
	}
	v.noted(func(e *Editor) error { e.ExtendTable(sheet, body, n); return nil })
	v.like.appended = map[string]grid.Range{v.sheet: {R1: body.R2 + 1, C1: body.C1, R2: body.R2 + n, C2: body.C2}}
}

// Clear is Editor.Clear: every cell in use, its format with it.
func (v *Values) Clear(sheet string) (err error) {
	defer func() {
		if err == nil && v.sheetName(sheet) == nil {
			v.cleared = true
		}
	}()
	if v.full != nil {
		return v.full.Clear(sheet)
	}
	if v.sheetName(sheet) != nil || v.opened.Sheets[0].Used().Empty() {
		return nil
	}
	v.noted(func(e *Editor) error { return e.Clear(sheet) })
	if v.changed.Len() > 0 || v.lined {
		return v.on(func(*Editor) error { return nil }) // over edits: as the full editor has it
	}
	s := v.opened.Sheets[0]
	s.Each(s.Used(), func(r, c int, _ *grid.Cell) { v.touch(r, c) })
	v.now, v.mine = grid.NewSheet(v.sheet), nil
	return nil
}

// stretch is Editor.stretch: a range of whole rows or columns as far as the
// sheet goes, cells with a format and no value included.
func (v *Values) stretch(r grid.Range) grid.Range {
	if !r.OpenDown() && !r.OpenRight() {
		return r
	}
	ext := grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}
	for row := 1; row <= v.now.Rows(); row++ {
		for c, cell := range v.now.Row(row) {
			if !cell.IsEmpty() || cell.Fmt != 0 {
				ext.R2, ext.C2 = max(ext.R2, row), max(ext.C2, c+1)
			}
		}
	}
	return stretched(r, ext, nil, nil)
}

// ClearRange is Editor.ClearRange, for contents.
func (v *Values) ClearRange(sheet string, r grid.Range, w ClearWhat) (res RangeResult, err error) {
	// Both editors begin a range operation from the settled workbook.
	// Clearing its used range (as a script can) replaces the CSV records
	// just as Clear does. Clearing only some cells leaves the records.
	defer func() {
		if err == nil && w.Contents && !v.cleared {
			used := v.Workbook().Sheets[0].Used()
			v.cleared = r.OpenDown() && r.OpenRight() || !used.Empty() && r.Intersect(used) == used
		}
	}()
	do := func(e *Editor) error { res, err = e.ClearRange(sheet, r, w); return err }
	if v.full != nil || v.sheetName(sheet) != nil || w != (ClearWhat{Contents: true}) {
		err = v.on(do)
		return res, err
	}
	v.asSaved()
	v.noted(do)
	at := v.stretch(r)
	out := RangeResult{To: grid.FormatRef(v.sheet, at)}
	v.opened.Sheets[0].Each(at, func(row, col int, _ *grid.Cell) {
		out.Cells++
		if v.now.Get(row, col).Kind == grid.Empty {
			return
		}
		setValue(v.cell(row, col), grid.Cell{})
		v.touch(row, col)
	})
	return out, nil
}

// SortRange is Editor.SortRange.
func (v *Values) SortRange(sheet string, r grid.Range, keys []SortKey) (res SortResult, err error) {
	do := func(e *Editor) error { res, err = e.SortRange(sheet, r, keys); return err }
	if v.full != nil || v.sheetName(sheet) != nil {
		err = v.on(do)
		return res, err
	}
	v.asSaved()
	v.noted(do)
	at := v.stretch(r)
	out := SortResult{Range: grid.FormatRef(v.sheet, at), Rows: at.Rows()}
	if at.Rows() < 2 {
		return out, nil
	}
	for _, k := range keys {
		if k.Col < at.C1 || k.Col > at.C2 {
			return out, fmt.Errorf("column %s is outside %s", grid.ColName(k.Col), at)
		}
	}
	s := v.opened.Sheets[0]
	g := &sorting{wb: v.opened, s: s, r: at, keys: keys, value: func(int, int) (grid.Cell, bool, error) { return grid.Cell{}, false, nil }}
	by, err := g.values()
	if err != nil {
		return out, err
	}
	units := rowUnits(at.Rows())
	sortBy(units, keys, by)
	for i, u := range units {
		if u.key != i {
			out.Moved++
		}
	}
	if out.Moved == 0 {
		return out, nil
	}
	to := make([]int, len(units))
	for i, u := range units {
		to[u.key] = i
	}
	v.went = append(v.went, wentSorted(s, v.sheet, at, to))
	// The cells of each row, put down where it goes.
	held := func(c grid.Cell) bool { return !c.IsEmpty() || c.Fmt != 0 }
	for i, u := range units {
		row, from := at.R1+i, s.Row(at.R1+u.key)
		was := s.Row(row)
		cells := make([]grid.Cell, max(len(was), min(len(from), at.C2)))
		copy(cells, was)
		for c := at.C1; c <= min(at.C2, len(cells)); c++ {
			x := grid.Cell{}
			if c <= len(from) {
				x = from[c-1]
			}
			if held(x) || held(cells[c-1]) {
				v.touch(row, c)
			}
			cells[c-1] = x
		}
		if len(cells) > 0 || row <= v.now.Rows() {
			for len(v.mine) < row {
				v.mine = append(v.mine, false)
			}
			v.now.SetRow(row, cells)
			v.mine[row-1] = true
		}
	}
	return out, nil
}

// Replace is Editor.Replace.
func (v *Values) Replace(sheet string, r *grid.Range, fn func(string) (string, bool), formulas bool) (out []Replacement, unknown []string, err error) {
	do := func(e *Editor) error { out, unknown, err = e.Replace(sheet, r, fn, formulas); return err }
	if v.full != nil || sheet != "" && v.sheetName(sheet) != nil || formulas {
		err = v.on(do)
		return out, unknown, err
	}
	v.asSaved()
	v.noted((*Editor).asSaved)
	s := v.opened.Sheets[0]
	area := s.Used()
	if r != nil {
		area = area.Intersect(*r)
	}
	if area.Empty() {
		return nil, nil, nil
	}
	type change struct {
		row, col int
		v        input.Value
	}
	var todo []change
	s.Each(area, func(row, col int, c *grid.Cell) {
		old := grid.Display(c, v.opened.FormatOf(c), false)
		text, ok := fn(old)
		if !ok || text == old {
			return
		}
		x := input.Parse(text, false)
		if x.Formula != "" {
			x = input.Value{Kind: grid.Text, Text: text}
		}
		todo = append(todo, change{row, col, x})
		out = append(out, Replacement{Ref: grid.FormatRef(v.sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}), Old: old, New: text})
	})
	for _, ch := range todo {
		if err := v.Set(v.sheet, ch.row, ch.col, ch.v); err != nil {
			return nil, nil, err
		}
	}
	return out, unknown, nil
}

// Evaluate is the value a cell holds.
func (v *Values) Evaluate(sheet string, row, col int) (grid.Cell, string, bool) {
	if v.full != nil {
		return v.full.Evaluate(sheet, row, col)
	}
	if v.sheetName(sheet) != nil {
		return grid.Cell{}, "no such sheet", false
	}
	return valueOnly(v.now.Get(row, col)), "", true
}

// EvalAt is Editor.EvalAt, over the cells as they are.
func (v *Values) EvalAt(sheet string, row, col int, text string) ([][]grid.Cell, string, bool) {
	if v.full != nil {
		return v.full.EvalAt(sheet, row, col, text)
	}
	if wb := v.like.calcWB; wb == nil || wb.Sheets[0] != v.now || len(wb.Formats) != len(v.formats) {
		v.like.calcWB = &grid.Workbook{Format: "xlsx", Formats: v.formats, Sheets: []*grid.Sheet{v.now}}
	}
	return v.like.EvalAt(sheet, row, col, text)
}

// What a sheet of values has none of.
func (v *Values) ReadsBeside(sheet string, all grid.Range, at int) bool { return false }
func (v *Values) References(sheet string) []string                      { return nil }
func (v *Values) Records() []Record                                     { return nil }

// What the full editor does.

func (v *Values) SetLike(sheet string, row, col, from int, x input.Value) error {
	return v.on(func(e *Editor) error { return e.SetLike(sheet, row, col, from, x) })
}

func (v *Values) InsertTableRows(sheet string, all grid.Range, at, n int) error {
	return v.on(func(e *Editor) error { return e.InsertTableRows(sheet, all, at, n) })
}

func (v *Values) DeleteTableRows(sheet string, all grid.Range, from, to int) error {
	return v.on(func(e *Editor) error { return e.DeleteTableRows(sheet, all, from, to) })
}

func (v *Values) CopyRange(from string, src grid.Range, to string, at grid.Range, o CopyOptions) (res RangeResult, err error) {
	err = v.on(func(e *Editor) error { res, err = e.CopyRange(from, src, to, at, o); return err })
	return res, err
}

// Fill is the full editor's, as CopyRange is.
func (v *Values) Fill(sheet string, start grid.Range, o FillOptions) (res FillResult, err error) {
	err = v.on(func(e *Editor) error { res, err = e.Fill(sheet, start, o); return err })
	return res, err
}

func (v *Values) MoveRange(from string, src grid.Range, to string, at grid.Range) (res RangeResult, err error) {
	err = v.on(func(e *Editor) error { res, err = e.MoveRange(from, src, to, at); return err })
	return res, err
}

func (v *Values) Unrecord(seqs []int) error {
	return v.on(func(e *Editor) error { return e.Unrecord(seqs) })
}

func (v *Values) CondFormats(sheet string) (cfs []CondFormat, err error) {
	err = v.on(func(e *Editor) error { cfs, err = e.CondFormats(sheet); return err })
	return cfs, err
}

func (v *Values) ClearCond(sheet string, r *grid.Range) (n CondCleared, err error) {
	err = v.on(func(e *Editor) error { n, err = e.ClearCond(sheet, r); return err })
	return n, err
}

func (v *Values) Validations(sheet string) (vs []Validation, err error) {
	err = v.on(func(e *Editor) error { vs, err = e.Validations(sheet); return err })
	return vs, err
}

func (v *Values) ClearValidation(sheet string, r *grid.Range) (n int, err error) {
	err = v.on(func(e *Editor) error { n, err = e.ClearValidation(sheet, r); return err })
	return n, err
}

func (v *Values) ViewOf(sheet string) (st ViewState, err error) {
	err = v.on(func(e *Editor) error { st, err = e.ViewOf(sheet); return err })
	return st, err
}

func (v *Values) Looks(sheet string, r grid.Range) (runs []LookRun, err error) {
	err = v.on(func(e *Editor) error { runs, err = e.Looks(sheet, r); return err })
	return runs, err
}
