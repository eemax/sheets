package xlsx

import (
	"archive/zip"
	"bytes"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// The full editor's side of what new cells take from their neighbours (the
// rules are in looks.go).

// typedCell is a cell the session wrote that was empty: the look it took
// from its column (-1: none), what it holds, the formats of the values
// written to it, in order, and the style they left it.
type typedCell struct {
	was   int // its style before
	took  int
	v     input.Value
	fmts  []grid.Format
	style int
	// beyond is what of the look it took Excel would not give.
	beyond ApartKind
}

// newLine is a row or column the session inserted, or added to an Excel
// table: its cells' looks are settled, and what it has of its own.
type newLine struct {
	cols   int     // how far its cells go
	height float64 // 0: none set
	style  int
	whole  bool // inserted, not added to a table
}

func (e *Editor) xfsNow() *xfs {
	if e.xf == nil {
		e.xf = newXfs(e.f.beside())
		e.xf.values = e.values
	}
	return e.xf
}

// then is the cell of the workbook as opened that a cell now is; false for
// one inserted since, or one that moved some other way.
func (e *Editor) then(sheet string, row, col int) (*grid.Sheet, int, int, bool) {
	for i := len(e.lineOps) - 1; i >= 0; i-- {
		op := e.lineOps[i]
		switch {
		case op.Move:
			return nil, 0, 0, false
		case op.Rename != "" && strings.EqualFold(op.Rename, sheet):
			sheet = op.Sheet
			continue
		case op.Rename != "" || !strings.EqualFold(op.Sheet, sheet):
			continue
		case op.Gone:
			return nil, 0, 0, false
		}
		if op.R2 > 0 && (row < op.R1 || row > op.R2) || op.C2 > 0 && (col < op.C1 || col > op.C2) {
			continue
		}
		at := &row
		if op.Cols {
			at = &col
		}
		switch {
		case op.N > 0 && *at >= op.At+op.N:
			*at -= op.N
		case op.N > 0 && *at >= op.At:
			return nil, 0, 0, false
		case op.N < 0 && *at >= op.At:
			*at -= op.N
		}
	}
	s := e.wb.Sheet(sheet)
	return s, row, col, s != nil
}

// rowsAsOpened are the rows of a sheet as opened with a style or height of
// their own.
func (e *Editor) rowsAsOpened(sheet string) map[int]*rowLook {
	if rows, ok := e.rowLooks[sheet]; ok {
		return rows
	}
	if e.rowLooks == nil {
		e.rowLooks = map[string]map[int]*rowLook{}
	}
	rows := map[int]*rowLook{}
	if e.thin != nil {
		rows = e.thin.rowsOpened(sheet)
	} else if e.data != nil {
		if p, parts, err := openPkg(e.data); err == nil {
			if zf := p.files[strings.ToLower(parts[sheet])]; zf != nil {
				if r, err := zf.Open(); err == nil {
					if pl, err := readLooks(r, nil); err == nil {
						rows = pl.rows
					}
					r.Close()
				}
			}
		}
	}
	e.rowLooks[sheet] = rows
	return rows
}

// lineOwn is what a row has of its own, and how far its styled cells go.
func (e *Editor) lineOwn(sheet string, row int) newLine {
	if nl, ok := e.newRows[keyOf(sheet, row, 0)]; ok {
		return nl
	}
	nl := newLine{cols: e.used(sheet).C2}
	s, r, _, ok := e.then(sheet, row, 1)
	if !ok {
		return nl
	}
	if lay := e.layouts[s.Name]; lay != nil {
		if e.styledTo == nil {
			e.styledTo = map[string]map[int]int{}
		}
		to := e.styledTo[s.Name]
		if to == nil {
			to = map[int]int{}
			for _, c := range lay.styledCells() {
				to[c.R1] = max(to[c.R1], c.C2)
			}
			e.styledTo[s.Name] = to
		}
		// The columns inserted since may have put them further right, or
		// stand there themselves.
		last := to[r]
		for _, op := range e.lineOps {
			if op.Cols && op.N > 0 {
				last += op.N
			}
		}
		nl.cols = min(max(nl.cols, last), grid.MaxCols)
	}
	if rl := e.rowsAsOpened(s.Name)[r]; rl != nil {
		nl.height, _ = strconv.ParseFloat(rl.height, 64)
		nl.style = max(rl.style, 0)
	}
	return nl
}

func (e *Editor) styleAt(sheet string, row, col int) (int, error) {
	return e.f.GetCellStyle(sheet, grid.CellName(row, col))
}

// lookRows gives rows at..at+n-1, over columns c1..c2 (all, when c2 is 0),
// the look of row src, between it and the row below them.
func (e *Editor) lookRows(sheet string, src, at, n, c1, c2 int) error {
	whole := c2 == 0
	own := newLine{}
	last := e.lastRow(sheet)
	if src >= 1 && src <= last {
		own = e.lineOwn(sheet, src)
	}
	if whole {
		c1, c2 = 1, own.cols
		own.whole = true
	} else {
		own = newLine{cols: c2}
	}
	x := e.xfsNow()
	below := at + n
	if own.style > 0 {
		under := 0
		if below <= last {
			under = e.lineOwn(sheet, below).style
		}
		own.style = x.shave(own.style, under)
		if err := e.f.SetRowStyle(sheet, at, at+n-1, own.style); err != nil {
			return err
		}
	}
	for col := c1; col <= c2 && src >= 1 && src <= last; col++ {
		id, err := e.styleAt(sheet, src, col)
		if err != nil {
			return err
		}
		if id == 0 || !whole && x.isPlain(id) {
			continue
		}
		under := 0
		if tc := e.typed[keyOf(sheet, below, col)]; tc != nil {
			under = tc.was
		} else if below <= last {
			under, err = e.styleAt(sheet, below, col)
		} else {
			under, err = e.f.GetColStyle(sheet, grid.ColName(col)) // a row the file does not have
		}
		if err != nil {
			return err
		}
		id = x.shave(id, under)
		if whole {
			if err := e.setCellStyle(sheet, grid.CellName(at, col), grid.CellName(at+n-1, col), id); err != nil {
				return err
			}
			continue
		}
		for r := at; r < at+n; r++ {
			if s, r0, c0, ok := e.then(sheet, r, col); ok && s != nil && e.typed[keyOf(sheet, r, col)] == nil {
				if was := s.Get(r0, c0); !was.IsEmpty() {
					continue // a cell of the file's keeps its own
				}
			}
			if tc := e.typed[keyOf(sheet, r, col)]; tc != nil {
				tc.took = id
			}
			cell := grid.CellName(r, col)
			if err := e.setCellStyle(sheet, cell, cell, id); err != nil {
				return err
			}
		}
	}
	if e.newRows == nil {
		e.newRows = map[cellKey]newLine{}
	}
	for r := at; r < at+n; r++ {
		if own.height > 0 {
			if err := e.f.SetRowHeight(sheet, r, own.height); err != nil {
				return err
			}
		}
		e.newRows[keyOf(sheet, r, 0)] = own
	}
	return nil
}

// lastRow is the last row of a sheet with a cell or look of its own, or a
// little past it.
func (e *Editor) lastRow(sheet string) int {
	last := e.used(sheet).R2
	grow := 0
	for _, op := range e.lineOps {
		if !op.Cols && op.N > 0 {
			grow += op.N
		}
	}
	for name, lay := range e.layouts {
		if lay != nil && strings.EqualFold(name, sheet) {
			for _, c := range lay.styledCells() {
				last = max(last, c.R1+grow)
			}
			for _, r := range lay.rows {
				last = max(last, r+grow)
			}
		}
	}
	return min(last, grid.MaxRows)
}

// setPlain gives the cells of r no look, where their row or column has one.
func (e *Editor) setPlain(sheet string, r grid.Range) error {
	if r.Rows() > 10000 { // whole columns, whole rows: as far as the sheet goes
		r.R2 = min(r.R2, e.lastRow(sheet))
	}
	if r.Cols() > 1000 {
		r.C2 = min(r.C2, e.used(sheet).C2)
	}
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			if id, err := e.styleAt(sheet, row, col); err != nil || id == 0 {
				if err != nil {
					return err
				}
				continue
			}
			cell := grid.CellName(row, col)
			if err := e.setCellStyle(sheet, cell, cell, e.xfsNow().plain()); err != nil {
				return err
			}
		}
	}
	return nil
}

// hasWidth tells whether a column has a width of its own.
func (e *Editor) hasWidth(sheet string, col int) (bool, error) {
	ws, err := e.worksheet(sheet)
	if err != nil {
		return false, err
	}
	cols := ws.FieldByName("Cols")
	if cols.IsNil() {
		return false, nil
	}
	list := cols.Elem().FieldByName("Col")
	for i := 0; i < list.Len(); i++ {
		c := list.Index(i)
		if col >= int(c.FieldByName("Min").Int()) && col <= int(c.FieldByName("Max").Int()) {
			// One written without customWidth is the default, measured.
			return !c.FieldByName("Width").IsNil() && c.FieldByName("CustomWidth").Bool(), nil
		}
	}
	return false, nil
}

// lookCols gives columns at..at+n-1 the look and width of the column left
// of them.
func (e *Editor) lookCols(sheet string, at, n int) error {
	if at == 1 {
		return nil
	}
	left, right := grid.ColName(at-1), grid.ColName(at+n)
	first, lastCol := grid.ColName(at), grid.ColName(at+n-1)
	x := e.xfsNow()
	own, err := e.f.GetColStyle(sheet, left)
	if err != nil {
		return err
	}
	past := at+n > grid.MaxCols // no column is right of them
	if own > 0 {
		next := 0
		if !past {
			if next, err = e.f.GetColStyle(sheet, right); err != nil {
				return err
			}
		}
		if err := e.f.SetColStyle(sheet, first+":"+lastCol, x.shave(own, next)); err != nil {
			return err
		}
	}
	if set, err := e.hasWidth(sheet, at-1); err != nil {
		return err
	} else if set {
		w, err := e.f.GetColWidth(sheet, left)
		if err != nil {
			return err
		}
		if err := e.f.SetColWidth(sheet, first, lastCol, w); err != nil {
			return err
		}
	}
	// Cells, in runs of rows alike.
	from, run := 0, 0
	put := func(to int) error {
		if run == 0 && own == 0 || from == 0 {
			return nil
		}
		return e.setCellStyle(sheet, grid.CellName(from, at), grid.CellName(to, at+n-1), run)
	}
	last := e.lastRow(sheet)
	for r := 1; r <= last; r++ {
		id, err := e.styleAt(sheet, r, at-1)
		if err != nil {
			return err
		}
		if id != 0 {
			with := 0
			if !past {
				if with, err = e.styleAt(sheet, r, at+n); err != nil {
					return err
				}
			}
			id = x.shave(id, with)
		}
		if from == 0 || id != run {
			if err := put(r - 1); err != nil {
				return err
			}
			from, run = r, id
		}
	}
	return put(last)
}

// typedLook gives a cell the style it takes as a value is written to it: its
// own; when it had none and was empty, its column's (see xfs.inheritLook);
// with the value's number format, when that is of another kind. first says
// the session had not written a value to it.
func (e *Editor) typedLook(sheet string, row, col int, v input.Value, first bool) error {
	cell := grid.CellName(row, col)
	k := keyOf(sheet, row, col)
	cur, err := e.f.GetCellStyle(sheet, cell)
	if err != nil {
		return err
	}
	id := cur
	own := cur
	if e.xfsNow().isPlain(cur) { // said so, under a column that has a look
		own = 0
	}
	tc := e.typed[k]
	if tc == nil && first && e.wasEmpty.has(k) && !v.IsEmpty() {
		took, beyond := -1, ApartKind("")
		if _, ok := e.newRows[keyOf(sheet, row, 0)]; ok || e.settled[keyOf(sheet, row, 0)] {
			if cur != 0 {
				took = cur
			}
		} else if own == 0 {
			var look int
			if look, beyond = e.inherited(sheet, row, col, v.Formula != ""); look != 0 {
				id, took = look, look
			}
		}
		if e.typed == nil {
			e.typed = map[cellKey]*typedCell{}
		}
		tc = &typedCell{was: own, took: took, beyond: beyond}
		e.typed[k] = tc
	}
	if text, ok := e.xfsNow().textUnder(id, v, e.wb.Date1904); ok {
		e.noteText(sheet, row, col, v, text)
		v = text
		if err := setText(e.f, sheet, cell, v.Text); err != nil {
			return err
		}
	}
	if !e.filling {
		id = e.xfsNow().undated(id, v)
	}
	if id, err = e.xfsNow().typed(id, v.Fmt, e.withNumFmt); err != nil {
		return err
	}
	if tc != nil {
		tc.v, tc.fmts, tc.style = v, append(tc.fmts, v.Fmt), id
	}
	if s := e.wb.Sheet(sheet); s == nil || e.structural || !heldAlready(s.Get(row, col), v) {
		e.noteOwn(k, v, cur, id)
	}
	if id == cur {
		return nil
	}
	return e.setCellStyle(sheet, cell, cell, id)
}

// inherited is the look a cell just below others takes, and what of it
// Excel would not give.
func (e *Editor) inherited(sheet string, row, col int, formula bool) (int, ApartKind) {
	if row == 1 {
		return 0, ""
	}
	up := keyOf(sheet, row-1, col)
	if tc := e.typed[up]; tc != nil {
		// written in this session: as it took
		return e.xfsNow().under(max(tc.took, 0), formula, tc.v.Formula != ""), underApart(tc.beyond, formula, tc.v.Formula != "")
	}
	a, ok := e.appended[strings.ToLower(sheet)]
	few := ok && a.Contains(row, col)
	if id, err := e.styleAt(sheet, row-1, col); err != nil || !few && e.xfsNow().isPlain(id) {
		return 0, ""
	}
	return e.xfsNow().inheritLook(few, formula, func(k int) (above, bool) {
		if row-k < 1 {
			return above{}, false
		}
		if _, ok := e.typed[keyOf(sheet, row-k, col)]; ok {
			return above{}, false
		}
		s, r, c, ok := e.then(sheet, row-k, col)
		if !ok {
			return above{}, false
		}
		id, err := e.styleAt(sheet, row-k, col)
		was := s.Get(r, c)
		kind := rowKind(s, r, grid.MaxCols)
		return above{style: id, blank: was.IsEmpty(), data: kind == rowData, empty: kind == rowEmptyKind, formula: e.formulaNow(sheet, row-k, col) != ""}, err == nil
	})
}

// setCellStyle gives cells a format. A file without a styles part has none to
// give, and its cells are plain already; excelize refuses 0 there.
func (e *Editor) setCellStyle(sheet, from, to string, id int) error {
	if id == 0 && !e.xfsNow().ok(0) {
		return nil
	}
	return e.f.SetCellStyle(sheet, from, to, id)
}

// withNumFmt is format cur with another number format.
func (e *Editor) withNumFmt(cur int, code string) (int, error) {
	key := strconv.Itoa(cur) + "|" + code
	if id, ok := e.styles[key]; ok {
		return id, nil
	}
	st, err := CellStyle(e.f.beside(), cur)
	if err != nil {
		return 0, err
	}
	st.NumFmt, st.DecimalPlaces, st.CustomNumFmt = 0, nil, &code
	normalizeFill(st)
	id, err := e.f.NewStyle(st)
	if err != nil {
		return 0, err
	}
	e.styles[key] = id
	return id, nil
}

// lookAppended notes n rows added right below a table whose data is body:
// in an Excel table they take the last row's look, as Excel's do; else each
// cell takes its column's when it is written.
func (e *Editor) lookAppended(sheet string, body grid.Range, n int) error {
	if e.appended == nil {
		e.appended = map[string]grid.Range{}
	}
	e.appended[strings.ToLower(sheet)] = grid.Range{R1: body.R2 + 1, C1: body.C1, R2: body.R2 + n, C2: body.C2}
	if _, ok := e.newRows[keyOf(sheet, body.R2+1, 0)]; ok {
		return nil // inserted: they have it
	}
	for _, t := range e.tablesOn(sheet) {
		if t.holds(body.R2, body.C1) {
			return e.lookRows(sheet, body.R2, body.R2+1, n, t.ref.C1, t.ref.C2)
		}
	}
	return nil
}

// moveLooks moves what the session notes of new rows and cells' looks
// where an edit of lines puts them.
func (e *Editor) moveLooks(target string, cols bool, move func(r, c int) (int, int, bool)) {
	mine := strings.ToLower(target)
	typed := map[cellKey]*typedCell{}
	for k, v := range e.typed {
		if k.sheet == mine {
			r, c, ok := move(k.row, k.col)
			if !ok {
				continue
			}
			k.row, k.col = r, c
		}
		typed[k] = v
	}
	e.typed = typed
	if cols {
		return
	}
	rows := map[cellKey]newLine{}
	for k, v := range e.newRows {
		if k.sheet == mine {
			r, _, ok := move(k.row, 1)
			if !ok {
				continue
			}
			k.row = r
		}
		rows[k] = v
	}
	e.newRows = rows
	settled := map[cellKey]bool{}
	for k := range e.settled {
		if k.sheet == mine {
			r, _, ok := move(k.row, 1)
			if !ok {
				continue
			}
			k.row = r
		}
		settled[k] = true
	}
	e.settled = settled
	delete(e.appended, mine)
}

// openPkg reads a package's parts: its sheets' parts by name.
func openPkg(data []byte) (*pkg, map[string]string, error) {
	if bytes.HasPrefix(data, oleMagic) {
		return nil, nil, errCompound
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, nil, err
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, zf := range zr.File {
		p.files[strings.ToLower(zf.Name)] = zf
	}
	_, _, parts, err := p.workbookParts()
	return p, parts, err
}
