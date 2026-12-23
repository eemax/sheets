package xlsx

import (
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// The streaming editor's side of what new cells take from their neighbours
// (the rules are in looks.go). Rows of a sheet as opened are never held:
// what an edit needs of them is read when saving, in one pass up to the
// last row it asks for.

// rowSpec is a row inserted, or added to an Excel table: where its look
// comes from, in rows of the sheet as opened.
type rowSpec struct {
	src int // 0: no look
	// with are the rows whose borders it must share to keep its own (0: a
	// row without any).
	with []int
	// c1, c2: only these columns (a table's), without the row's height.
	// 0: the whole row.
	c1, c2 int
	level  int // how deep in groups a row inserted is (see outline.go)
}

// levelAttr is a new row's level, as its attribute.
func (sp *rowSpec) levelAttr() string {
	if sp.level == 0 {
		return ""
	}
	return ` outlineLevel="` + strconv.Itoa(sp.level) + `"`
}

func (s *StreamEditor) spec(sheet string, row int) *rowSpec {
	return s.specs[strings.ToLower(sheet)][row]
}

func (s *StreamEditor) setSpec(sheet string, row int, sp *rowSpec) {
	k := strings.ToLower(sheet)
	if s.specs == nil {
		s.specs = map[string]map[int]*rowSpec{}
	}
	if s.specs[k] == nil {
		s.specs[k] = map[int]*rowSpec{}
	}
	s.specs[k][row] = sp
}

// between is the look of rows put between rows up and down of a sheet as
// it is now: up's, with the borders both have. false when the full editor
// has to work it out.
func (s *StreamEditor) between(sheet string, up, down int) (*rowSpec, bool) {
	out := &rowSpec{}
	if up >= 1 {
		if sp := s.spec(sheet, up); sp != nil {
			if sp.c2 > 0 {
				return nil, false
			}
			out.src, out.with = sp.src, append(out.with, sp.with...)
		} else if r, ok := s.rowThen(sheet, up); ok {
			out.src = r
		}
	}
	if out.src == 0 {
		return out, true
	}
	if sp := s.spec(sheet, down); sp != nil {
		if sp.c2 > 0 {
			return nil, false
		}
		out.with = append(append(out.with, sp.src), sp.with...)
	} else if r, ok := s.rowThen(sheet, down); ok {
		out.with = append(out.with, r)
	}
	return out, true
}

// levelAt is a row's level in the sheet's groups as it is now, and folded
// tells whether a row of from..to is marked as summing up a folded one.
func (s *StreamEditor) levelAt(sheet string, row int) int {
	if sp := s.spec(sheet, row); sp != nil && sp.c2 == 0 {
		return sp.level
	}
	if r, ok := s.rowThen(sheet, row); ok && r > 0 {
		return s.wb.Sheet(sheet).Outline.LevelOf(false, r)
	}
	return 0
}

func (s *StreamEditor) folded(sheet string, from, to int) bool {
	for _, r := range s.wb.Sheet(sheet).Outline.FoldedRows {
		if now, ok := s.rowNow(sheet, r); ok && now >= from && now <= to {
			return true
		}
	}
	return false
}

// moveSpecs moves the rows' looks past a change of rows.
func (s *StreamEditor) moveSpecs(sheet string, move func(r, c int) (int, int, bool)) {
	k := strings.ToLower(sheet)
	if len(s.specs[k]) == 0 {
		return
	}
	out := map[int]*rowSpec{}
	for r, sp := range s.specs[k] {
		if now, _, ok := move(r, 1); ok {
			out[now] = sp
		}
	}
	s.specs[k] = out
}

// lookAppended is Editor.lookAppended.
func (s *StreamEditor) lookAppended(sheet string, body grid.Range, n int) {
	if s.appended == nil {
		s.appended = map[string]grid.Range{}
	}
	s.appended[strings.ToLower(sheet)] = grid.Range{R1: body.R2 + 1, C1: body.C1, R2: body.R2 + n, C2: body.C2}
	if s.spec(sheet, body.R2+1) != nil {
		return
	}
	for _, t := range s.tablesNow(sheet) {
		if !t.holds(body.R2, body.C1) {
			continue
		}
		if sp, ok := s.between(sheet, body.R2, body.R2+n+1); ok {
			sp.c1, sp.c2 = t.ref.C1, t.ref.C2
			for r := body.R2 + 1; r <= body.R2+n; r++ {
				s.setSpec(sheet, r, sp)
			}
		}
		return
	}
}

// newLooks are the looks of a sheet's new rows and cells written.
type newLooks struct {
	styles map[[2]int]string // the style each written cell takes, where it changes
	// cells are the cells of new rows that hold a look and nothing else,
	// and rows new rows' own attributes.
	cells map[[2]int]*streamCell
	rows  map[int]string
}

// specLook works out one row look: its cells' styles and its own.
func (x *xfs) specLook(pl *partLooks, sp *rowSpec) (cells map[int]int, attrs string) {
	cells = map[int]int{}
	rl := pl.rows[sp.src]
	if sp.src == 0 {
		return cells, ""
	}
	shave := func(id, col int) int {
		for _, w := range sp.with {
			id = x.shave(id, pl.at(w, col))
		}
		return id
	}
	if sp.c2 > 0 {
		for c := sp.c1; c <= sp.c2; c++ {
			if id := pl.at(sp.src, c); id != 0 && !x.isPlain(id) {
				cells[c] = shave(id, c)
			}
		}
		return cells, ""
	}
	if rl == nil {
		rl = &rowLook{style: -1}
	}
	for _, c := range rl.columns() {
		if id := pl.at(sp.src, c); id != 0 {
			cells[c] = shave(id, c)
		} else if rl.style > 0 || pl.col(c) != 0 {
			cells[c] = x.plain()
		}
	}
	// Where the row has no cell it shows its column's look, borders and all:
	// a cell is needed where the row below does not have the same ones.
	for _, w := range sp.with {
		for _, c := range pl.rows[w].columns() {
			if _, ok := cells[c]; ok || rl.style > 0 {
				continue
			}
			if id := pl.col(c); id != 0 {
				if _, own := rl.cells[c]; !own && shave(id, c) != id {
					cells[c] = shave(id, c)
				}
			}
		}
	}
	if rl.style > 0 {
		id := rl.style
		for _, w := range sp.with {
			under := 0
			if wl := pl.rows[w]; wl != nil {
				under = max(wl.style, 0)
			}
			id = x.shave(id, under)
		}
		attrs = ` s="` + strconv.Itoa(id) + `" customFormat="1"`
	}
	if rl.height != "" {
		attrs += ` ht="` + rl.height + `" customHeight="1"`
	}
	return cells, attrs
}

// plain tells whether none of the rows wanted has a look.
func (p *partLooks) plain(want map[int]bool) bool {
	for _, c := range p.cols {
		if c.style != 0 {
			return false
		}
	}
	for r := range want {
		rl := p.rows[r]
		if rl == nil {
			continue
		}
		if rl.style > 0 || rl.height != "" {
			return false
		}
		for _, s := range rl.cells {
			if s != 0 {
				return false
			}
		}
	}
	return true
}

// formatted tells whether a value written carries a format.
func formatted(edits map[[2]int]*streamCell) bool {
	for _, e := range edits {
		for _, f := range e.fmts {
			if f.Kind != grid.General {
				return true
			}
		}
	}
	return false
}

// readLooks reads the looks of rows of a sheet as opened.
func (s *StreamEditor) readLooks(sheet string, want map[int]bool) (*partLooks, error) {
	if want == nil {
		want = map[int]bool{}
	}
	if s.facts != nil && s.facts.slow == "" {
		if l := s.facts.looks[strings.ToLower(sheet)]; l != nil {
			return l.rowsOf(want), nil
		}
	}
	return s.p.looks(s.parts[sheet], want)
}

// inherited is Editor.inherited: cur are the styles so far of the cells
// written.
func (s *StreamEditor) inherited(x *xfs, sh *grid.Sheet, pl *partLooks, cur map[[2]int]int, pos [2]int, few, formula bool) (int, ApartKind) {
	if pos[0] == 1 {
		return 0, ""
	}
	k := strings.ToLower(sh.Name)
	if took, ok := s.typed[cellKey{k, pos[0] - 1, pos[1]}]; ok {
		c := s.edits[k][[2]int{pos[0] - 1, pos[1]}]
		above := c != nil && c.v.Formula != ""
		return x.under(max(took, 0), formula, above), underApart(s.beyond[cellKey{k, pos[0] - 1, pos[1]}], formula, above)
	}
	return x.inheritLook(few, formula, func(up int) (above, bool) {
		row := pos[0] - up
		if row < 1 {
			return above{}, false
		}
		if _, ok := s.typed[cellKey{k, row, pos[1]}]; ok {
			return above{}, false
		}
		r, ok := s.rowThen(sh.Name, row)
		if !ok {
			return above{}, false
		}
		c := sh.Get(r, pos[1])
		id, ok := cur[[2]int{row, pos[1]}]
		if !ok {
			id = pl.at(r, pos[1])
		}
		formula := c.Formula != ""
		if w := s.edits[k][[2]int{row, pos[1]}]; ok && w != nil { // written before this one
			formula = w.v.Formula != ""
		}
		kind := rowKind(sh, r, grid.MaxCols)
		return above{style: id, blank: c.IsEmpty(), data: kind == rowData, empty: kind == rowEmptyKind, formula: formula}, true
	})
}

// wroteBelow tells whether rows a table is to take in were written before,
// so that their cells' looks have to be worked out again: the full editor
// does. Not when they were inserted, and have the look of the row above.
func (s *StreamEditor) wroteBelow(sheet string, body grid.Range, n int) bool {
	if s.spec(sheet, body.R2+1) != nil {
		return false
	}
	for pos := range s.edits[strings.ToLower(sheet)] {
		if pos[0] > body.R2 && pos[0] <= body.R2+n {
			return true
		}
	}
	return false
}

// typedCells hands the cells written over to the full editor, which has
// opened the file with them.
func (s *StreamEditor) typedCells(e *Editor) map[cellKey]*typedCell {
	out := map[cellKey]*typedCell{}
	for k, took := range s.typed {
		if c := s.edits[k.sheet][[2]int{k.row, k.col}]; c != nil {
			tc := &typedCell{was: s.own[k], took: took, v: c.v, fmts: c.fmts, beyond: s.beyond[k]}
			if sh := e.wb.Sheet(k.sheet); sh != nil {
				tc.style, _ = e.styleAt(sh.Name, k.row, k.col)
			}
			out[k] = tc
		}
	}
	return out
}

// noteLooks notes the cells written whose number format is not their
// column's. The full editor, taking over, does it for the cells handed over.
func (s *StreamEditor) noteLooks(sh *grid.Sheet, edits map[[2]int]*streamCell, code func(row, col int) string) {
	if s.laysOut {
		return
	}
	n := newCells{sheet: sh.Name, cells: map[[2]int]bool{}, code: code}
	for pos, e := range edits {
		if e.fresh && !e.v.IsEmpty() {
			n.cells[pos] = true
		}
	}
	n.was = s.openedAt(sh)
	n.kind = func(row int) int {
		r, ok := s.rowThen(sh.Name, row)
		if !ok {
			return rowEmptyKind
		}
		return rowKind(sh, r, grid.MaxCols)
	}
	n.text = func(row, col int) bool { return textIn(s.res, sh.Name, row, col, edits[[2]int{row, col}].v) }
	s.looks = append(s.looks, n.unlike(s.wb)...)
}

// openedAt is a cell as the sheet was opened, by where it is now.
func (s *StreamEditor) openedAt(sh *grid.Sheet) func(row, col int) (*grid.Cell, bool) {
	return func(row, col int) (*grid.Cell, bool) {
		r, ok := s.rowThen(sh.Name, row)
		if !ok {
			return nil, false
		}
		c := sh.Get(r, col)
		return &c, true
	}
}

// styled is recorded styling, and the cells of a sheet it is over now.
type styled struct {
	look  Look
	areas []grid.Range
}
