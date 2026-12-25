package xlsx

import (
	"bytes"
	"slices"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// A sort of a held workbook, without the rows of its file: whole rows change places in
// memory, with the looks of their cells, and are the same rows as before. What sortPart
// does to a sheet's part, for the rows; what it refuses is refused here.

// thinSort is what a sort made of a sheet's rows.
type thinSort struct {
	rows  *thinRows
	data  []byte // the package without rows
	part  []byte // the sheet's part of it
	looks []lineLook
}

// sortRows sorts the looks of the rows as the cells were, and gives the cells reached;
// nil where the sort needs the file.
func (s *StreamEditor) sortRows(sheet string, r, used grid.Range, perm []int) (*thinSort, *CellSet, bool, error) {
	b := held(s.path)
	if s.facts == nil || s.st == nil || b == nil || b.thin == nil || b.thin.Why() != "" {
		return nil, nil, true, nil
	}
	rows, _, data, err := openThin(s.st, b.thin)
	if rows == nil {
		return nil, nil, true, err
	}
	out := &thinSort{rows: rows, data: data}
	p, _, err := openPkg(data)
	if err != nil {
		return nil, nil, true, err
	}
	if out.part, err = p.read(s.parts[sheet]); err != nil {
		return nil, nil, true, err
	}
	at := bytes.Index(out.part, []byte("<sheetData>"))
	t := rows.sheet(sheet)
	if at < 0 || t == nil {
		return nil, nil, true, nil
	}
	if lay := s.laid()[sheet]; lay == nil || lay.valueMeta {
		return nil, nil, false, nil
	}
	touched := &CellSet{}
	columnsReached(touched, out.part[:at], r, used)
	var ok bool
	out.looks, ok = t.sortedLooks(r, perm, touched)
	if !ok {
		return nil, nil, false, nil
	}
	return out, touched, true, nil
}

// sortedLooks are the looks of the rows once the cells of r are in a new order; the
// cells reached go into touched. False where a row of them has a look of its own: its
// cells would show it or not by where they are.
func (s *thinSheet) sortedLooks(r grid.Range, perm []int, touched *CellSet) ([]lineLook, bool) {
	was := s.looks
	look := func(row int) lineLook {
		if row <= len(was) {
			return was[row-1]
		}
		return lineLook{style: -1}
	}
	for row := r.R1; row <= min(r.R2, len(was)); row++ {
		if was[row-1].style >= 0 {
			return nil, false
		}
	}
	out := slices.Clone(was)
	var room []int32
	var mask []uint64
	for i, from := range perm {
		row, src := r.R1+i, r.R1+from
		to, l := look(row), look(src)
		cells := s.sh.Row(src)
		// What went there: cells that hold something, and those with a look.
		n := min(max(len(cells), len(l.cells)), r.C2)
		mask = append(mask[:0], make([]uint64, (n+63)/64)...)
		any := false
		for col := r.C1; col <= n; col++ {
			if col <= len(cells) && !cells[col-1].IsEmpty() || col <= len(l.cells) && l.cells[col-1] > 0 {
				mask[(col-1)/64] |= 1 << ((col - 1) % 64)
				any = true
			}
		}
		if any {
			touched.addRow(row, mask)
			touched.addRow(src, mask)
		}
		if row == src {
			continue
		}
		if r.C1 > 1 || len(l.cells) > r.C2 || len(to.cells) > r.C2 { // some of the row stays
			n := max(len(to.cells), min(len(l.cells), r.C2))
			if len(room) < n {
				room = make([]int32, max(n, 4096))
			}
			now := room[:n:n]
			room = room[n:]
			for c := range now {
				from := to.cells
				if c+1 >= r.C1 && c+1 <= r.C2 {
					from = l.cells
				}
				if now[c] = -1; c < len(from) {
					now[c] = from[c]
				}
			}
			for len(now) > 0 && now[len(now)-1] < 0 {
				now = now[:len(now)-1]
			}
			l.cells = now
		}
		if len(l.cells) == 0 && row > len(out) {
			continue
		}
		for len(out) < row {
			out = append(out, lineLook{style: -1})
		}
		out[row-1].cells = l.cells
	}
	return out, true
}

// put gives the sheet of a sort its rows.
func (o *rowsSorted) put(now *grid.Sheet) {
	t := o.thin.rows.sheet(o.sheet)
	t.touched, t.moved, t.looks, t.lent = true, true, o.thin.looks, false
	for row := o.r.R1; row <= min(o.r.R2, now.Rows()); row++ {
		t.sh.PutRow(row, now.Row(row))
	}
	own := func(row, col int, c *grid.Cell) {
		if c.Formula == "" {
			return
		}
		if !t.mark(row, ownCellsOf) {
			t.sh.OwnRowOf(&t.made, row, col)
			c = t.sh.At(row, col)
		}
		*c = grid.Cell{Formula: formula.FromFile(formula.ToFile(c.Formula)), Pending: true, Fmt: c.Fmt}
	}
	t.sh.Each(o.r, own)
}

// sortRows does what SortRange does cell by cell, where the rows are in memory and
// nothing in them needs more care: the rows change places, their formulas are written
// out as they read there, and the notes and links go after them.
func (e *Editor) sortRows(sheet string, r grid.Range, perm, to []int) (bool, error) {
	q, err := e.blockPut(sheet, pasteAll)
	if q == nil || q.s.restyled || len(e.regrown)+e.blanks.Len()+len(e.ownFmt)+len(e.asText) > 0 {
		return false, err
	}
	if ok, err := q.ready(); !ok {
		return false, err
	}
	for col := r.C1; col <= r.C2; col++ {
		if id, err := e.f.GetColStyle(sheet, grid.ColName(col)); err != nil || id != 0 {
			return false, err
		}
	}
	t, was, key := q.s, e.wb.Sheet(sheet), q.key
	touched := &CellSet{}
	looks, ok := t.sortedLooks(r, perm, touched)
	if !ok || was == nil {
		return false, nil
	}

	// The notes and links, by where they were; then the rows.
	cs, err := e.f.beside().GetComments(sheet)
	if err != nil {
		return false, err
	}
	goes, reached := map[[2]int]*taken{}, CellSet{}
	hold := func(row, col int) *taken {
		at := [2]int{r.R1 + to[row-r.R1], col}
		if goes[at] == nil {
			goes[at] = &taken{}
			reached.Add(at[0], at[1])
		}
		return goes[at]
	}
	for _, c := range cs {
		if row, col, ok := grid.ParseCell(c.Cell); ok && r.Contains(row, col) {
			hold(row, col).note = &c
		}
	}
	for _, l := range was.Links {
		if r.Contains(l.Row, l.Col) {
			hold(l.Row, l.Col).link = &l
		}
	}
	for row, col := range q.apart.All() {
		if r.Contains(row, col) {
			reached.Add(row, col)
		}
	}

	for row, col := range touched.All() {
		if e.changed.Has(key, row, col) {
			continue
		}
		if c := t.sh.At(row, col); c == nil || c.Formula == "" && (c.IsEmpty() || c.Kind == grid.Text && c.Text == "") {
			e.wasEmpty.Add(key, sheet, row, col)
		} else {
			e.wasEmpty.Drop(key, row, col)
		}
	}
	type carriedCell struct {
		row, col int
		was      *taken
		text     string
	}
	before, now := t.sh, t.sh.Share()
	const piece = 512
	carried := make([][]carriedCell, (len(perm)+piece-1)/piece)
	rows, own := make([][]grid.Cell, len(perm)), make([]bool, len(perm))
	sideBySideIn(len(carried), 1, func(from, end int) {
		for k := from; k < end; k++ {
			var made grid.Own
			for i := k * piece; i < min((k+1)*piece, len(perm)); i++ {
				row, src := r.R1+i, r.R1+perm[i]
				cells, there := before.Row(src), before.Row(row)
				plain := !slices.ContainsFunc(cells, func(c grid.Cell) bool { return c.Formula != "" })
				if r.C1 == 1 && len(cells) <= r.C2 && len(there) <= r.C2 && plain {
					rows[i] = cells
					continue
				}
				n := max(len(there), min(len(cells), r.C2))
				line := made.Cells(n)
				copy(line, there)
				for col := r.C1; col <= min(n, r.C2); col++ {
					c := grid.Cell{}
					if col <= len(cells) {
						c = cells[col-1]
					}
					if c.Formula != "" {
						text := formula.Shift(c.Formula, row-src, 0)
						file := formula.ToFile(text)
						h := &taken{}
						if x := was.At(src, col); x != nil {
							h.cell = e.wb.AsRead(was, src, col, x)
						}
						carried[k] = append(carried[k], carriedCell{row, col, h, text})
						c = grid.Cell{Formula: formula.FromFile(file), Pending: true, Unprefixed: len(formula.Unprefixed(file)) > 0, Fmt: c.Fmt}
					}
					line[col-1] = c
				}
				rows[i], own[i] = line, true
			}
		}
	})
	for i, cells := range rows {
		row := r.R1 + i
		now.PutRow(row, cells)
		t.mark(row, ownCellsOf|ownLooksOf)
		if t.own[row-1] &^= ownCellsOf | ownLooksOf; own[i] {
			t.own[row-1] |= ownCellsOf
		}
	}
	t.sh, t.looks, t.lent, t.touched, t.moved = now, looks, false, true, true
	t.long = max(t.long, r.R2)
	e.changed.JoinSheet(key, sheet, touched)
	e.edits++
	if touched.Any() {
		e.grow(sheet, before.Used().Intersect(r))
	}
	for _, some := range carried {
		for _, c := range some {
			e.carry(cellKey{key, c.row, c.col}, c.was, c.text)
		}
	}
	for row, col := range reached.All() {
		h := goes[[2]int{row, col}]
		if h == nil {
			h = &taken{}
		}
		if err := e.put(sheet, row, col, h, "", pasteWhat{notes: true, links: true}); err != nil {
			return true, err
		}
	}
	if !reached.Any() { // as put does for each cell: it leaves its mark in the sheet
		return true, e.f.beside().SetCellHyperLink(sheet, grid.CellName(r.R1, r.C1), "", "None")
	}
	return true, nil
}
