package xlsx

// RowLooks is how a row's cells look, all of them: two rows of one Sight with the same
// look alike, column by column.
type RowLooks struct {
	own, above, below kindOfRow // those beside it where a table's lines depend on them
	tables            [2]rowInTable
}

type kindOfRow struct {
	kind  uint32 // one more than its number; 0: no cells
	style int32
}

// rowInTable is what LookAt asks of a row in a table, but for its cells.
type rowInTable struct {
	table int32 // one more than its number
	place uint8
}

// RowLooks gives that of a row; false where it cannot be told so.
func (s *Sight) RowLooks(sheet string, row int) (RowLooks, bool) {
	sh := s.Sheet(sheet)
	if sh == nil {
		return RowLooks{}, true
	}
	kind := func(row int) kindOfRow {
		if r := sh.cells.row(row); r != nil {
			return kindOfRow{r.kind + 1, r.style}
		}
		return kindOfRow{0, -1}
	}
	out, n := RowLooks{own: kind(row)}, 0
	for i := range sh.tables {
		t := &sh.tables[i]
		if row < t.ref.R1 || row > t.ref.R2 {
			continue
		}
		if n == len(out.tables) {
			return RowLooks{}, false
		}
		out.tables[n] = rowInTable{int32(i + 1), t.place(row)}
		n++
	}
	if n > 0 {
		out.above, out.below = kind(row-1), kind(row+1)
	}
	return out, true
}

// place tells rows apart that at gives another look.
func (t *tableLaid) place(row int) uint8 {
	data := row - t.ref.R1 - t.headers
	out := uint8(3 + data&1)
	switch {
	case data < 0:
		out = 0
	case t.totals > 0 && row == t.ref.R2:
		out = 1
	case data == 0:
		out = 2
	}
	if row == t.ref.R2 {
		out |= 8
	}
	return out
}
