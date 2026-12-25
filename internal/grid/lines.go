package grid

import "slices"

// Changing a sheet whose rows others hold too: a program keeps the versions of a
// workbook, and most of their rows are the same ones. Share gives a sheet with a list
// of rows of its own; a row is made its own before a cell of it is set, or is put in
// another's place whole.

// Share gives the sheet with a list of rows of its own, whose cells are those of s:
// OwnRow comes before a cell is set.
func (s *Sheet) Share() *Sheet {
	c := *s
	c.rows, c.lent = slices.Clone(s.rows), false
	c.ownLists()
	return &c
}

// Lend is Share of a sheet that is not changed any more, as those of a version are: the
// list of its rows is copied once one of them is changed, which most acts do in no sheet.
func (s *Sheet) Lend() *Sheet {
	c := *s
	c.lent = true
	c.ownLists()
	return &c
}

// OwnList has the sheet hold the list of its rows alone. All that changes the list does so
// first; work side by side has it done before.
func (s *Sheet) OwnList() {
	if s.lent {
		s.rows, s.lent = slices.Clone(s.rows), false
	}
}

// OwnRow has the sheet hold the cells of a row alone.
func (s *Sheet) OwnRow(row int) {
	if row >= 1 && row <= len(s.rows) {
		s.OwnList()
		s.rows[row-1] = slices.Clone(s.rows[row-1])
	}
}

// Rows made anew one after another take their cells of Own, which makes many at a time
// once there are some.
type Own struct {
	room []Cell
	made int
}

// OwnRowOf is OwnRow with room for the cells to column col.
func (s *Sheet) OwnRowOf(own *Own, row, col int) {
	if row < 1 || row > len(s.rows) {
		return
	}
	s.OwnList()
	was := s.rows[row-1]
	now := own.Cells(max(len(was), col))[:len(was)]
	copy(now, was)
	s.rows[row-1] = now
}

// Cells makes room for n cells.
func (o *Own) Cells(n int) []Cell {
	if len(o.room) < n {
		o.room = make([]Cell, max(n, min(o.made, Room)))
	}
	out := o.room[:n:n]
	o.room = o.room[n:]
	o.made += n
	return out
}

// PutRow has a row be these cells, which another sheet may hold too.
func (s *Sheet) PutRow(row int, cells []Cell) {
	if len(cells) == 0 && row > len(s.rows) {
		return
	}
	s.OwnList()
	for len(s.rows) < row {
		s.rows = append(s.rows, nil)
	}
	s.rows[row-1] = cells
	s.maxCol = max(s.maxCol, len(cells))
}

// PutRows puts n empty rows before row at, and TakeRows takes rows from..to out: the
// cells alone, not what the sheet says of its rows.
func (s *Sheet) PutRows(at, n int) {
	if at <= len(s.rows) {
		s.OwnList()
		s.rows = slices.Insert(s.rows, at-1, make([][]Cell, n)...)
	}
}

func (s *Sheet) TakeRows(from, to int) {
	if from <= len(s.rows) {
		s.OwnList()
		s.rows = slices.Delete(s.rows, from-1, min(to, len(s.rows)))
	}
}

// PutCols puts n empty columns before column at in the rows of a sheet, and TakeCols
// takes columns from..to out. Rows that reach so far are made anew; each does a part
// of the rows, for work side by side: from is the first, to the last of them.
func (s *Sheet) PutCols(at, n, from, to int) {
	s.eachAnew(from, to, func(row []Cell) int {
		if len(row) < at {
			return -1
		}
		return len(row) + n
	}, func(now, row []Cell) {
		copy(now, row[:at-1])
		copy(now[at-1+n:], row[at-1:])
	})
}

func (s *Sheet) TakeCols(c1, c2, from, to int) {
	s.eachAnew(from, to, func(row []Cell) int {
		if len(row) < c1 {
			return -1
		}
		return c1 - 1 + max(len(row)-c2, 0)
	}, func(now, row []Cell) {
		copy(now, row[:c1-1])
		if len(row) > c2 {
			copy(now[c1-1:], row[c2:])
		}
	})
}

func (s *Sheet) eachAnew(from, to int, size func(row []Cell) int, fill func(now, row []Cell)) {
	s.OwnList()
	var room []Cell
	for i := max(from, 1) - 1; i < min(to, len(s.rows)); i++ {
		n := size(s.rows[i])
		switch {
		case n < 0:
			continue
		case n == 0:
			s.rows[i] = nil
			continue
		case len(room) < n:
			room = make([]Cell, max(n, min(Room, (min(to, len(s.rows))-i)*n)))
		}
		now := room[:n:n]
		fill(now, s.rows[i])
		s.rows[i], room = now, room[n:]
	}
}

// PutRun has line n be in runs, or not: runs stay apart and in order. They are the
// caller's own.
func PutRun(runs []Run, n int, in bool) []Run {
	i, there := slices.BinarySearchFunc(runs, n, func(r Run, n int) int {
		switch {
		case r.To < n:
			return -1
		case r.From > n:
			return 1
		}
		return 0
	})
	if there == in {
		return runs
	}
	if in {
		before, after := i > 0 && runs[i-1].To == n-1, i < len(runs) && runs[i].From == n+1
		switch {
		case before && after:
			runs[i-1].To = runs[i].To
			return slices.Delete(runs, i, i+1)
		case before:
			runs[i-1].To = n
		case after:
			runs[i].From = n
		default:
			return slices.Insert(runs, i, Run{n, n})
		}
		return runs
	}
	switch r := runs[i]; {
	case r.From == r.To:
		return slices.Delete(runs, i, i+1)
	case r.From == n:
		runs[i].From = n + 1
	case r.To == n:
		runs[i].To = n - 1
	default:
		runs[i].To = n - 1
		return slices.Insert(runs, i+1, Run{n + 1, r.To})
	}
	return runs
}

// MoveLines moves the lines runs name: n lines put in before line at, or, where n is
// less than 0, those from at on taken out.
func MoveLines(runs []Run, at, n int) []Run {
	var out []Run
	for _, r := range runs {
		for _, p := range movedLines(r.From, r.To, at, n) {
			out = AddRun(out, p.From, p.To)
		}
	}
	return out
}

// movedLines are lines from..to after n lines were put in before at, or taken out from it.
func movedLines(from, to, at, n int) []Run {
	switch {
	case to < at:
		return []Run{{from, to}}
	case n > 0 && from >= at:
		return []Run{{from + n, to + n}}
	case n > 0:
		return []Run{{from, at - 1}, {at + n, to + n}}
	}
	var out []Run
	if from < at {
		out = append(out, Run{from, at - 1})
	}
	if end := at - n; to >= end {
		out = append(out, Run{max(from, end) + n, to + n})
	}
	return out
}

// MoveLevels is MoveLines for levels.
func MoveLevels(levels []Level, at, n int) []Level {
	var out []Level
	for _, l := range levels {
		for _, p := range movedLines(l.From, l.To, at, n) {
			out = AddLevel(out, p.From, p.To, l.Level)
		}
	}
	return out
}

// PutLevel gives line n a level (0: none) among levels.
func PutLevel(levels []Level, n, level int) []Level {
	var out []Level
	put := false
	add := func() {
		if !put {
			out, put = AddLevel(out, n, n, level), true
		}
	}
	for _, l := range levels {
		if l.From >= n {
			add()
		}
		if l.From > n || l.To < n {
			out = AddLevel(out, l.From, l.To, l.Level)
			continue
		}
		out = AddLevel(out, l.From, n-1, l.Level)
		add()
		out = AddLevel(out, n+1, l.To, l.Level)
	}
	add()
	return out
}

// Hold has the sheet hold the rows of o, cells and what is said of rows, in place of its
// own: o may be changed after, having shared its rows (Share), and s with it is not.
func (s *Sheet) Hold(o *Sheet) {
	o.lent = true // whichever of them is changed first has a list of its own
	c := o.Lend()
	s.rows, s.lent, s.maxCol = c.rows, true, 0
	for _, row := range s.rows {
		s.maxCol = max(s.maxCol, len(row))
	}
	s.HiddenRows, s.FlatRows = c.HiddenRows, c.FlatRows
	s.Outline.Rows, s.Outline.FoldedRows = c.Outline.Rows, c.Outline.FoldedRows
}
