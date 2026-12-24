package xlsx

import "iter"

// Marks are cells of sheets, as a set for each sheet: an act on a whole column marks
// a hundred thousand of them, which a map takes longer over than the act. The zero
// value has none.
type Marks struct {
	sheets map[string]*marked // by name in small letters
	n      int
	// The one asked for last: cells come sheet by sheet.
	key  string
	last *marked
}

type marked struct {
	name  string // as spelled
	cells CellSet
}

func (m *Marks) of(sheet string) *marked {
	if m.last != nil && m.key == sheet {
		return m.last
	}
	return m.sheets[sheet]
}

// Has tells whether a cell is marked: sheet is its name in small letters, here and below.
func (m *Marks) Has(sheet string, row, col int) bool {
	s := m.of(sheet)
	return s != nil && s.cells.Has(row, col)
}

// Add marks a cell, and Drop takes its mark off; name is the sheet's as spelled.
func (m *Marks) Add(sheet, name string, row, col int) {
	s := m.of(sheet)
	if s == nil {
		if m.sheets == nil {
			m.sheets = map[string]*marked{}
		}
		s = &marked{}
		m.sheets[sheet] = s
	}
	s.name, m.key, m.last = name, sheet, s
	if s.cells.put(row, col) {
		m.n++
	}
}

func (m *Marks) Drop(sheet string, row, col int) {
	if m.Has(sheet, row, col) {
		m.of(sheet).cells.Drop(row, col)
		m.n--
	}
}

// Len is how many are marked.
func (m *Marks) Len() int { return m.n }

// On is the set of a sheet's (nil: none), not to be changed.
func (m *Marks) On(sheet string) *CellSet {
	if m == nil {
		return nil
	}
	if s := m.sheets[sheet]; s != nil {
		return &s.cells
	}
	return nil
}

// Sheets gives the sheets with their cells.
func (m *Marks) Sheets() iter.Seq2[string, *CellSet] {
	return func(yield func(string, *CellSet) bool) {
		for k, s := range m.sheets {
			if s.cells.Any() && !yield(k, &s.cells) {
				return
			}
		}
	}
}

// Name is how the sheet of marked cells is spelled.
func (m *Marks) Name(sheet string) string {
	if s := m.sheets[sheet]; s != nil {
		return s.name
	}
	return ""
}

// all gives each cell with the name of its sheet, a sheet's row by row.
func (m *Marks) all() iter.Seq2[cellKey, string] {
	return func(yield func(cellKey, string) bool) {
		for k, s := range m.sheets {
			for row, col := range s.cells.All() {
				if !yield(cellKey{k, row, col}, s.name) {
					return
				}
			}
		}
	}
}

func (m *Marks) has(k cellKey) bool         { return m.Has(k.sheet, k.row, k.col) }
func (m *Marks) add(k cellKey, name string) { m.Add(k.sheet, name, k.row, k.col) }
func (m *Marks) drop(k cellKey)             { m.Drop(k.sheet, k.row, k.col) }

// Join marks the cells of another.
func (m *Marks) Join(t *Marks) {
	for k, s := range t.sheets {
		m.JoinSheet(k, s.name, &s.cells)
	}
}

// JoinSheet is Join, of a set of one sheet's.
func (m *Marks) JoinSheet(sheet, name string, cells *CellSet) {
	mine := m.sheets[sheet]
	if mine == nil {
		if m.sheets == nil {
			m.sheets = map[string]*marked{}
		}
		mine = &marked{}
		m.sheets[sheet] = mine
	}
	mine.name = name
	m.n -= mine.cells.Len()
	mine.cells.Join(cells)
	m.n += mine.cells.Len()
}

// HasRow tells whether a cell of a row is marked.
func (m *Marks) HasRow(sheet string, row int) bool {
	s := m.of(sheet)
	return s != nil && s.cells.hasRow(row)
}

// clone gives them apart, for one to change while the other stays.
func (m *Marks) clone() Marks {
	var out Marks
	out.Join(m)
	return out
}
