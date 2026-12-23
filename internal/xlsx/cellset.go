package xlsx

import "math/bits"

// CellSet is a set of cells of one sheet, a bit for each: what a command
// writes in a large CSV file can be all of its cells.
type CellSet struct {
	rows [][]uint64 // by row, from 1: bit c-1 for column c
}

// Has tells whether a cell is in the set.
func (s *CellSet) Has(row, col int) bool {
	if row < 1 || row > len(s.rows) {
		return false
	}
	w := s.rows[row-1]
	i := (col - 1) / 64
	return i < len(w) && w[i]&(1<<((col-1)%64)) != 0
}

// Add puts a cell in, and Drop takes it out.
func (s *CellSet) Add(row, col int) {
	for len(s.rows) < row {
		s.rows = append(s.rows, nil)
	}
	w := s.rows[row-1]
	i := (col - 1) / 64
	for len(w) <= i {
		w = append(w, 0)
	}
	w[i] |= 1 << ((col - 1) % 64)
	s.rows[row-1] = w
}

func (s *CellSet) Drop(row, col int) {
	if s.Has(row, col) {
		s.rows[row-1][(col-1)/64] &^= 1 << ((col - 1) % 64)
	}
}

// Len is how many cells it has.
func (s *CellSet) Len() int {
	n := 0
	for _, w := range s.rows {
		for _, x := range w {
			n += bits.OnesCount64(x)
		}
	}
	return n
}

// Each calls fn for every cell, row by row.
func (s *CellSet) Each(fn func(row, col int)) {
	for r, w := range s.rows {
		for i, x := range w {
			for ; x != 0; x &= x - 1 {
				fn(r+1, i*64+bits.TrailingZeros64(x)+1)
			}
		}
	}
}

// Moved is the set with its cells where move puts them (false: gone).
func (s *CellSet) Moved(move func(row, col int) (int, int, bool)) CellSet {
	var out CellSet
	s.Each(func(row, col int) {
		if r, c, ok := move(row, col); ok {
			out.Add(r, c)
		}
	})
	return out
}

// Join adds the cells of another set.
func (s *CellSet) Join(t *CellSet) {
	for r, w := range t.rows {
		for len(s.rows) <= r {
			s.rows = append(s.rows, nil)
		}
		mine := s.rows[r]
		for len(mine) < len(w) {
			mine = append(mine, 0)
		}
		for i, x := range w {
			mine[i] |= x
		}
		s.rows[r] = mine
	}
}
