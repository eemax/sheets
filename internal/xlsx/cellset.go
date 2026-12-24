package xlsx

import (
	"iter"
	"math/bits"

	"github.com/eemax/sheets/internal/grid"
)

// CellSet is a set of cells of one sheet, a bit for each: what a command
// writes in a large CSV file can be all of its cells.
type CellSet struct {
	rows [][]uint64 // by row, from 1: bit c-1 for column c
	room []uint64   // for rows to come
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
func (s *CellSet) Add(row, col int) { s.put(row, col) }

// put is Add, and tells whether the cell was not in.
func (s *CellSet) put(row, col int) bool {
	for len(s.rows) < row {
		s.rows = append(s.rows, nil)
	}
	i := (col - 1) / 64
	w := s.wide(row-1, i+1)
	was := w[i]
	w[i] |= 1 << ((col - 1) % 64)
	return w[i] != was
}

// wide is the row at r with room for n words.
func (s *CellSet) wide(r, n int) []uint64 {
	w := s.rows[r]
	if len(w) < n {
		if len(s.room) < n { // many rows' at a time
			s.room = make([]uint64, max(n, min(4*len(s.rows), 1024)))
		}
		now := s.room[:n:n]
		s.room = s.room[n:]
		copy(now, w)
		w, s.rows[r] = now, now
	}
	return w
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

// addRow puts the cells of a row in that words has, 64 columns in each.
func (s *CellSet) addRow(row int, words []uint64) {
	for len(s.rows) < row {
		s.rows = append(s.rows, nil)
	}
	w := s.wide(row-1, len(words))
	for i, x := range words {
		w[i] |= x
	}
}

// AnyIn tells whether a cell of a range is in the set.
func (s *CellSet) AnyIn(r grid.Range) bool {
	for row := max(r.R1, 1); row <= min(r.R2, len(s.rows)); row++ {
		for i, x := range s.rows[row-1] {
			if from, to := max(r.C1-i*64, 1), min(r.C2-i*64, 64); from <= to && x>>(from-1)&(^uint64(0)>>(64-(to-from+1))) != 0 {
				return true
			}
		}
	}
	return false
}

func (s *CellSet) hasRow(row int) bool {
	if row < 1 || row > len(s.rows) {
		return false
	}
	for _, x := range s.rows[row-1] {
		if x != 0 {
			return true
		}
	}
	return false
}

// Any tells whether it has a cell.
func (s *CellSet) Any() bool {
	for _, w := range s.rows {
		for _, x := range w {
			if x != 0 {
				return true
			}
		}
	}
	return false
}

// All gives every cell, row by row.
func (s *CellSet) All() iter.Seq2[int, int] {
	return func(yield func(row, col int) bool) {
		for r, w := range s.rows {
			for i, x := range w {
				for ; x != 0; x &= x - 1 {
					if !yield(r+1, i*64+bits.TrailingZeros64(x)+1) {
						return
					}
				}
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
		if len(w) == 0 {
			continue
		}
		mine := s.wide(r, len(w))
		for i, x := range w {
			mine[i] |= x
		}
	}
}
