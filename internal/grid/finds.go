package grid

import (
	"slices"
	"sync"
)

// finds has the lists of array formulas by cell, for a sheet with a formula of the kind in
// every row: who asks of every cell whether it stands in one may not go through them all.
// Sheets copied from one another may share it: each list is known by where it is in
// memory, and one that is another now is gone through anew.
type finds struct {
	mu                     sync.Mutex
	arrays, spills, whatIf rangeIndex
}

// fewRanges are gone through one by one.
const fewRanges = 8

// ArrayAt is the first of Arrays that a cell lies in.
func (s *Sheet) ArrayAt(row, col int) (Range, bool) { return s.inOne(row, col, false) }

// WhatIfAt is the first what-if data table that fills a cell.
func (s *Sheet) WhatIfAt(row, col int) (Range, bool) {
	if len(s.WhatIf) == 0 {
		return Range{}, false
	}
	if s.finds == nil {
		return containing(s.WhatIf, row, col)
	}
	return s.inRanges(s.WhatIf, row, col, &s.finds.whatIf)
}

// SpillAt is the first of Spills that a cell lies in.
func (s *Sheet) SpillAt(row, col int) (Range, bool) { return s.inOne(row, col, true) }

// ArrayFrom is the first of Arrays that starts at a cell.
func (s *Sheet) ArrayFrom(row, col int) (Range, bool) { return s.fromOne(row, col, false) }

// SpillFrom is the first of Spills that starts at a cell.
func (s *Sheet) SpillFrom(row, col int) (Range, bool) { return s.fromOne(row, col, true) }

func (s *Sheet) inOne(row, col int, spills bool) (Range, bool) {
	list := s.Arrays
	if spills {
		list = s.Spills
	}
	if len(list) == 0 {
		return Range{}, false
	}
	if s.finds == nil {
		return containing(list, row, col)
	}
	return s.inRanges(list, row, col, s.finds.index(spills))
}

func containing(list []Range, row, col int) (Range, bool) {
	i := slices.IndexFunc(list, func(r Range) bool { return r.Contains(row, col) })
	if i < 0 {
		return Range{}, false
	}
	return list[i], true
}

func (s *Sheet) inRanges(list []Range, row, col int, at *rangeIndex) (Range, bool) {
	if len(list) < fewRanges {
		return containing(list, row, col)
	}
	x := s.finds.of(list, at)
	i, ok := x.cells[[2]int{row, col}]
	for _, j := range x.large {
		if (!ok || j < i) && list[j].Contains(row, col) {
			i, ok = j, true
			break
		}
	}
	if !ok {
		return Range{}, false
	}
	return list[i], true
}

func (s *Sheet) fromOne(row, col int, spills bool) (Range, bool) {
	list := s.Arrays
	if spills {
		list = s.Spills
	}
	if s.finds == nil || len(list) < fewRanges {
		i := slices.IndexFunc(list, func(r Range) bool { return r.R1 == row && r.C1 == col })
		if i < 0 {
			return Range{}, false
		}
		return list[i], true
	}
	if i, ok := s.finds.of(list, s.finds.index(spills)).starts[[2]int{row, col}]; ok {
		return list[i], true
	}
	return Range{}, false
}

// rangeIndex are ranges by their cells: large ones, and all once there are very many
// cells, are listed. It is never changed once it is made.
type rangeIndex struct {
	first  *Range // the list it is of
	n      int
	cells  map[[2]int]int
	starts map[[2]int]int
	large  []int
}

func (f *finds) index(spills bool) *rangeIndex {
	if spills {
		return &f.spills
	}
	return &f.arrays
}

func (f *finds) of(list []Range, at *rangeIndex) rangeIndex {
	f.mu.Lock()
	defer f.mu.Unlock()
	if at.first == &list[0] && at.n == len(list) {
		return *at
	}
	x := rangeIndex{first: &list[0], n: len(list), cells: make(map[[2]int]int, len(list)), starts: make(map[[2]int]int, len(list))}
	for i, r := range list {
		if _, ok := x.starts[[2]int{r.R1, r.C1}]; !ok {
			x.starts[[2]int{r.R1, r.C1}] = i
		}
		if n := r.Rows() * r.Cols(); n > 4096 || len(x.cells)+n > 1<<21 {
			x.large = append(x.large, i)
			continue
		}
		for row := r.R1; row <= r.R2; row++ {
			for col := r.C1; col <= r.C2; col++ {
				if _, ok := x.cells[[2]int{row, col}]; !ok {
					x.cells[[2]int{row, col}] = i
				}
			}
		}
	}
	*at = x
	return x
}

// Areas are ranges added one by one, and asked whether another meets them: small ones by
// their cells, so that thousands of formulas with a range each do not ask each other.
type Areas struct {
	cells map[[2]int]struct{}
	large []Range
}

// largeArea is how many cells a range has that is kept, and asked for, as a whole.
const largeArea = 64

// Add adds a range.
func (a *Areas) Add(r Range) {
	if n := r.Rows() * r.Cols(); n > largeArea {
		a.large = append(a.large, r)
		return
	}
	if a.cells == nil {
		a.cells = map[[2]int]struct{}{}
	}
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			a.cells[[2]int{row, col}] = struct{}{}
		}
	}
}

// Meet tells whether a range shares a cell with one of them.
func (a *Areas) Meet(r Range) bool {
	for _, x := range a.large {
		if !x.Intersect(r).Empty() {
			return true
		}
	}
	if len(a.cells) == 0 {
		return false
	}
	if n := r.Rows() * r.Cols(); n > len(a.cells) {
		for at := range a.cells {
			if r.Contains(at[0], at[1]) {
				return true
			}
		}
		return false
	}
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			if _, ok := a.cells[[2]int{row, col}]; ok {
				return true
			}
		}
	}
	return false
}
