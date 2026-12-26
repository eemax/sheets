package xlsx

import (
	"cmp"
	"slices"
	"sort"
	"strings"
)

// A workbook of a million formulas is asked about its cells millions of times. What is kept
// by cell for all of them is kept in runs of a column, and not each by a key of its own that
// names the sheet: a few bytes a cell, and one search for the run.

// byCell keeps something for cells. A sheet is found under the name it was given with, and
// under any spelling. The zero T is nothing.
type byCell[T comparable] struct {
	sheets map[string]map[uint64]*[runRows]T // by name as spelled, and lower-cased
}

const runRows = 32

func runOf(row, col int) (run uint64, at int) {
	return uint64(col)<<32 | uint64(row)/runRows, row % runRows
}

func (b *byCell[T]) runs(sheet string) map[uint64]*[runRows]T {
	if runs, ok := b.sheets[sheet]; ok {
		return runs
	}
	return b.sheets[strings.ToLower(sheet)]
}

func (b *byCell[T]) get(sheet string, row, col int) T {
	run, at := runOf(row, col)
	if cells := b.runs(sheet)[run]; cells != nil {
		return cells[at]
	}
	var none T
	return none
}

func (b *byCell[T]) set(sheet string, row, col int, v T) {
	runs, ok := b.sheets[sheet]
	if !ok {
		if b.sheets == nil {
			b.sheets = map[string]map[uint64]*[runRows]T{}
		}
		key := strings.ToLower(sheet)
		if runs, ok = b.sheets[key]; !ok {
			runs = map[uint64]*[runRows]T{}
			b.sheets[key] = runs
		}
		b.sheets[sheet] = runs
	}
	run, at := runOf(row, col)
	cells := runs[run]
	if cells == nil {
		cells = new([runRows]T)
		runs[run] = cells
	}
	cells[at] = v
}

// each gives what is kept, in no order.
func (b *byCell[T]) each(fn func(T)) {
	var none T
	for sheet, runs := range b.sheets {
		if sheet != strings.ToLower(sheet) {
			continue // it is there under its key too
		}
		for _, cells := range runs {
			for _, v := range cells {
				if v != none {
					fn(v)
				}
			}
		}
	}
}

// rowReaders finds, in one column, the formulas that read a row: each reads some rows, from
// one to another. Those that read the same rows stand together, by the first row they read,
// and a tree over them says how far down any of a part of them reaches. So finding them costs
// the tree's depth, not the number of ranges, as for running totals, whose ranges all start
// at the top.
type rowReaders struct {
	given []readerOf // not in the tree yet

	from  []int32 // by range, in order
	first []int32 // where its ids begin in ids, and one more for the end
	ids   []int32
	// reach is the last row of a range at a leaf, and the furthest of those below at another
	// node. Node 0 is over all; the first half of a node's ranges is the node after it.
	reach []int32
}

type readerOf struct{ from, to, id int32 }

func (t *rowReaders) add(from, to, id int) {
	t.given = append(t.given, readerOf{int32(from), int32(to), int32(id)})
}

// ready makes the tree. An index that several use at once is made ready before.
func (t *rowReaders) ready() {
	if len(t.given) == 0 {
		return
	}
	all := t.given
	for i, from := range t.from { // it was asked before, and had some added since
		if to := t.reach[t.leaf(i)]; to >= 0 {
			for _, id := range t.ids[t.first[i]:t.first[i+1]] {
				all = append(all, readerOf{from, to, id})
			}
		}
	}
	slices.SortFunc(all, func(a, b readerOf) int {
		return cmp.Or(cmp.Compare(a.from, b.from), cmp.Compare(a.to, b.to), cmp.Compare(a.id, b.id))
	})
	n := 0
	for i, r := range all {
		if i == 0 || r.from != all[i-1].from || r.to != all[i-1].to {
			n++
		}
	}
	t.from, t.first, t.ids = make([]int32, 0, n), make([]int32, 0, n+1), make([]int32, 0, len(all))
	to := make([]int32, 0, n)
	for i, r := range all {
		if i == 0 || r.from != all[i-1].from || r.to != all[i-1].to {
			t.from, t.first, to = append(t.from, r.from), append(t.first, int32(i)), append(to, r.to)
		}
		t.ids = append(t.ids, r.id)
	}
	t.first = append(t.first, int32(len(all)))
	t.reach = make([]int32, 2*n-1)
	var build func(node, lo, hi int) int32
	build = func(node, lo, hi int) int32 {
		if hi-lo == 1 {
			t.reach[node] = to[lo]
		} else {
			mid := (lo + hi) / 2
			t.reach[node] = max(build(node+1, lo, mid), build(node+2*(mid-lo), mid, hi))
		}
		return t.reach[node]
	}
	build(0, 0, n)
	t.given = nil
}

func (t *rowReaders) leaf(i int) int {
	node, lo, hi := 0, 0, len(t.from)
	for hi-lo > 1 {
		if mid := (lo + hi) / 2; i < mid {
			node, hi = node+1, mid
		} else {
			node, lo = node+2*(mid-lo), mid
		}
	}
	return node
}

// unread is what is not given again of a rowReaders that others use too: its tree with those
// ranges left out, the few nodes that are otherwise by themselves until they are many.
type unread struct {
	few map[int32]int32
	all []int32
}

func (s *unread) reach(t *rowReaders, node int) int32 {
	if s != nil && s.all != nil {
		return s.all[node]
	}
	if s != nil {
		if v, ok := s.few[int32(node)]; ok {
			return v
		}
	}
	return t.reach[node]
}

func (s *unread) set(t *rowReaders, node int, v int32) {
	if s.all == nil {
		if s.few == nil {
			s.few = map[int32]int32{}
		}
		if s.few[int32(node)] = v; len(s.few) <= len(t.reach)/16 {
			return
		}
		s.all = slices.Clone(t.reach)
		for n, v := range s.few {
			s.all[n] = v
		}
		s.few = nil
	}
	s.all[node] = v
}

// readers calls fn with the formulas that read a row; with s, and not again.
func (t *rowReaders) readers(row int, s *unread, fn func(id int)) {
	t.ready()
	r := int32(row)
	most := sort.Search(len(t.from), func(i int) bool { return t.from[i] > r })
	if most == 0 {
		return
	}
	var in func(node, lo, hi int)
	in = func(node, lo, hi int) {
		if lo >= most || s.reach(t, node) < r {
			return
		}
		if hi-lo == 1 {
			for _, id := range t.ids[t.first[lo]:t.first[lo+1]] {
				fn(int(id))
			}
			if s != nil {
				s.set(t, node, -1)
			}
			return
		}
		mid := (lo + hi) / 2
		left, right := node+1, node+2*(mid-lo)
		in(left, lo, mid)
		in(right, mid, hi)
		if s != nil {
			s.set(t, node, max(s.reach(t, left), s.reach(t, right)))
		}
	}
	in(0, 0, len(t.from))
}

// formulas are those of a workbook, or some, found by their cells.
type formulas struct {
	list []*formulaAt
	at   byCell[*formulaAt]
}

func (fs *formulas) add(f *formulaAt) {
	fs.list = append(fs.list, f)
	fs.at.set(f.sheet, f.row, f.col, f)
}

func (fs *formulas) get(k cellKey) *formulaAt { return fs.at.get(k.sheet, k.row, k.col) }

func formulasBy(all map[cellKey]*formulaAt) *formulas {
	out := &formulas{list: make([]*formulaAt, 0, len(all))}
	for _, f := range all {
		out.add(f)
	}
	return out
}
