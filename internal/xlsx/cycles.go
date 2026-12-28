package xlsx

import (
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Circular references. Excel reports them; the sheets calculator instead
// reads the cell being computed as its old stored result, and returns
// numbers that mean nothing. So formulas in a cycle, and formulas reading
// one, get no result from it.
//
// The graph has an edge from a formula to every formula it reads. A range
// can read thousands of formulas (a running total =SUM($E$2:E9) down a
// column of formulas), so a formula reaches a range through a segment tree
// over each column's formulas: O(log n) edges per range, not one per
// formula, and reachability is unchanged.

type cycleGraph struct {
	// Nodes are the formulas first, then those of the trees. What a formula reads is in one
	// list for all of them, from its place in from to the next one's; what a tree node leads to
	// is in kids (none: -1).
	reads []int32
	from  []int32
	kids  [][2]int32
	n     int // formulas
	fs    []*formulaAt
	at    byCell[int32]       // the formula each cell shows the result of, and one more
	fills map[*formulaAt]bool // array formulas over several cells
	loose bool                // some formula may read more than its edges tell (INDIRECT)
}

// columnTree is a segment tree over the formulas of one column, by row.
type columnTree struct {
	rows []int32 // sorted rows of the column's formulas
	ids  []int32 // formula at each row
	base int     // node number of the tree's root; what is under it follows
}

// newCycleGraph builds the graph of what formulas read: an edge from a
// formula to each formula it reads (through the column trees for ranges).
// The cells an array formula fills stand for that formula (arrays gives a
// sheet's).
func newCycleGraph(fs []*formulaAt, deps func(i int, f *formulaAt) ([]formula.Ref, bool), arrays func(sheet string) []grid.Range) *cycleGraph {
	g := &cycleGraph{n: len(fs), fs: fs, fills: map[*formulaAt]bool{}}
	cols := map[cellKey]*columnTree{}
	key, name := "", ""
	add := func(sheet string, row, col, i int) {
		g.at.set(sheet, row, col, int32(i)+1)
		if sheet != name {
			name, key = sheet, strings.ToLower(sheet)
		}
		c := cellKey{key, 0, col}
		t := cols[c]
		if t == nil {
			t = &columnTree{}
			cols[c] = t
		}
		t.rows, t.ids = append(t.rows, int32(row)), append(t.ids, int32(i))
	}
	for i, f := range fs {
		add(f.sheet, f.row, f.col, i)
	}
	asked := map[string]bool{}
	for _, f := range fs {
		if asked[f.sheet] {
			continue
		}
		asked[f.sheet] = true
		for _, a := range arrays(f.sheet) {
			i := g.at.get(f.sheet, a.R1, a.C1) - 1
			if i < 0 || a.Rows()*a.Cols() < 2 {
				continue
			}
			g.fills[fs[i]] = true
			for r := a.R1; r <= a.R2; r++ {
				for c := a.C1; c <= a.C2; c++ {
					if g.at.get(f.sheet, r, c) == 0 {
						add(f.sheet, r, c, int(i))
					}
				}
			}
		}
	}
	sheetCols := map[string][]int{} // columns holding formulas, by sheet
	for k, t := range cols {
		if !slices.IsSorted(t.rows) {
			sort.Sort(byRow{t})
		}
		t.base = g.n + len(g.kids)
		g.kids = append(g.kids, make([][2]int32, 2*len(t.rows)-1)...)
		g.build(t, 0, 0, len(t.rows)-1)
		sheetCols[k.sheet] = append(sheetCols[k.sheet], k.col)
	}
	for _, cs := range sheetCols {
		sort.Ints(cs) // so that of two reasons the same one is given each time
	}
	lower := map[string]string{}
	g.from = make([]int32, len(fs)+1)
	for i, f := range fs {
		refs, whole := deps(i, f)
		g.loose = g.loose || !whole
		for _, r := range refs {
			sheet, ok := lower[r.Sheet]
			if !ok {
				sheet = strings.ToLower(r.Sheet)
				lower[r.Sheet] = sheet
			}
			rg := r.Range
			if rg.R1 == rg.R2 && rg.C1 == rg.C2 {
				if j := g.at.get(sheet, rg.R1, rg.C1); j > 0 {
					g.reads = append(g.reads, j-1)
				}
				continue
			}
			for _, c := range sheetCols[sheet] {
				if c < rg.C1 || c > rg.C2 {
					continue
				}
				t := cols[cellKey{sheet, 0, c}]
				lo, _ := slices.BinarySearch(t.rows, int32(rg.R1))
				hi, _ := slices.BinarySearch(t.rows, int32(rg.R2)+1)
				if hi--; lo <= hi {
					g.cover(t, 0, 0, len(t.rows)-1, lo, hi)
				}
			}
		}
		g.from[i+1] = int32(len(g.reads))
	}
	return g
}

// nodes is how many there are.
func (g *cycleGraph) nodes() int { return g.n + len(g.kids) }

// next are the nodes that one leads to.
func (g *cycleGraph) next(v int32) []int32 {
	if int(v) < g.n {
		return g.reads[g.from[v]:g.from[v+1]]
	}
	kids := &g.kids[int(v)-g.n]
	if kids[1] < 0 {
		return kids[:1]
	}
	return kids[:]
}

// idOf is the node of a formula of the graph.
func (g *cycleGraph) idOf(f *formulaAt) (int, bool) {
	i := int(g.at.get(f.sheet, f.row, f.col)) - 1
	return i, i >= 0 && g.fs[i] == f
}

// formulaIn is the formula in a cell itself.
func (g *cycleGraph) formulaIn(sheet string, row, col int) *formulaAt {
	if i := g.at.get(sheet, row, col) - 1; i >= 0 && g.fs[i].row == row && g.fs[i].col == col {
		return g.fs[i]
	}
	return nil
}

// filled tells whether a cell holds part of the result of an array formula
// elsewhere.
func (g *cycleGraph) filled(sheet string, row, col int) bool {
	if len(g.fills) == 0 {
		return false
	}
	i := g.at.get(sheet, row, col) - 1
	return i >= 0 && (g.fs[i].row != row || g.fs[i].col != col)
}

// cycles finds the formulas in a circular reference, and those reading
// one.
func (g *cycleGraph) cycles() (reaching map[*formulaAt]bool, cycle []*formulaAt) {
	return g.reaches(nil, true)
}

// reaches also finds formulas reading a result in doubt, however far away.
// A cycle reaches itself; only actual members are listed in cycle.
func (g *cycleGraph) reaches(doubt map[*formulaAt]bool, cycles bool) (reaching map[*formulaAt]bool, cycle []*formulaAt) {
	fs := g.fs
	// Tarjan's strongly connected components; each component comes out
	// after every component it reaches, so "reaches a cycle" is known for
	// its successors by then.
	n := g.nodes()
	index := make([]int32, n)
	low := make([]int32, n)
	comp := make([]int32, n)
	for i := range index {
		index[i], comp[i] = -1, -1
	}
	var stack []int32
	onStack := make([]bool, n)
	var compReaches []bool
	next := int32(0)
	type frame struct {
		v    int32
		edge int
	}
	for root := 0; root < g.n; root++ {
		if index[root] >= 0 {
			continue
		}
		call := []frame{{int32(root), 0}}
		index[root], low[root] = next, next
		next++
		stack = append(stack, int32(root))
		onStack[root] = true
		for len(call) > 0 {
			fr := &call[len(call)-1]
			v := fr.v
			if to := g.next(v); fr.edge < len(to) {
				w := to[fr.edge]
				fr.edge++
				if index[w] < 0 {
					index[w], low[w] = next, next
					next++
					stack = append(stack, w)
					onStack[w] = true
					call = append(call, frame{w, 0})
				} else if onStack[w] && index[w] < low[v] {
					low[v] = index[w]
				}
				continue
			}
			call = call[:len(call)-1]
			if len(call) > 0 {
				if u := call[len(call)-1].v; low[v] < low[u] {
					low[u] = low[v]
				}
			}
			if low[v] != index[v] {
				continue
			}
			// v roots a component: pop it.
			id := int32(len(compReaches))
			var members []int32
			for {
				w := stack[len(stack)-1]
				stack = stack[:len(stack)-1]
				onStack[w] = false
				comp[w] = id
				members = append(members, w)
				if w == v {
					break
				}
			}
			inCycle := len(members) > 1
			if !inCycle {
				for _, w := range g.next(v) {
					inCycle = inCycle || w == v
				}
			}
			reaches := cycles && inCycle
			for _, m := range members {
				for _, w := range g.next(m) {
					if c := comp[w]; c >= 0 && c != id && compReaches[c] {
						reaches = true
					}
				}
				if doubt != nil && int(m) < g.n && doubt[fs[m]] {
					reaches = true
				}
				if inCycle && int(m) < g.n {
					cycle = append(cycle, fs[m])
				}
			}
			compReaches = append(compReaches, reaches)
		}
	}
	reaching = map[*formulaAt]bool{}
	for i, f := range fs {
		if compReaches[comp[i]] {
			reaching[f] = true
		}
	}
	sort.Slice(cycle, func(i, j int) bool {
		a, b := cycle[i], cycle[j]
		if a.sheet != b.sheet {
			return a.sheet < b.sheet
		}
		if a.row != b.row {
			return a.row < b.row
		}
		return a.col < b.col
	})
	return reaching, cycle
}

// build links tree node k (covering formulas lo..hi of t) to its children,
// or at a leaf to the formula. The left one follows it, and the right one all under that.
func (g *cycleGraph) build(t *columnTree, k, lo, hi int) {
	kids := &g.kids[t.base+k-g.n]
	if lo == hi {
		*kids = [2]int32{t.ids[lo], -1}
		return
	}
	mid := (lo + hi) / 2
	left, right := k+1, k+2*(mid-lo+1)
	*kids = [2]int32{int32(t.base + left), int32(t.base + right)}
	g.build(t, left, lo, mid)
	g.build(t, right, mid+1, hi)
}

// cover has the formula whose edges are being listed lead to the tree nodes that cover
// formulas lo..hi.
func (g *cycleGraph) cover(t *columnTree, k, nlo, nhi, lo, hi int) {
	if hi < nlo || nhi < lo {
		return
	}
	if lo <= nlo && nhi <= hi {
		g.reads = append(g.reads, int32(t.base+k))
		return
	}
	mid := (nlo + nhi) / 2
	g.cover(t, k+1, nlo, mid, lo, hi)
	g.cover(t, k+2*(mid-nlo+1), mid+1, nhi, lo, hi)
}

type byRow struct{ t *columnTree }

func (s byRow) Len() int           { return len(s.t.rows) }
func (s byRow) Less(i, j int) bool { return s.t.rows[i] < s.t.rows[j] }
func (s byRow) Swap(i, j int) {
	s.t.rows[i], s.t.rows[j] = s.t.rows[j], s.t.rows[i]
	s.t.ids[i], s.t.ids[j] = s.t.ids[j], s.t.ids[i]
}

// valueDeps are what a formula depends on for the values it reads: a
// reference given whole to ROWS or COLUMNS (which read where it is) is no
// edge, so =ROWS($A$2:A2) in A2 is not circular.
func valueDeps(text string) formula.Deps {
	d := formula.DepsOf(text)
	d.Refs = formula.ValueRefs(text)
	return d
}

// readsPlainly tells whether what a formula depends on is what it reads the
// values of, no more and no less: valueReads then says the same as ranges.
func readsPlainly(text string, d formula.Deps) bool {
	return len(d.Stretches)+len(d.Joins)+len(d.Spans) == 0 && !d.Multi && !formula.AsksShape(text)
}

// valueReads is what a formula reads the values of. whole is false when it
// may read more than that, which only computing it tells. Of a volatile
// formula nothing is said: =IF(A1="",TODAY(),B1) in B1 refers to itself, and
// Excel shows the date.
func (rs *resolver) valueReads(f *formulaAt) (refs []formula.Ref, whole bool) {
	text := calcOf(f)
	if rs.told != nil {
		return rs.told.reads(rs, f, text)
	}
	return rs.readsOf(f, text)
}

func (rs *resolver) readsOf(f *formulaAt, text string) (refs []formula.Ref, whole bool) {
	d := valueDeps(text)
	_, loose, ok := rs.beyond(f.sheet, f.row, f.col, d, 0)
	if loose || !ok {
		d.Stretches, d.Joins = nil, nil // more than it reads: it would seem to read itself
	}
	refs, whole = rs.ranges(f.sheet, f.row, f.col, d, 0)
	return refs, whole && ok && !loose
}
