package diff

import (
	"sort"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
)

// Columns are known by their headings and by what they hold, whatever order
// their rows are in: a sort, rows added and removed, or a cell changed near
// the top say nothing of which column is which. A heading that one column has
// in each version is that column's, wherever it stands; the others pair by
// the share of what they hold that is the same (a column renamed). Where the
// number of columns is the same and nothing says that they went elsewhere,
// they pair in place: a column whose every cell changed is changed.

// headRows bounds how far down a sheet's headings are looked for.
const headRows = 40

// columnPairs bounds the columns left over, of one version times the other's,
// that are compared by what they hold.
const columnPairs = 4096

// guess is a pair of columns whose headings differ, taken for one column by
// what they hold, and the share of the rows it has to be the same in.
type guess struct {
	a, b  int
	share float64
}

// columnSide is what one version's columns are known by.
type columnSide struct {
	x          side
	rows, cols int
	head       []string // the heading's key, "" for none (0-based)
	headRow    []int    // and its row
	at         map[string]int
	bags       []map[string]int
	sizes      []int
	filled     map[int]bool // the columns with a cell in them (1-based), once asked for
}

// headingRow is the row a sheet's headings stand in: the first with text in it
// that is about as full of typed cells as any near the top (a title above has
// fewer); 0 for none. texts are the rows of the first text of each column.
func headingRow(x side, rows, cols int) (row int, texts []int) {
	return headingIn(x, rows, cols, nil)
}

// For independently sorted blocks, look for headings within that block.
// Another table beside it can start higher up or occupy many more columns.
func headingIn(x side, rows, cols int, only []int) (row int, texts []int) {
	last := min(rows, headRows)
	texts = make([]int, cols)
	typed, worded := make([]int, last+1), make([]bool, last+1)
	most := 0
	for r := 1; r <= last; r++ {
		for i := range cols {
			k := i + 1
			if only != nil {
				k = only[i]
			} else if k > x.s.RowLen(r) {
				break
			}
			v := x.s.At(r, k)
			if v == nil || v.IsEmpty() || v.Formula != "" {
				continue
			}
			typed[r]++
			if v.Kind == grid.Text {
				worded[r] = true
				if texts[i] == 0 {
					texts[i] = r
				}
			}
		}
		most = max(most, typed[r])
	}
	for r := 1; r <= last; r++ {
		if worded[r] && typed[r]*5 >= most*4 {
			return r, texts
		}
	}
	return 0, texts
}

func newColumnSide(x side, rows, cols int) *columnSide {
	c := &columnSide{x: x, rows: rows, cols: cols, head: make([]string, cols), headRow: make([]int, cols),
		at: map[string]int{}, bags: make([]map[string]int, cols), sizes: make([]int, cols)}
	row, texts := headingRow(x, rows, cols)
	for k, r := range texts {
		c.headRow[k] = r // the first text, for want of better
	}
	for k := range c.head {
		r := c.headRow[k]
		if row > 0 {
			if v := x.s.At(row, k+1); v != nil && !v.IsEmpty() && v.Formula == "" {
				r = row
			}
		}
		c.headRow[k] = r
		if r > 0 {
			c.head[k] = x.key(r, k+1)
		}
		if h := c.head[k]; h != "" {
			if _, twice := c.at[h]; twice {
				c.at[h] = -1
			} else {
				c.at[h] = k
			}
		}
	}
	return c
}

// only gives the column a heading is the one of; false for none, or several.
func (c *columnSide) only(head string) (int, bool) {
	k, ok := c.at[head]
	return k, ok && k >= 0 && head != ""
}

// unheaded tells of a column without a heading, or with nothing under it: a cell alone.
func (c *columnSide) unheaded(k int) bool {
	return c.head[k] == "" || len(c.bag(k)) == 0
}

// has tells whether some column has a heading.
func (c *columnSide) has(head string) bool {
	_, ok := c.at[head]
	return ok && head != ""
}

// bag counts what a column holds but its heading.
func (c *columnSide) bag(k int) map[string]int {
	if c.bags[k] == nil {
		m := map[string]int{}
		if c.filled == nil {
			c.filled = Columns(c.x.s)
		}
		rows := c.rows
		if !c.filled[k+1] {
			rows = 0 // a used range that spans the grid holds few of its columns
		}
		for r := 1; r <= rows; r++ {
			if r == c.headRow[k] || k >= c.x.s.RowLen(r) {
				continue
			}
			if v := c.x.key(r, k+1); v != "" {
				m[v]++
				c.sizes[k]++
			}
		}
		c.bags[k] = m
	}
	return c.bags[k]
}

// shared is the share of what two columns hold that is the same, of the
// shorter: rows added or removed leave it as it is. A column of a few cells is
// not one of many.
func shared(a *columnSide, i int, b *columnSide, j int) float64 {
	x, y := a.bag(i), b.bag(j)
	n, m := a.sizes[i], b.sizes[j]
	if n == 0 || m == 0 || max(n, m) > 4*min(n, m) {
		return 0
	}
	same := 0
	for h, k := range x {
		same += min(k, y[h])
	}
	return float64(same) / float64(min(n, m))
}

// alignColumns pairs the columns of two versions: the steps in order, then
// those that moved among the others, which it gives apart too (0-based), and
// so those paired by what they hold, whatever their rows (guessed): the rows,
// once paired, tell whether they are the same. not are pairs they told against.
func alignColumns(A, B side, ra, rb, ca, cb int, lostRefs bool, not map[[2]int]bool) (steps []step, moved [][2]int, guessed []guess) {
	a, b := newColumnSide(A, ra, ca), newColumnSide(B, rb, cb)
	inPlace := func() []step {
		out := make([]step, ca)
		for c := range out {
			out[c] = step{c, c}
		}
		return out
	}
	// stays tells whether the column in the same place is the same one,
	// though its heading is another: it holds the same, and no other column
	// with its heading holds more of it.
	stays := func(c int) bool {
		if not[[2]int{c, c}] {
			return false
		}
		s := shared(a, c, b, c)
		if s < 0.5 {
			return false
		}
		if j, ok := b.only(a.head[c]); ok {
			if shared(a, c, b, j) >= s {
				return false
			}
		} else if b.has(a.head[c]) {
			return false
		}
		if i, ok := a.only(b.head[c]); ok {
			return shared(a, i, b, c) < s
		}
		return !a.has(b.head[c])
	}
	if ca == cb {
		same := true
		for c := 0; c < ca && same; c++ {
			same = a.head[c] == b.head[c] && a.head[c] != "" || len(a.bag(c))+len(b.bag(c)) == 0 && a.head[c] == b.head[c] || stays(c)
		}
		if same {
			for c := range a.head {
				if a.head[c] != b.head[c] {
					guessed = append(guessed, guess{c, c, 0.5})
				}
			}
			return inPlace(), nil, guessed
		}
	}
	toB, toA := make([]int, ca), make([]int, cb)
	for i := range toB {
		toB[i] = -1
	}
	for j := range toA {
		toA[j] = -1
	}
	take := func(i, j int) { toB[i], toA[j] = j, i }
	for c := 0; c < min(ca, cb); c++ {
		// Two headings put in each other's place, over columns that stayed.
		if a.head[c] != b.head[c] && a.has(b.head[c]) && b.has(a.head[c]) && stays(c) {
			take(c, c)
		}
	}
	for i, h := range a.head {
		if _, ok := a.only(h); !ok || toB[i] >= 0 {
			continue
		}
		if j, ok := b.only(h); ok && toA[j] < 0 {
			take(i, j)
		}
	}
	pairs := func() (out [][2]int) {
		for i, j := range toB {
			if j >= 0 {
				out = append(out, [2]int{i, j})
			}
		}
		return out
	}
	// The rest, by what they hold: the most alike first.
	anchors := longestIncreasing(pairs())
	between := func(i, j int) bool { // the same columns known on either side
		x := sort.Search(len(anchors), func(k int) bool { return anchors[k][0] > i })
		y := sort.Search(len(anchors), func(k int) bool { return anchors[k][1] > j })
		return x == y
	}
	var restA, restB []int
	for i := range toB {
		if toB[i] < 0 && (a.head[i] != "" || len(a.bag(i)) > 0) {
			restA = append(restA, i)
		}
	}
	for j := range toA {
		if toA[j] < 0 && (b.head[j] != "" || len(b.bag(j)) > 0) {
			restB = append(restB, j)
		}
	}
	if len(restA)*len(restB) <= columnPairs {
		type likely struct {
			i, j  int
			score float64
		}
		var ls []likely
		for _, i := range restA {
			for _, j := range restB {
				s, head, near := shared(a, i, b, j), a.head[i] != "" && a.head[i] == b.head[j], between(i, j)
				switch {
				case not[[2]int{i, j}]:
					continue
				case head:
				case s < 0.5:
					continue
				case !near && len(a.bag(i)) < 2:
					continue // the one thing it holds, others may hold too
				}
				if head {
					s += 2
				}
				if near {
					s += 0.25
				}
				ls = append(ls, likely{i, j, s})
			}
		}
		sort.SliceStable(ls, func(x, y int) bool {
			if ls[x].score != ls[y].score {
				return ls[x].score > ls[y].score
			}
			return abs(ls[x].i-ls[x].j) < abs(ls[y].i-ls[y].j)
		})
		for _, l := range ls {
			if toB[l.i] < 0 && toA[l.j] < 0 {
				take(l.i, l.j)
				if a.head[l.i] != b.head[l.j] {
					g := guess{l.i, l.j, 0.5}
					if !between(l.i, l.j) {
						g.share = 0.6
					}
					guessed = append(guessed, g)
				}
			}
		}
	}
	// What has no heading and holds something else now: in its place between the same known
	// columns, as many of them in each version.
	pi, pj := -1, -1
	for _, m := range append(longestIncreasing(pairs()), [2]int{ca, cb}) {
		if m[0]-pi == m[1]-pj {
			for i, j := pi+1, pj+1; i < m[0]; i, j = i+1, j+1 {
				if toB[i] < 0 && toA[j] < 0 && a.unheaded(i) && b.unheaded(j) && !not[[2]int{i, j}] {
					take(i, j)
				}
			}
		}
		pi, pj = m[0], m[1]
	}
	all := pairs()
	if ca == cb {
		same := true
		for _, p := range all {
			same = same && p[0] == p[1]
		}
		if same {
			return inPlace(), nil, guessed
		}
	}
	inOrder := longestIncreasing(all)
	kept := map[[2]int]bool{}
	for _, p := range inOrder {
		kept[p] = true
	}
	outA, outB := map[int]bool{}, map[int]bool{}
	for _, p := range all {
		if !kept[p] {
			moved = append(moved, p)
			outA[p[0]], outB[p[1]] = true, true
		}
	}
	steps = gapColumns(a, b, inOrder, outA, outB, lostRefs, not)
	for _, p := range moved {
		steps = append(steps, step{p[0], p[1]})
	}
	return steps, moved, guessed
}

// gapColumns pairs the columns nothing told of, between those known: by their
// first values, the same or mostly alike (blank ones among them).
func gapColumns(a, b *columnSide, known [][2]int, outA, outB map[int]bool, lostRefs bool, not map[[2]int]bool) []step {
	ha, hb := firstValues(a.x, a.rows, a.cols), firstValues(b.x, b.rows, b.cols)
	sign := func(heads [][]string, out map[int]bool, alone string) []string {
		s := make([]string, len(heads))
		for c, h := range heads {
			s[c] = engine.RowKey(h[:min(3, len(h))]...)
			if out[c] {
				s[c] = engine.RowKey(alone, h[0]) // it is paired elsewhere
			}
		}
		return s
	}
	sa, sb := sign(ha, outA, "old"), sign(hb, outB, "new")
	var matches [][2]int
	pi, pj := 0, 0
	for _, m := range known {
		alignRange(sa, sb, pi, m[0], pj, m[1], &matches)
		matches = append(matches, m)
		pi, pj = m[0]+1, m[1]+1
	}
	alignRange(sa, sb, pi, a.cols, pj, b.cols, &matches)
	similar := func(i, j int) bool {
		if not[[2]int{i, j}] {
			return false
		}
		count := map[string]int{}
		for _, v := range ha[i] {
			count[v]++
		}
		same, lost := 0, 0
		for _, v := range hb[j] {
			if count[v] > 0 {
				count[v]--
				same++
			} else if lostRefs && refLost(v) {
				lost++
			}
		}
		if lost > 0 {
			// Formulas that lost a reference pair with old formulas left over.
			left := 0
			for v, n := range count {
				if n > 0 && formulaKey(v) && !refLost(v) {
					left += n
				}
			}
			same += min(lost, left)
		}
		n := max(len(ha[i]), len(hb[j]))
		return n > 0 && same*2 >= n
	}
	return pairUpSkipping(a.cols, b.cols, matches, similar, outA, outB)
}

// firstValues are the first values of each column, from the top: read off the
// cells stored, row by row, so a column that holds nothing costs nothing.
func firstValues(x side, rows, cols int) [][]string {
	out := make([][]string, cols)
	full := 0
	for r := 1; r <= rows && full < cols; r++ {
		for c := 1; c <= min(cols, x.s.RowLen(r)); c++ {
			if len(out[c-1]) >= 20 {
				continue
			}
			if k := x.key(r, c); k != "" {
				if out[c-1] = append(out[c-1], k); len(out[c-1]) == 20 {
					full++
				}
			}
		}
	}
	return out
}

func abs(n int) int { return max(n, -n) }
