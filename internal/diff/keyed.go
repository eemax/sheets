package diff

import (
	"math"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
)

// Rows that changed are known by their keys: what one row alone holds in a
// column, in both versions (a name, a number of an order), says which row it
// is wherever a sort took it. Rows without such are paired with the row most
// like them.

// rowPairs bounds the rows without a key, of one version times the other's,
// that are compared with each other.
const rowPairs = 250_000

// sameKeyRows is how many rows of each version may hold a value for it to be
// looked at as a sign of which row is which.
const sameKeyRows = 8

// keyRows pairs the rows (0-based) of two versions that matches leave over.
// more tells that some were left because there were too many to compare. heads
// are the rows of the headings (1-based; 0 for none).
func keyRows(A, B side, ra, rb int, cols [][2]int, heads [2]int, matches [][2]int, blankA, blankB []bool) (pairs [][2]int, more bool) {
	inA, inB := make([]bool, ra), make([]bool, rb)
	for _, m := range matches {
		inA[m[0]], inB[m[1]] = true, true
	}
	rest := func(in, blank []bool) (out []int) {
		for i := range in {
			if !in[i] && !blank[i] {
				out = append(out, i)
			}
		}
		return out
	}
	restA, restB := rest(inA, blankA), rest(inB, blankB)
	if len(restA) == 0 || len(restB) == 0 {
		return nil, false
	}
	read := func(x side, rows []int, pick int) map[int][]string {
		out := make(map[int][]string, len(rows))
		for _, r := range rows {
			ks := make([]string, len(cols))
			for k, p := range cols {
				ks[k] = x.key(r+1, p[pick])
			}
			out[r] = ks
		}
		return out
	}
	ka, kb := read(A, restA, 0), read(B, restB, 1)
	take := func(i, j int) {
		pairs = append(pairs, [2]int{i, j})
		inA[i], inB[j] = true, true
	}
	typed := func(k string) bool { return k != "" && !formulaKey(k) }
	// The headings, some of them others now, are the headings still.
	if x, y := ka[heads[0]-1], kb[heads[1]-1]; x != nil && y != nil {
		for c := range cols {
			if typed(x[c]) && x[c] == y[c] {
				take(heads[0]-1, heads[1]-1)
				break
			}
		}
	}
	// Of many rows, with none known to have moved: the row in the same place
	// between those known, one cell of it changed, is that row.
	known := append([][2]int{}, matches...)
	sort.Slice(known, func(x, y int) bool { return known[x][0] < known[y][0] })
	sorted := false
	for k := 1; k < len(known) && !sorted; k++ {
		sorted = known[k][1] < known[k-1][1]
	}
	if sorted || len(restA) < manyRows {
		known = nil
	}
	known = append(known, [2]int{ra, rb})
	pi, pj := 0, 0
	for _, m := range known {
		if len(known) > 1 && m[0]-pi == m[1]-pj {
			for k := 0; pi+k < m[0]; k++ {
				x, y := ka[pi+k], kb[pj+k]
				if x == nil || y == nil || inA[pi+k] || inB[pj+k] {
					continue
				}
				same, other := 0, 0
				for c := range cols {
					if x[c] != y[c] {
						other++
					} else if typed(x[c]) {
						same++
					}
				}
				if other <= 1 && same > 0 {
					take(pi+k, pj+k)
				}
			}
		}
		pi, pj = m[0]+1, m[1]+1
	}
	restA, restB = rest(inA, blankA), rest(inB, blankB)
	if len(restA) == 0 || len(restB) == 0 {
		return pairs, false
	}
	// What each column holds in the rows left over, and in all of them.
	type held struct {
		a, b       []int // the rows left over with it
		allA, allB int
	}
	signs := make([]map[string]*held, len(cols))
	varied := make([]float64, len(cols)) // the share of a column's values that are other ones
	key := -1                            // the first column whose every value is one row's
	for c, p := range cols {
		m := map[string]*held{}
		for _, i := range restA {
			if k := ka[i][c]; k != "" {
				if m[k] == nil {
					m[k] = &held{}
				}
				m[k].a = append(m[k].a, i)
			}
		}
		for _, j := range restB {
			if h := m[kb[j][c]]; h != nil {
				h.b = append(h.b, j)
			}
		}
		count := func(x side, rows, col int, add func(*held)) (n, kinds int) {
			seen := map[string]bool{}
			for r := 1; r <= rows; r++ {
				k := x.key(r, col)
				if k == "" {
					continue
				}
				if typed(k) {
					n++
					seen[k] = true
				}
				if h := m[k]; h != nil {
					add(h)
				}
			}
			return n, len(seen)
		}
		n1, k1 := count(A, ra, p[0], func(h *held) { h.allA++ })
		n2, k2 := count(B, rb, p[1], func(h *held) { h.allB++ })
		if key < 0 && min(n1, n2) > 2 && k1*20 >= n1*19 && k2*20 >= n2*19 {
			key = c
		}
		varied[c] = float64(k1+k2+1) / float64(n1+n2+1)
		signs[c] = m
	}
	// weight is how much a value two rows share says of their being one row.
	weight := func(c int, k string) float64 {
		h := signs[c][k]
		if h == nil {
			return 0
		}
		w := 1 / float64(max(h.allA, h.allB, 1))
		w *= varied[c]
		if engine.IsTextKey(k) {
			w *= 2
		}
		if c == key && h.allA == 1 && h.allB == 1 {
			w *= 2
		}
		return w
	}
	type likely struct {
		i, j         int
		score, apart float64
	}
	judge := func(i, j int, any bool) (likely, bool) {
		l := likely{i: i, j: j}
		same, used, keyed, alone := 0, 0, false, false
		for c := range cols {
			x, y := ka[i][c], kb[j][c]
			if x == "" && y == "" {
				continue
			}
			used++
			if x == y {
				same++
				l.score += weight(c, x)
				keyed = keyed || c == key && typed(x)
				if h := signs[c][x]; typed(x) && h != nil && h.allA == 1 && h.allB == 1 {
					alone = true // no other row has it
				}
			} else if alike(A, i+1, cols[c][0], B, j+1, cols[c][1]) || lostRef(x, y) {
				same++
			}
		}
		return l, keyed || same*2 >= used && (l.score > 0 || any) || alone && same*3 >= used
	}
	// apart is how far what two rows do not share is from being the same.
	apart := func(l likely) (d float64) {
		for c, p := range cols {
			if ka[l.i][c] != kb[l.j][c] {
				d += unlike(A.s.At(l.i+1, p[0]), B.s.At(l.j+1, p[1]))
			}
		}
		return d
	}
	// undecided leaves out, for good, the rows of pairs as likely as others that would
	// tell of another change.
	undecided := func(ls []likely) {
		var out [][2]int
		byOld, byNew := map[int]int{}, map[int]int{}
		for _, l := range ls {
			if j, ok := byOld[l.i]; !ok {
				byOld[l.i] = l.j
			} else if !slices.Equal(kb[j], kb[l.j]) {
				out = append(out, [2]int{l.i, l.j}, [2]int{l.i, j})
			}
			if i, ok := byNew[l.j]; !ok {
				byNew[l.j] = l.i
			} else if !slices.Equal(ka[i], ka[l.i]) {
				out = append(out, [2]int{l.i, l.j}, [2]int{i, l.j})
			}
		}
		for _, p := range out {
			inA[p[0]], inB[p[1]] = true, true
		}
	}
	pick := func(ls []likely) {
		sort.SliceStable(ls, func(x, y int) bool { return ls[x].score > ls[y].score })
		for len(ls) > 0 {
			// Those as likely as each other: first the ones whose cells changed least.
			n := 1
			for n < len(ls) && ls[n].score == ls[0].score {
				n++
			}
			tied := slices.DeleteFunc(ls[:n:n], func(l likely) bool { return inA[l.i] || inB[l.j] })
			ls = ls[n:]
			if len(tied) > 1 {
				for k := range tied {
					tied[k].apart = apart(tied[k])
				}
				sort.SliceStable(tied, func(x, y int) bool {
					if tied[x].apart != tied[y].apart {
						return tied[x].apart < tied[y].apart
					}
					return abs(tied[x].i-tied[x].j) < abs(tied[y].i-tied[y].j)
				})
			}
			for k := 0; k < len(tied); {
				to := k + 1
				for to < len(tied) && tied[to].apart == tied[k].apart {
					to++
				}
				same := tied[k:to]
				k = to
				if sorted && len(same) > 1 {
					// Their places say nothing after a sort: rows that might as well be
					// others are not paired by a guess.
					undecided(same)
				}
				for _, l := range same {
					if !inA[l.i] && !inB[l.j] {
						take(l.i, l.j)
					}
				}
			}
		}
	}
	var ls []likely
	seen := map[[2]int]bool{}
	for c := range cols {
		for _, i := range restA {
			h := signs[c][ka[i][c]]
			if h == nil || len(h.a) > sameKeyRows || len(h.b) > sameKeyRows {
				continue
			}
			for _, j := range h.b {
				if p := [2]int{i, j}; !seen[p] {
					seen[p] = true
					if l, ok := judge(i, j, false); ok {
						ls = append(ls, l)
					}
				}
			}
		}
	}
	pick(ls)
	if i, j := heads[0]-1, heads[1]-1; ka[i] != nil && kb[j] != nil && !inA[i] && !inB[j] {
		take(i, j) // every heading another
	}
	restA, restB = rest(inA, blankA), rest(inB, blankB)
	if len(restA)*len(restB) > rowPairs {
		return pairs, true
	}
	ls = ls[:0]
	for _, i := range restA {
		for _, j := range restB {
			if l, ok := judge(i, j, true); ok {
				ls = append(ls, l)
			}
		}
	}
	pick(ls)
	return pairs, false
}

// unlike is how far two cells are from holding the same: 0 for the same, 1 for nothing alike.
func unlike(x, y *grid.Cell) float64 {
	if x == nil || y == nil || x.Formula != "" || y.Formula != "" || x.Kind != y.Kind {
		return 1
	}
	switch x.Kind {
	case grid.Number:
		if x.Num == y.Num {
			return 0
		}
		return min(math.Abs(x.Num-y.Num)/max(math.Abs(x.Num), math.Abs(y.Num)), 1)
	case grid.Text:
		head, tail := sharedEnds(x.Text, y.Text)
		n := max(len(x.Text), len(y.Text))
		return 1 - float64(min(head+tail, min(len(x.Text), len(y.Text))))/float64(max(n, 1))
	}
	return 1
}

// manyRows is how many rows changed are told by their place first.
const manyRows = 1000

// Gap is what two versions of a sheet hold that could not be compared: which
// lines became which cannot be told.
type Gap struct {
	Old string `json:"old"` // cells of the old version
	New string `json:"new"` // and of the new one
	Why string `json:"why"`
}

// NotCompared tells what of a sheet's two versions the pairing of its lines
// leaves without comparison: most of its columns, or of its rows, are only in
// one version or the other, so what changed in them cannot be named.
func NotCompared(p SheetPair) []Gap {
	if p.Old == nil || p.New == nil {
		return nil
	}
	ua, ub := p.Old.Used(), p.New.Used()
	whole := func(why string) []Gap { return []Gap{{ua.String(), ub.String(), why}} }
	// few tells whether most lines of both versions are left over.
	few := func(ps []Pair, heldA, heldB func(int) bool) (gone, come []int, paired int) {
		for _, q := range ps {
			x, y := q.Old > 0 && heldA(q.Old), q.New > 0 && heldB(q.New)
			switch {
			case q.New == 0 && x:
				gone = append(gone, q.Old)
			case q.Old == 0 && y:
				come = append(come, q.New)
			case x && y:
				paired++
			}
		}
		return gone, come, paired
	}
	onlyOne := func(ps []Pair) bool {
		a, b := false, false
		for _, q := range ps {
			a, b = a || q.New == 0, b || q.Old == 0
		}
		return a && b
	}
	if onlyOne(p.Cols) {
		ha, hb := Columns(p.Old), Columns(p.New)
		gone, come, paired := few(p.Cols, func(c int) bool { return ha[c] }, func(c int) bool { return hb[c] })
		if len(gone) > 0 && len(come) > 0 && paired < min(len(gone), len(come)) {
			return whole("too few columns have a heading or values alike to tell which became which")
		}
	}
	if len(p.Blocks) > 0 || !onlyOne(p.Rows) {
		return nil
	}
	held := func(s *grid.Sheet) func(int) bool {
		return func(r int) bool {
			for c := 1; c <= s.RowLen(r); c++ {
				if !s.At(r, c).IsEmpty() {
					return true
				}
			}
			return false
		}
	}
	gone, come, paired := few(p.Rows, held(p.Old), held(p.New))
	if len(gone) == 0 || len(come) == 0 || !p.Crowded && paired >= min(len(gone), len(come)) {
		return nil
	}
	if paired == 0 {
		return whole("no row of the one is like a row of the other")
	}
	why := "too few rows are alike to tell which became which"
	if p.Crowded {
		why = "too many rows changed, with no value of their own that says which is which"
	}
	return []Gap{{lineRuns(gone), lineRuns(come), why}}
}

// lineRuns names rows: 2:5, 9:9 and 12 more.
func lineRuns(rows []int) string {
	sort.Ints(rows)
	var rs []grid.Run
	for _, r := range rows {
		rs = grid.AddRun(rs, r, r)
	}
	var say []string
	for k, r := range rs {
		if k == 5 {
			say = append(say, "and more")
			break
		}
		say = append(say, grid.LineText(false, r.From, r.To))
	}
	return "rows " + strings.Join(say, ", ")
}
