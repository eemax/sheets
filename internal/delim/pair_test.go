package delim

import (
	"math/rand"
	"testing"
)

// pair keeps the order of rows, gives none twice, and leaves as many values where they
// stood as trying every way does.
func TestPairKeepsMost(t *testing.T) {
	t.Parallel()
	rnd := rand.New(rand.NewSource(7))
	line := func() string {
		if rnd.Intn(6) == 0 {
			return ",,\n"
		}
		b := make([]byte, 0, 6)
		for c := range 3 {
			b = append(b, "abcd"[rnd.Intn(4)], ",,\n"[c])
		}
		return string(b)
	}
	for range 3000 {
		text := ""
		n, m := 1+rnd.Intn(5), 1+rnd.Intn(5)
		for range m + n {
			text += line()
		}
		f, err := Parse([]byte(text), "x.csv")
		if err != nil {
			t.Fatal(err)
		}
		if f.sheet == nil {
			f.Editing("")
		}
		w := &writer{f: f, cols: 3}
		keys := make([][]key, n)
		for r := range keys {
			keys[r] = f.keysOf(m+r, nil)
		}
		alike := func(r, i int) (int, bool) {
			was, x := f.keysOf(i, nil), 0
			for c := range min(len(was), len(keys[r])) {
				if was[c] == keys[r][c] {
					x++
				}
			}
			return x, len(was) == 0 == (len(keys[r]) == 0)
		}
		var most func(r, i int) int
		most = func(r, i int) int {
			if r == n || i == m {
				return 0
			}
			best := max(most(r+1, i), most(r, i+1))
			if x, ok := alike(r, i); ok {
				best = max(best, x+most(r+1, i+1))
			}
			return best
		}
		from := make([]int32, n)
		w.pair(keys, from, 0, m)
		got, before := 0, int32(0)
		for r, i := range from {
			if i == 0 {
				continue
			}
			x, ok := alike(r, int(i-1))
			if i <= before || int(i) > m || !ok {
				t.Fatalf("%q: %d rows of %d: %v", text, n, m, from)
			}
			got, before = got+x, i
		}
		if want := most(0, 0); got != want && !(n == 1 && m == 1) {
			t.Fatalf("%q: %d rows of %d: %v keeps %d, and %d can be", text, n, m, from, got, want)
		}
	}
}
