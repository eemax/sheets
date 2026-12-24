package xlsx

import (
	"bytes"
	"cmp"
	"math/rand/v2"
	"slices"
	"sort"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// A sort in runs side by side gives what one stable sort gives, by the plain reading
// of Excel's order.
func TestSortAsPlainly(t *testing.T) {
	texts := []string{"a", "A", "b", "", "ä", "z", "10", "２", "å"}
	for round := range 60 {
		rnd := rand.New(rand.NewPCG(uint64(round), 9))
		n := []int{0, 1, 2, 50, 2048, 2049, 9000, 30001}[round%8]
		s := grid.NewSheet("S")
		for row := 1; row <= n; row++ {
			for col := 1; col <= 2; col++ {
				c := grid.Cell{}
				switch rnd.IntN(6) {
				case 0:
					c = grid.Cell{Kind: grid.Text, Text: texts[rnd.IntN(len(texts))]}
				case 1:
					c = grid.Cell{Kind: grid.Bool, Bool: rnd.IntN(2) == 0}
				case 2:
					c = grid.Cell{Kind: grid.Error, Text: "#N/A"}
				case 3, 4:
					c = grid.Cell{Kind: grid.Number, Num: float64(rnd.IntN(200))}
				}
				s.Set(row, col, c)
			}
		}
		wb := &grid.Workbook{Sheets: []*grid.Sheet{s}}
		keys := []SortKey{{Col: 1, Desc: round%3 == 0}, {Col: 2, Desc: round%2 == 0}}[:1+round%2]
		none := func(int, int) (grid.Cell, bool) { return grid.Cell{}, false }
		got, err := OrderRows(wb, "S", grid.Range{R1: 1, C1: 1, R2: n, C2: 2}, nil, keys, none)
		if err != nil {
			t.Fatal(err)
		}
		of := newSortValues()
		want := make([]int, n)
		for i := range want {
			want[i] = i + 1
		}
		sort.SliceStable(want, func(a, b int) bool {
			for _, k := range keys {
				x, y := of.of(s.At(want[a], k.Col)), of.of(s.At(want[b], k.Col))
				c := cmp.Or(cmp.Compare(x.class, y.class), cmp.Compare(x.num, y.num), bytes.Compare(x.key, y.key))
				if k.Desc && x.class < 4 && y.class < 4 {
					c = -c
				}
				if c != 0 {
					return c < 0
				}
			}
			return false
		})
		if !slices.Equal(got, want) {
			t.Fatalf("round %d: %d rows by %v stand otherwise", round, n, keys)
		}
		// Some of the rows, in the order they have among all.
		var some, left []int
		for row := 1; row <= n; row++ {
			if rnd.IntN(3) == 0 {
				some = append(some, row)
			}
		}
		for _, row := range want {
			if _, in := slices.BinarySearch(some, row); in {
				left = append(left, row)
			}
		}
		if some == nil {
			continue
		}
		if got, err = OrderRows(wb, "S", grid.Range{R1: 1, C1: 1, R2: n, C2: 2}, some, keys, none); err != nil || !slices.Equal(got, left) {
			t.Fatalf("round %d: %d of %d rows by %v stand otherwise (%v)", round, len(some), n, keys, err)
		}
	}
}
