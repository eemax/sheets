package formula

import (
	"fmt"
	"math/rand"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// A deletion names original rows. Compare moving a reference once with
// moving it through every call, including both ends gone with rows left
// between, adjacent runs, references on another sheet and whole rows.
func TestDeleteRowsTogether(t *testing.T) {
	rng := rand.New(rand.NewSource(23))
	for range 100 {
		var runs []grid.Run
		for i := 24; i > 0; {
			a := max(1, i-rng.Intn(4))
			runs = append(runs, grid.Run{From: a, To: i})
			i = a - 1 - rng.Intn(4)
		}
		d := grid.Deleted(runs)
		for r := 1; r <= 26; r++ {
			s := rng.Intn(26) + 1
			text := fmt.Sprintf("SUM(A%d:B$%d,Sheet!$A$%d:$A%d,B:B,Other!A%d:B%d,%d:%d)+B%d", r, s, s, r, r, s, r, s, r)
			want := text
			now, kept := r, true
			for _, cut := range runs {
				want = DeleteLines(want, "Sheet", "Sheet", false, cut.From, cut.To)
				if r > cut.To {
					now -= cut.To - cut.From + 1
				} else if r >= cut.From {
					kept = false
				}
			}
			if got := DeleteRows(text, "Sheet", "Sheet", d); got != want {
				t.Fatalf("%s after %v: %s, separately %s", text, runs, got, want)
			}
			if n, ok := d.Now(r); ok != kept || kept && (n != now || d.Then(n) != r) {
				t.Fatalf("row %d after %v: %d, %t; want %d, %t", r, runs, n, ok, now, kept)
			}
		}
	}
}
