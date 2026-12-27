package xlsx

import (
	"math/rand/v2"
	"testing"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Addresses of later commands can fall inside earlier gaps. Compare
// both the line map and its use for references to one insert at a time.
func TestInsertsInOrder(t *testing.T) {
	rng := rand.New(rand.NewPCG(30, 3))
	for round := range 80 {
		m := insertMap{sheet: "A B", cols: round%2 == 0}
		for range 2 + rng.IntN(24) {
			m.ops = append(m.ops, LineOp{At: 1 + rng.IntN(80), N: 1 + rng.IntN(5)})
		}
		m.before = boundaries(m.ops)
		for line := 1; line < 100; line++ {
			want := line
			for _, op := range m.ops {
				if want >= op.At {
					want += op.N
				}
			}
			if got := m.line(line); got != want {
				t.Fatalf("%v: %d became %d, want %d", m.ops, line, got, want)
			}
		}
		for _, text := range []string{
			"SUM($B$5:E22,C7,$B19,B$24,Z:AA,3:11)",
			"SUM('A B'!A1:$XFD$1048576,'A B'!C3:C40,Other!F11)",
			"XFC1048573+SUM(XFC1:XFD1,B1048570:B1048576)",
			"SUM(B9:A1,$AA$27:B15,'A B'!D12:A4)",
			"SUM('A B'!A1:'A B'!B2,A:A,1:1)",
			"IF(C4>2,\"A1\",SHEET2!D4)",
		} {
			for _, home := range []string{"A B", "Other", ""} {
				want := text
				for _, op := range m.ops {
					want = formula.InsertLines(want, home, m.sheet, m.cols, op.At, op.N)
				}
				if got := m.rewrite(text, home); got != want {
					t.Fatalf("%v on %s: %s became %s, want %s", m.ops, home, text, got, want)
				}
			}
		}
		r := grid.Range{R1: 1 + rng.IntN(20), C1: 1 + rng.IntN(20), R2: 22 + rng.IntN(40), C2: 22 + rng.IntN(40)}
		want, hit := r, false
		for _, op := range m.ops {
			if m.cols {
				hit = hit || parted(want.C1, want.C2, op.At, op.N, grid.MaxCols)
			} else {
				hit = hit || parted(want.R1, want.R2, op.At, op.N, grid.MaxRows)
			}
			moved, err := grid.ParseRange(formula.InsertLines(want.String(), m.sheet, m.sheet, m.cols, op.At, op.N))
			if err != nil {
				t.Fatal(err)
			}
			want = moved
		}
		if m.hit(r) != hit {
			t.Fatalf("%v: %s hit %t, want %t", m.ops, r, !hit, hit)
		}
	}
}
