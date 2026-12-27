package grid

import (
	"testing"
	"time"

	"github.com/eemax/sheets/internal/testwork"
)

// Where a cell is folded away is found at once, however many groups there are.
func TestFoldedAwayOfManyGroups(t *testing.T) {
	const groups = 50_000
	s := &Sheet{Name: "S"}
	for g := range groups {
		from := g*4 + 1
		s.Outline.Rows = append(s.Outline.Rows, Level{from, from, 1}, Level{from + 1, from + 1, 2}, Level{from + 2, from + 2, 1})
		s.Outline.FoldedRows = append(s.Outline.FoldedRows, from+3)
		s.HiddenRows = append(s.HiddenRows, Run{from, from + 2})
	}
	start := testwork.CPU()
	f := s.Folded()
	for row := 1; row <= groups*4; row++ {
		g, away := f.Away(row, 1)
		if away != (row%4 != 0) {
			t.Fatalf("row %d: away %v", row, away)
		}
		if from := (row-1)/4*4 + 1; away && (g.From != from || g.To != from+2) {
			t.Fatalf("row %d: in %s, want the outermost folded group", row, g.Lines())
		}
	}
	if d := testwork.CPU() - start; d > 3*time.Second {
		t.Errorf("took %s", d)
	}
	// An open group with a folded one in it.
	in := &Sheet{Name: "S", HiddenRows: []Run{{3, 4}}}
	in.Outline.Rows = []Level{{2, 2, 1}, {3, 4, 2}, {5, 6, 1}}
	in.Outline.FoldedRows = []int{5}
	if g, ok := in.Folded().Away(3, 1); !ok || g.From != 3 || g.To != 4 {
		t.Errorf("row 3 is in %v, %v; want 3:4", g, ok)
	}
	if _, ok := in.Folded().Away(6, 1); ok {
		t.Error("row 6 shows")
	}
}
