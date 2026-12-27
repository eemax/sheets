package xlsx

import (
	"reflect"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// A reader passed over for following its own row, or for taking a range
// as a set, can still follow other changes to the very same range.
func TestSpreadAfterReordering(t *testing.T) {
	s := grid.NewSheet("Data")
	s.Set(1, 27, grid.Cell{Formula: "MATCH(9,A1:A3,0)"})
	s.Set(1, 28, grid.Cell{Formula: "SUM(A1:A3)"})
	s.Set(1, 29, grid.Cell{Formula: "SUM(A1:Z3)"})
	s.Set(1, 30, grid.Cell{Formula: "INDEX(A1:A3,1)"})
	tr := NewTracer(&grid.Workbook{Sheets: []*grid.Sheet{s}})
	block := grid.Range{R1: 1, C1: 1, R2: 3, C2: 27}
	row := func(n int) grid.Range { return grid.Range{R1: n, C1: 1, R2: n, C2: 1} }
	first := Source{Sheet: s.Name, Range: row(1), Readers: true, Reordered: block, Carried: []grid.Range{block}}
	second := Source{Sheet: s.Name, Range: row(2), Readers: true, Reordered: block, Carried: []grid.Range{row(2)}}
	edit := Source{Sheet: s.Name, Range: row(3)}
	want := map[At]int{{s.Name, 1, 27}: 1, {s.Name, 1, 28}: 2, {s.Name, 1, 29}: 2, {s.Name, 1, 30}: 0}
	if got := tr.Spread([]Source{first, second, edit}); !reflect.DeepEqual(got, want) {
		t.Errorf("got %v, want %v", got, want)
	}
	// A second sort runs beyond the end of both sums.
	second.Carried = first.Carried
	second.Reordered.R2++
	want[At{s.Name, 1, 27}] = 2
	want[At{s.Name, 1, 28}], want[At{s.Name, 1, 29}] = 1, 1
	if got := tr.Spread([]Source{first, second, edit}); !reflect.DeepEqual(got, want) {
		t.Errorf("got %v, want %v", got, want)
	}
}
