package xlsx

import (
	"fmt"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
)

func TestCheckKeepsColumnsBetweenArrays(t *testing.T) {
	work := func(n int) int {
		s := grid.NewSheet("Data")
		wb := &grid.Workbook{Sheets: []*grid.Sheet{s}, Formats: []grid.Format{{}}}
		for i := 1; i <= n; i++ {
			s.Set(i, 1, grid.Cell{Kind: grid.Text, Text: fmt.Sprint("k", i)})
			s.Set(i, 2, grid.Cell{Kind: grid.Text, Text: "a"})
			s.Set(i, 3, grid.Cell{Kind: grid.Number, Num: float64(i), Formula: fmt.Sprintf("MATCH(A%d&B%d,A:A&B:B,0)", i, i)})
			s.Arrays = append(s.Arrays, grid.Range{R1: i, C1: 3, R2: i, C2: 3})
		}
		res := &CheckResult{}
		steps := compare(wb, res, time.Hour)
		if res.Agreed != n {
			t.Fatalf("%d of %d agreed", res.Agreed, n)
		}
		return steps
	}
	if small, big := work(500), work(2000); big > 6*small {
		t.Fatalf("four times the lookups took %d steps after %d", big, small)
	}
}

// The result of evaluating an array for comparison must never stand in
// for what the file actually stored in a spill child.
func TestCheckReadsStoredArrayChildren(t *testing.T) {
	s := grid.NewSheet("Data")
	wb := &grid.Workbook{Sheets: []*grid.Sheet{s}, Formats: []grid.Format{{}}}
	s.Set(1, 1, grid.Cell{Kind: grid.Number, Num: 1, Formula: "SEQUENCE(2)"})
	s.Arrays = []grid.Range{{R1: 1, C1: 1, R2: 2, C2: 1}}
	s.Set(2, 1, grid.Cell{Kind: grid.Number, Num: 9})
	s.Set(2, 2, grid.Cell{Kind: grid.Number, Num: 10, Formula: "A2+1"})
	res := &CheckResult{}
	compare(wb, res, time.Hour)
	if res.Agreed != 2 {
		t.Fatalf("compared %d, agreed %d, differences %v", res.Compared, res.Agreed, res.Differ)
	}
}
