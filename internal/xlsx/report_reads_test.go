package xlsx

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestReportReads(t *testing.T) {
	s := grid.NewSheet("Data")
	s.Set(2, 2, grid.Cell{Formula: "A2*Rate"})
	wb := &grid.Workbook{
		Sheets: []*grid.Sheet{s, grid.NewSheet("Rates")},
		Names:  []grid.DefinedName{{Name: "Rate", Ref: "Rates!$A$1"}},
	}
	var reads ReportReads
	reads.Watch(wb, "Data", grid.Range{R1: 2, R2: 3, C1: 3, C2: 3}, "B2+1")
	for _, tc := range []struct {
		sheet    string
		row, col int
		want     bool
	}{
		{"data", 2, 3, true},  // output
		{"Data", 3, 2, true},  // reference shifted down
		{"Data", 2, 1, true},  // through the formula in B2
		{"RATES", 1, 1, true}, // through its defined name
		{"Data", 3, 1, false},
		{"Rates", 2, 1, false},
		{"Data", 4, 3, false},
	} {
		at := grid.Range{R1: tc.row, R2: tc.row, C1: tc.col, C2: tc.col}
		if reads.Reaches(tc.sheet, at) != tc.want {
			t.Errorf("%s!%s: want reached %v", tc.sheet, at, tc.want)
		}
	}
	for _, f := range []string{"INDIRECT(A2)", "SUM(A:A)"} {
		var dynamic ReportReads
		dynamic.Watch(wb, "Data", grid.Range{R1: 2, R2: 2, C1: 3, C2: 3}, f)
		if !dynamic.Reaches("Data", grid.Range{R1: 7, R2: 7, C1: 4, C2: 4}) {
			t.Errorf("%s should end the run before any later value edit", f)
		}
	}
}
