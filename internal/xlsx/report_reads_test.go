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

func TestReportReadsFilledColumns(t *testing.T) {
	s := grid.NewSheet("Data")
	s.Set(2049, 2, grid.Cell{Formula: "Rates!A2*2"})
	wb := &grid.Workbook{Sheets: []*grid.Sheet{s, grid.NewSheet("Rates")}}
	area := grid.Range{R1: 2, R2: 2049, C1: 3, C2: 3}
	for _, f := range []string{"B2*2", "TODAY()-B{r}", `INDIRECT("B"&ROW())`, "OFFSET($A$1,ROW()-1,1)", "INDIRECT(ADDRESS(ROW(),2))"} {
		var reads ReportReads
		reads.Watch(wb, "Data", area, f)
		if reads.Reaches("Data", grid.Range{R1: 2, R2: 2049, C1: 4, C2: 4}) ||
			!reads.Reaches("Data", grid.Range{R1: 2049, R2: 2049, C1: 2, C2: 2}) ||
			!reads.Reaches("Rates", grid.Range{R1: 2, R2: 2, C1: 1, C2: 1}) {
			t.Errorf("%s: expected only the filled column and its transitive inputs", f)
		}
	}
	for _, f := range []string{`INDIRECT("B2:B3")`, `INDIRECT("A"&B2)`, `INDIRECT("A"&RANDBETWEEN(1,3))`, "OFFSET(A2,B2,1)", "SUM(A2:OFFSET(A2,0,4))", "SUMIF(A2:A4,1,OFFSET(B2,0,1))"} {
		var reads ReportReads
		reads.Watch(wb, "Data", area, f)
		if !reads.Reaches("Data", grid.Range{R1: 2, R2: 2, C1: 9, C2: 9}) {
			t.Errorf("%s: do not share a save for an uncertain reference or spill", f)
		}
	}
}
