package formula

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestMapRanges(t *testing.T) {
	grow := func(r CellRange) grid.Range {
		if r.Sheet == "Log" && r.R2 == 9 {
			r.R2 = 10
		}
		return r.Range
	}
	for _, c := range [][2]string{
		{"SUMIFS(Log!$C$2:$C$9,Log!$B$2:$B$9,A2)", "SUMIFS(Log!$C$2:$C$10,Log!$B$2:$B$10,A2)"},
		{"SUM('Log'!C2:C9)/SUM(C2:C9)", "SUM('Log'!C2:C10)/SUM(C2:C9)"},
		{"SUM(Log!C2:C8)", "SUM(Log!C2:C8)"},
		{"SUM([1]Log!C2:C9)", "SUM([1]Log!C2:C9)"},
		{`COUNTIF(Log!C2:C9,"Log!C2:C9")`, `COUNTIF(Log!C2:C10,"Log!C2:C9")`},
		{"SUM(Log!C:C,Log!9:9)", "SUM(Log!C:C,Log!9:9)"},
	} {
		if got := MapRanges(c[0], "Other", grow); got != c[1] {
			t.Errorf("%s: %s, want %s", c[0], got, c[1])
		}
	}
}
