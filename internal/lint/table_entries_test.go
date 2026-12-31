package lint

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestMissingFormulaInExcelTable(t *testing.T) {
	for _, tc := range []struct {
		formula string
		want    bool
	}{
		{"=[@Qty]*2", true},
		{"=[[#This Row],Qty]*2", true}, // XlsxWriter
		{"=Orders[[#This Row],[Qty]]*2", true},
		{"=SUM([@[Cost]:[Qty]])", true},
		{"=[@Cost]*2", false}, // no input on this row
		{"=SUM(Orders[Qty])", false},
		{"=LEN(\"[@Qty]\")", false},
	} {
		f := tc.formula
		wb := book(
			[]any{"Cost", "Qty", "Net"},
			[]any{2, 3, f},
			[]any{2, 4, f},
			[]any{nil, 5, nil},
			[]any{3, 6, f},
		)
		s := wb.Sheets[0]
		s.Tables = []grid.NamedTable{{Name: "Orders", Range: s.Used(), Columns: []string{"Cost", "Qty", "Net"}}}
		got := rules(Check(wb, Options{}))["missing-formula"]
		if !tc.want && len(got) == 0 {
			continue
		}
		if !tc.want || len(got) != 1 || len(got[0].Cells) != 1 || got[0].Cells[0] != "C4" {
			t.Errorf("%s: missing-formula = %+v, want C4: %t", f, got, tc.want)
		}
	}
}
