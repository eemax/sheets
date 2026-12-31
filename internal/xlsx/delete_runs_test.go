package xlsx

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestRowDeletesReads(t *testing.T) {
	sh := &grid.Sheet{Name: "Data"}
	sh.Set(2, 1, grid.Cell{Kind: grid.Number, Num: 7})
	sh.Set(2, 2, grid.Cell{Kind: grid.Number, Num: 10, Formula: "SUM(A2:A9)"})
	sh.Set(2, 3, grid.Cell{Pending: true})
	d := &RowDeletes{sheet: sh.Name, wb: &grid.Workbook{Sheets: []*grid.Sheet{sh}}}
	if !d.Add("Data", 9, 9) || !d.Add("Data", 4, 5) {
		t.Fatal("did not begin a bottom-up run")
	}
	for _, tc := range []struct {
		text string
		ok   bool
	}{
		{"$A2*2", true}, {"IF(A2>0,MOD(A2,2),0)", true}, {"SUM(E2:F2)", true},
		{"SUM(A2:A2:F2)", false}, {"SUM(A2 : F2)", false},
		{"SUM(A2:A9)", false}, {"B2*2", false}, {"SUM(A2:C2)", false},
		{"C2", false}, {"D2", false}, {"Other!A2", false}, {"A2+Rate", false},
		{"A2+SUM(Orders[Qty])", false}, {"SUM(A:A)", false},
		{"OFFSET(A2,7,0)", false}, {`A2+INDIRECT("A9")`, false}, {"A2+RAND()", false},
	} {
		sh.Set(2, 4, grid.Cell{Kind: grid.Number, Num: 14, Formula: tc.text})
		if c, ok := d.Value("Data", 2, 4); ok != tc.ok || ok && c.Num != 14 {
			t.Errorf("%s: got %v, %v, want usable=%v", tc.text, c, ok, tc.ok)
		}
		if _, ok := d.Constant("Data", 2, 4); ok {
			t.Errorf("getFormula would give a value for %s", tc.text)
		}
	}
	for _, c := range []grid.Cell{
		{Formula: "A2*2", Pending: true},
		{Formula: "A2*2", Computed: true, Kind: grid.Number, Num: 14},
	} {
		sh.Set(2, 4, c)
		if _, ok := d.Value("Data", 2, 4); ok {
			t.Errorf("reused %v", c)
		}
	}
	for _, row := range []int{4, 5, 6, 10} {
		if _, ok := d.Value("Data", row, 1); ok {
			t.Errorf("answered for row %d, in or below cuts", row)
		}
	}
}
