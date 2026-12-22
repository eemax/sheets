package formula

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestTableToCells(t *testing.T) {
	sales := Table{Name: "Sales", Sheet: "My T", Ref: grid.Range{R1: 1, C1: 1, R2: 5, C2: 3}, Headers: 1, Totals: 1, Columns: []string{"Item", "Units", "Net #"}}
	for _, c := range []struct {
		f        string
		row, col int
		want     string
	}{
		{"SUM(Sales[Units])", 9, 9, "SUM('My T'!$B$2:$B$4)"},
		{"[@Units]*2", 3, 3, "'My T'!$B3*2"},
		{"Sales[[#This Row],[Units]:[Net '#]]", 3, 7, "'My T'!$B3:$C3"},
		{"ROWS(Sales)+ROWS(Sales[#All])", 9, 9, "ROWS('My T'!$A$2:$C$4)+ROWS('My T'!$A$1:$C$5)"},
		{"Sales[[#Totals],[Units]]", 9, 9, "'My T'!$B$5"},
		{"Sales[@Units]", 9, 9, "#VALUE!"},
		{`"Sales[Units]"&Cost[Units]&Sales!A1&LET(sales,1,sales+1)`, 9, 9, `"Sales[Units]"&Cost[Units]&Sales!A1&LET(sales,1,sales+1)`},
	} {
		if got := TableToCells(c.f, "My T", c.row, c.col, sales); got != c.want {
			t.Errorf("%s at %d,%d: %s, want %s", c.f, c.row, c.col, got, c.want)
		}
	}
	for f, want := range map[string]string{
		"SUM(sales[Units])+ROWS(Sales)": "SUM(Orders[Units])+ROWS(Orders)",
		`Sales!A1&"Sales"&Sales2[a]`:    `Sales!A1&"Sales"&Sales2[a]`,
		"LET(sales,2,sales*2)":          "LET(sales,2,sales*2)",
		"[1]!Sales[Units]+SALES()":      "[1]!Sales[Units]+SALES()",
	} {
		if got := RenameTable(f, "Sales", "Orders"); got != want {
			t.Errorf("%s: %s, want %s", f, got, want)
		}
	}
	for _, c := range [][3]string{
		{"SUM(B2:B9)+B7+C7+A1", "SUM(B2:B10)+B8+C7+A1", ""},
		{"SUM(A5:C9)+$A$5", "SUM(A5:C9)+$A$6", ""}, // reaches past the columns
		{"SUM(B:B)", "SUM(B:B)", ""},
	} {
		if got := InsertCellsDown(c[0], "S", "S", 1, 2, 5, 1); got != c[1] {
			t.Errorf("down %s: %s, want %s", c[0], got, c[1])
		}
	}
	if got := DeleteCellsUp("SUM(B2:B5)+B5+B6", "S", "S", 1, 2, 5, 5); got != "SUM(B2:B4)+#REF!+B5" {
		t.Error(got)
	}
}

func TestTableToCellsLeavesOthers(t *testing.T) {
	// In a cell of the table that goes, another table's reference is not its own.
	tbl := Table{Name: "Gone", Sheet: "S", Ref: grid.Range{R1: 1, C1: 16, R2: 5, C2: 17}, Headers: 1, Columns: []string{"P", "Q"}}
	for _, f := range []string{"AVERAGE(Table1[[#This Row],[8/1/2021]:[10/24/2021]])", "COLUMN(Table1[#This Row])", "[1]Book!Gone[P]", "SUM(Sheet2!A1:B2)"} {
		if got := TableToCells(f, "S", 2, 16, tbl); got != f {
			t.Errorf("%s became %s", f, got)
		}
	}
}
