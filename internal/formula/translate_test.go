package formula

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestExpandTables(t *testing.T) {
	// Sales: A1:D6 on sheet Data, header row 1, data rows 2-5, totals row 6.
	tables := []Table{{Name: "Sales", Sheet: "Data", Ref: grid.Range{R1: 1, C1: 1, R2: 6, C2: 4}, Headers: 1, Totals: 1,
		Columns: []string{"Region", "Units", "Unit price", "Total"}}}
	for _, tt := range []struct {
		f        string
		row, col int
		sheet    string
		want     string
		ok       bool
		array    bool
	}{
		{"SUM(Sales[Units])", 1, 9, "Summary", "SUM(Data!$B$2:$B$5)", true, false},
		{"SUBTOTAL(109,[Units])", 6, 2, "Data", "SUBTOTAL(109,Data!$B$2:$B$5)", true, false},
		{"[[#This Row],Units]*[[#This Row],Unit price]", 3, 4, "Data", "Data!$B$3*Data!$C$3", true, false}, // XlsxWriter's [@Units]
		{"[[#This Row],Nope]", 3, 4, "Data", "", false, false},
		{"[@Units]*[@[Unit price]]", 3, 4, "Data", "Data!$B$3*Data!$C$3", true, false},
		{"Sales[[#This Row],[Units]]*2", 4, 4, "Data", "Data!$B$4*2", true, false},
		{"SUM(Sales[[Units]:[Unit price]])", 1, 9, "Summary", "SUM(Data!$B$2:$C$5)", true, false},
		{"Sales[[#Totals],[Units]]", 1, 9, "Summary", "Data!$B$6", true, false},
		{"COUNTA(Sales[#All])", 1, 9, "Summary", "COUNTA(Data!$A$1:$D$6)", true, false},
		{"ROWS(Sales)", 1, 9, "Summary", "ROWS(Data!$A$2:$D$5)", true, false},
		{"VLOOKUP(\"North\",Sales[#Data],2,0)", 1, 9, "Summary", "VLOOKUP(\"North\",Data!$A$2:$D$5,2,0)", true, false},
		{"[@Units]", 3, 9, "Data", "", false, false},          // outside the table: no table to mean
		{"Sales[Units]*2", 1, 9, "Summary", "", false, false}, // a column in arithmetic: Excel spills it
		{"[@Units]", 1, 2, "Data", "#VALUE!", true, false},    // the header row has no this-row data
		{"Sales[@Units]*2", 9, 8, "Data", "#VALUE!*2", true, false},
		{"Sales[[#This Row],[Units]]+A3", 3, 4, "Summary", "#VALUE!+A3", true, false}, // a row of its number, but on another sheet
		{"SUM(Sales[@])", 6, 9, "Data", "SUM(#VALUE!)", true, false},                  // beside the totals
		{"Sales[@Nope]", 9, 8, "Data", "", false, false},
		{"SUM(Other[Units])", 1, 9, "Summary", "", false, false}, // no such table
		{"SUM(Sales[Nope])", 1, 9, "Summary", "", false, false},
		{"SUM(IF(Sales[Region]=A2,Sales[Units]*2,0))", 1, 9, "Summary", "SUM(IF(Data!$A$2:$A$5=A2,Data!$B$2:$B$5*2,0))", true, true}, // every cell, as the column
		{"Sales[Nope]*2", 1, 9, "Summary", "", false, true},
		{`"Sales[Units]"&A1`, 1, 9, "Summary", `"Sales[Units]"&A1`, true, false},
	} {
		got, ok := ExpandTables(tt.f, tt.sheet, tt.row, tt.col, tables, tt.array)
		if ok != tt.ok || ok && got != tt.want {
			t.Errorf("ExpandTables(%q) = %q %v, want %q %v", tt.f, got, ok, tt.want, tt.ok)
		}
	}
}

func TestLiteralTableHeadings(t *testing.T) {
	for _, pair := range [][2]string{
		{"@Qty", "'@Qty"}, {"#All", "'#All"}, {"#Data", "'#Data"}, {"#This Row", "'#This Row"},
		{"#Totals", "'#Totals"}, {"#Headers", "'#Headers"}, {"a'b[@#]", "a''b'['@'#']"},
	} {
		heading, escaped := pair[0], pair[1]
		if got := EscapeColumn(heading); got != escaped {
			t.Errorf("EscapeColumn(%q) = %q, want %q", heading, got, escaped)
		}
		tbl := Table{Name: "Goods", Sheet: "Data", Ref: grid.Range{R1: 1, C1: 1, R2: 4, C2: 3}, Headers: 1, Totals: 1,
			Columns: []string{"Qty", heading, "Result"}}
		for _, tt := range [][2]string{
			{"[Price]", "$B$2:$B$3"},
			{"[[#Data],[Price]]", "$B$2:$B$3"},
			{"[[#All],[Price]]", "$B$1:$B$4"},
			{"[[#Headers],[Price]]", "$B$1"},
			{"[[#Totals],[Price]]", "$B$4"},
			{"[[#This Row],[Price]]", "$B$3"},
			{"[[#This Row],Price]", "$B$3"},
			{"[@Price]", "$B$3"},
			{"[@[Price]]", "$B$3"},
			{"[[Qty]:[Price]]", "$A$2:$B$3"},
			{"[@[Qty]:[Price]]", "$A$3:$B$3"},
		} {
			for _, name := range []string{"Goods", ""} {
				in := name + tt[0]
				ref := RenameTableColumns(in, "Goods", true, map[string]string{"price": heading})
				want := "SUM(Data!" + tt[1] + ")"
				if got, ok := ExpandTables("SUM("+ref+")", "Data", 3, 3, []Table{tbl}, false); !ok || got != want {
					t.Errorf("%s renamed to %s: got %s, want %s", in, ref, got, want)
				}
				if rg, ok := tbl.Indirect(ref, "Data", 3, 3); !ok || absRef("Data", rg) != "Data!"+tt[1] {
					t.Errorf("INDIRECT of %s: got %s, %v", ref, rg, ok)
				}
				if table, col := Unknown(ref, "Goods", []Table{tbl}); table != "" || col != "" {
					t.Errorf("%s: unknown %q %q", ref, table, col)
				}
			}
		}
	}
}

func TestEscapedBracketEndsAtItsOwnClose(t *testing.T) {
	for _, column := range []string{"a'[", "a']A1", "'@Qty", "'#All", "a''b"} {
		ref := "SUM(Goods[" + column + "])"
		if got := Shift(ref+"+A1", 1, 0); got != ref+"+A2" {
			t.Errorf("shifted %s to %s", ref, got)
		}
		if got := Unprefixed(ref + "+XLOOKUP(A1,B:B,C:C)"); len(got) != 1 || got[0] != "XLOOKUP" {
			t.Errorf("after %s: missing prefixes %v", ref, got)
		}
	}
}
