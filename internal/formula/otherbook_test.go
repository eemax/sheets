package formula

import "testing"

// What another workbook holds stays, though its sheet or table is called as
// one of this workbook's that is edited.
func TestOtherBookStays(t *testing.T) {
	gone := map[string]bool{"units": true}
	renames := map[string]string{"units": "Pieces"}
	tables := []Table{{Name: "Sales", Sheet: "Rates", Columns: []string{"Price"}}}
	for _, f := range []string{
		`[1]Rates!D2`, `[1]Rates!D2:D4`, `SUM([1]Rates!$D$2:$D$4)`, `SUM([1]Rates!D:E)`, `'[1]Rates'!D2:D4`, `SUM([Other.xlsx]Rates!D2:D4)`,
		`SUM([1]!Sales[Units])`, `[1]!Sales[[#This Row],[Units]]`, `SUM(Other.xlsx!Sales[Units])`, `SUM('Other book.xlsx'!Sales[Units])`,
	} {
		for name, got := range map[string]string{
			"InsertLines, columns": InsertLines(f, "Rates", "Rates", true, 2, 1),
			"InsertLines, rows":    InsertLines(f, "Rates", "Rates", false, 2, 1),
			"DeleteLines, columns": DeleteLines(f, "Rates", "Rates", true, 4, 4),
			"DeleteLines, rows":    DeleteLines(f, "Rates", "Rates", false, 2, 2),
			"InsertCells":          InsertCells(f, "Rates", "Rates", 1, 9, 2, 1),
			"DeleteCells":          DeleteCells(f, "Rates", "Rates", 1, 9, 4, 4),
			"GrowUp":               GrowUp(f, "Rates", "Rates", 1, 1, 3, 1, 9),
			"ExtendRanges":         ExtendRanges(f, "Rates", "Rates", 4, 5),
			"ExtendRangesIn":       ExtendRangesIn(f, "Rates", "Rates", 4, 5, 1, 9),
			"DropTableColumns":     DropTableColumns(f, "Sales", true, gone),
			"RenameTableColumns":   RenameTableColumns(f, "Sales", true, renames),
			"AsTyped":              AsTyped(f, "Sales"),
			"RenameName":           RenameName(f, "Rates", "Sales", "Trade", func(string) bool { return true }),
		} {
			if got != f {
				t.Errorf("%s: %s became %s", name, f, got)
			}
		}
		if table, column := Unknown(f, "Sales", tables); table != "" {
			t.Errorf("Unknown(%s) = %q, %q", f, table, column)
		}
	}
	// This workbook's own beside it follow; [0]! is this workbook.
	for _, tt := range [][2]string{
		{InsertLines(`[1]Rates!D2+Rates!D2`, "", "Rates", true, 2, 1), `[1]Rates!D2+Rates!E2`},
		{DropTableColumns(`SUM([1]!Sales[Units],Sales[Units])`, "Sales", false, gone), `SUM([1]!Sales[Units],#REF!)`},
		{RenameTableColumns(`SUM([0]!Sales[Units],[1]!Sales[Units])`, "Sales", false, renames), `SUM([0]!Sales[Pieces],[1]!Sales[Units])`},
	} {
		if tt[0] != tt[1] {
			t.Errorf("%s, want %s", tt[0], tt[1])
		}
	}
}
