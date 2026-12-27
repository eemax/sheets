package formula

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestSpillOperands(t *testing.T) {
	for typed, stored := range map[string]string{
		`XLOOKUP("k",C1:C1,A1:A1)#`:              `_xlfn.ANCHORARRAY(_xlfn.XLOOKUP("k",C1:C1,A1:A1))`,
		"1+INDEX(A1#,1)#*2":                      "1+_xlfn.ANCHORARRAY(INDEX(_xlfn.ANCHORARRAY(A1),1))*2",
		"SUM(OFFSET('A)#'!A1,0,0)#)":             "SUM(_xlfn.ANCHORARRAY(OFFSET('A)#'!A1,0,0)))",
		"A1##":                                   "_xlfn.ANCHORARRAY(_xlfn.ANCHORARRAY(A1))",
		"SUM(A1###)":                             "SUM(_xlfn.ANCHORARRAY(_xlfn.ANCHORARRAY(_xlfn.ANCHORARRAY(A1))))",
		"(A1)#":                                  "_xlfn.ANCHORARRAY((A1))",
		"name#+'S 1'!name#":                      "_xlfn.ANCHORARRAY(name)+_xlfn.ANCHORARRAY('S 1'!name)",
		"@INDEX(A:A,1)#":                         "_xlfn.SINGLE(_xlfn.ANCHORARRAY(INDEX(A:A,1)))",
		"SUM(A1:INDEX(B:B,1)#)":                  "SUM(A1:_xlfn.ANCHORARRAY(INDEX(B:B,1)))",
		"LAMBDA(x,x)(A1)#":                       "_xlfn.ANCHORARRAY(_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(A1))",
		"LET(x,A1,x#)":                           "_xlfn.LET(_xlpm.x,A1,_xlfn.ANCHORARRAY(_xlpm.x))",
		"Sales[Units]#":                          "_xlfn.ANCHORARRAY(Sales[Units])",
		"[1]Sheet1!$A$1#":                        "_xlfn.ANCHORARRAY([1]Sheet1!$A$1)",
		`"_xlfn.ANCHORARRAY(A1)"&"INDEX(A1,1)#"`: `"_xlfn.ANCHORARRAY(A1)"&"INDEX(A1,1)#"`,
		`IFERROR(Sales[[#All],[x]],#N/A)`:        `IFERROR(Sales[[#All],[x]],#N/A)`,
	} {
		if got := ToFile(typed); got != stored {
			t.Errorf("ToFile(%s) = %s, want %s", typed, got, stored)
		}
		if got := Shown(stored); got != typed {
			t.Errorf("Shown(%s) = %s, want %s", stored, got, typed)
		}
		if got := ToFile(FromFile(stored)); got != stored {
			t.Errorf("round trip of %s gave %s", stored, got)
		}
		if err := Check(typed); err != nil {
			t.Errorf("%s: %v", typed, err)
		}
	}
	for _, f := range []string{"1#", "TRUE#", `"A1"#`, "SUM(A1)#", "(1)#", "(A1+1)#", "#N/A#"} {
		if Loadable(f) == nil || Check(f) == nil {
			t.Errorf("accepted %s", f)
		}
	}
}

func TestLostSpillAnchors(t *testing.T) {
	move := Move{From: "S", To: "S", Src: grid.Range{R1: 4, R2: 4, C1: 2, C2: 2}, DR: -2}
	for _, x := range []struct {
		f, want string
		edit    func(string) string
	}{
		{"SUM(B2#)", "SUM(#REF!)", func(f string) string { return DeleteLines(f, "S", "S", false, 2, 2) }},
		{"SUM(B2##,D3#)", "SUM(#REF!,C3#)", func(f string) string { return DeleteLines(f, "S", "S", true, 2, 2) }},
		{"SUM('Part List'!$B$2#)", "SUM('Part List'!#REF!)", func(f string) string { return DeleteLines(f, "S", "Part List", false, 2, 2) }},
		{`SUM(B2#)+LEN("#REF!#")`, `SUM(#REF!)+LEN("#REF!#")`, func(f string) string { return DeleteCells(f, "S", "S", 2, 2, 2, 2) }},
		{"SUM(B2#,B4#)", "SUM(#REF!,B3#)", func(f string) string { return DeleteCellsUp(f, "S", "S", 2, 2, 2, 2) }},
		{"SUM(B2#,B4#)", "SUM(#REF!,B2#)", func(f string) string { return MoveRefs(f, "S", "S", move) }},
		{"SUM(B2#)", "SUM(#REF!)", func(f string) string {
			return Lead(f, func(_ string, a, b Spot) (Spot, Spot, bool) { return a, b, false })
		}},
		{"SUM(B2#)", "SUM(#REF!)", func(f string) string { return Shift(f, 0, -2) }},
		{"SUM(XFD5#)", "SUM(#REF!)", func(f string) string { return InsertLines(f, "S", "S", true, 1, 1) }},
		{"SUM(S!B2#)", "SUM(#REF!)", func(f string) string { return DropSheet(f, "S") }},
		{"SUM(Stock[Units]#)", "SUM(#REF!)", func(f string) string { return DropTables(f, []string{"Stock"}) }},
		{"SUM(Stock[Units]#)", "SUM(#REF!)", func(f string) string { return DropTableColumns(f, "Stock", false, map[string]bool{"units": true}) }},
		{"SUM(Stock[[#Totals],[Units]]#)", "SUM(#REF!)", func(f string) string {
			return TableToCells(f, "S", 5, 1, Table{Name: "Stock", Sheet: "S", Ref: move.Src, Columns: []string{"Units"}})
		}},
	} {
		for _, pair := range [][2]string{{x.f, x.want}, {ToFile(x.f), ToFile(x.want)}} {
			if got := x.edit(pair[0]); got != pair[1] {
				t.Errorf("rewrote %s as %s, want %s", pair[0], got, pair[1])
			}
		}
	}
}
