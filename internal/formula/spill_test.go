package formula

import "testing"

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
