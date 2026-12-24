package formula

import "testing"

func TestAsksShape(t *testing.T) {
	for f, want := range map[string]bool{
		"ROW(A1)": true, "1+rows ($A$2:A2)": true, "SUM(ROWS(A1),B2)": true, "_xlfn.X(COLUMN(B1))": true, "(A1)": false,
		"SUM(A1:A9)": false, "ROWE(A1)": false, "A1+B1": false, "": false,
	} {
		if got := AsksShape(f); got != want {
			t.Errorf("%q: %v", f, got)
		}
	}
}
