package formula

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestDateResult(t *testing.T) {
	for _, tc := range []struct {
		f    string
		kind grid.FormatKind
		ref  Ref
	}{
		{"today()", grid.Date, Ref{}},
		{" (DaTe(YEAR(A1),2,DAY(B1))) ", grid.Date, Ref{}},
		{"NOW()", grid.DateTime, Ref{}},
		{"('Old''s !'!$C$7)", grid.General, Ref{Sheet: "Old's !", Range: grid.Range{R1: 7, C1: 3, R2: 7, C2: 3}}},
		{"@a1", grid.General, Ref{Range: grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}}},
		{"YEAR(TODAY())", grid.General, Ref{}},
		{"DATE(2030,1,3)-DATE(2030,1,2)", grid.General, Ref{}},
		{"TODAY()=A1", grid.General, Ref{}},
		{"(A1)-(B1)", grid.General, Ref{}},
		{"A1:A5", grid.General, Ref{}},
		{"[1]Data!A1", grid.General, Ref{}},
		{"'Jan:Dec'!A1", grid.General, Ref{}},
		{`"TODAY()"`, grid.General, Ref{}},
	} {
		if kind, ref := DateResult(tc.f); kind != tc.kind || ref != tc.ref {
			t.Errorf("=%s: got %v, %+v; want %v, %+v", tc.f, kind, ref, tc.kind, tc.ref)
		}
	}
}
