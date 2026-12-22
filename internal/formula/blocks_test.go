package formula

import "testing"

func TestInsertAndDeleteCells(t *testing.T) {
	// What Excel makes of these with a column put into, or taken out of, a
	// table in rows 1 to 5 of Data (internal/xlsx/testdata/edits).
	ins := [][2]string{
		{"SUM(C2:D5)", "SUM(D2:E5)"}, {"SUM(B2:D5)", "SUM(B2:E5)"}, {"SUM(C8:D10)", "SUM(C8:D10)"}, {"SUM(C1:D10)", "SUM(C1:D10)"}, {"E3", "F3"},
		{"$C$1+C:C+3:3", "$D$1+C:C+3:3"}, {"Data!C2*Other!C2", "Data!D2*Other!C2"}, {"A1&\"C2\"", "A1&\"C2\""}, {"Data!C2:D5", "Data!D2:E5"},
	}
	for _, c := range ins {
		if got := InsertCells(c[0], "Data", "Data", 1, 5, 3, 1); got != c[1] {
			t.Errorf("insert %s: %s, want %s", c[0], got, c[1])
		}
	}
	del := [][2]string{
		{"SUM(B2:C5)", "SUM(B2:B5)"}, {"SUM(C2:D5)", "SUM(C2:C5)"}, {"D3", "C3"}, {"C3", "#REF!"}, {"SUM(C2:C5)", "SUM(#REF!)"}, {"SUM(C2:C9)", "SUM(C2:C9)"},
	}
	for _, c := range del {
		if got := DeleteCells(c[0], "Data", "Data", 1, 5, 3, 3); got != c[1] {
			t.Errorf("delete %s: %s, want %s", c[0], got, c[1])
		}
	}
	if got := InsertCells("C2", "Other", "Data", 1, 5, 3, 1); got != "C2" {
		t.Errorf("another sheet's reference moved: %s", got)
	}
}

func TestDropTableColumns(t *testing.T) {
	gone := map[string]bool{"margin": true, "a]b": true}
	for _, c := range [][3]string{
		{"SUM(T[Margin])", "SUM(#REF!)", ""}, {"SUM(T[[Price]:[Margin]])", "SUM(#REF!)", ""}, {"SUM(T[[Price]:[When]])", "", ""},
		{"T[[#This Row],[Price]]*T[[#This Row],[Margin]]", "T[[#This Row],[Price]]*#REF!", ""}, {"SUM(Other[Margin])", "", ""},
		{"[@Margin]*2", "#REF!*2", "in"}, {"[@Margin]*2", "", ""}, {"SUM(T[#All])", "", ""}, {"\"T[Margin]\"&T[a']b]", "\"T[Margin]\"&#REF!", ""},
		{"XT[Margin]", "", ""}, {"[@[Margin]]", "#REF!", "in"},
		{"[[#This Row],Margin]*[[#This Row],Price]", "#REF!*[[#This Row],Price]", "in"},
	} {
		want := c[1]
		if want == "" {
			want = c[0]
		}
		if got := DropTableColumns(c[0], "T", c[2] != "", gone); got != want {
			t.Errorf("%s: %s, want %s", c[0], got, want)
		}
	}
}

func TestQualifyTable(t *testing.T) {
	for _, c := range [][2]string{
		{"[@Price]*2", "S[[#This Row],[Price]]*2"},
		{"[@[Unit Price]]", "S[[#This Row],[Unit Price]]"},
		{"SUM([@[A]:[B]])", "SUM(S[[#This Row],[A]:[B]])"},
		{"S[@Price]+T[@X]", "S[[#This Row],[Price]]+T[[#This Row],[X]]"},
		{`"[@a]"&[Price]`, `"[@a]"&S[Price]`},
		{"[@]", "S[#This Row]"},
		{"[1]Sheet!A1", "[1]Sheet!A1"},
	} {
		if got := QualifyTable(c[0], "S"); got != c[1] {
			t.Errorf("%s: %s, want %s", c[0], got, c[1])
		}
	}
}
