package delim

import "testing"

func TestCSVSpelling(t *testing.T) {
	f, err := Parse([]byte("Name;Rate;Note\r\n\"say \"\"hi\"\"\";\"1,5000%\";\nX;2\n\n\"a\r\nb\";3"), "data.csv")
	if err != nil {
		t.Fatal(err)
	}
	csv := f.Workbook("Data").CSV
	if csv == nil || !csv.DecimalComma() {
		t.Fatal("missing CSV or decimal convention")
	}
	for _, tc := range []struct {
		r, c       int
		raw, field string
		ok         bool
	}{
		{2, 1, `"say ""hi"""`, `say "hi"`, true},
		{2, 2, `"1,5000%"`, "1,5000%", true},
		{2, 3, "", "", true},
		{3, 3, "", "", false},
		{4, 1, "", "", false},
		{5, 1, "\"a\r\nb\"", "a\nb", true},
		{0, 1, "", "", false},
		{1, 0, "", "", false},
		{6, 1, "", "", false},
	} {
		if raw, field, ok := csv.Spelling(tc.r, tc.c); raw != tc.raw || field != tc.field || ok != tc.ok {
			t.Errorf("%+v: got %q %q %t", tc, raw, field, ok)
		}
	}
}
