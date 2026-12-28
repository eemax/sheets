package formula

import (
	"slices"
	"testing"
)

func TestSheetsNamed(t *testing.T) {
	for f, want := range map[string][]string{
		"SUM(A1:A9)":                      nil,
		"SUM(Sale!A1:A9)+sale!B2":         {"Sale"},
		"'My data'!A1+Rates!Tax":          {"My data", "Rates"},
		"SUM(Jan:Mar!B2)":                 {"Jan", "Mar"},
		`"Sale!A1"&#REF!`:                 nil,
		"[1]Sale!A1+SUM('[2]My x'!A1:B2)": nil,
		"#REF!A1+SUM(#REF!)":              nil,
		"D!A1:D!B2":                       {"D"},
		"'It''s'!A:A":                     {"It's"},
	} {
		if got := SheetsNamed(f); !slices.Equal(got, want) {
			t.Errorf("SheetsNamed(%s) = %q, not %q", f, got, want)
		}
	}
}

func TestSheetSpanEdits(t *testing.T) {
	for _, c := range []struct{ f, from, to, want string }{
		{"SUM(Jan:Mar!A1)", "jan", "First", "SUM(First:Mar!A1)"},
		{"SUM(Jan:Mar!A1)", "mar", "Last Day", "SUM('Jan:Last Day'!A1)"},
		{"SUM('Q 1:It''s'!A:A)", "It's", "Mar", "SUM('Q 1:Mar'!A:A)"},
		{"SUM('Jan' : 'Mar'!Y,Jan:Jan!A1)", "Jan", "O'Brien", "SUM('O''Brien:Mar'!Y,'O''Brien:O''Brien'!A1)"},
		{"SUM('[0]Jan:Mar'!A1,[0]Mar:Jan!A1)", "Jan", "First", "SUM(First:Mar!A1,[0]Mar:First!A1)"},
		{"SUM([0]Jan:Mar!A1)", "Mar", "Last day", "SUM('Jan:Last day'!A1)"},
		{"SUM('週:週末'!A:A)", "週", "月", "SUM(月:週末!A:A)"},
	} {
		if got := RenameSheet(c.f, c.from, c.to); got != c.want || !EndsSpan(c.f, c.from) || !RefersToSheet(c.f, c.from) || !EndsSpan(got, c.to) {
			t.Errorf("%s: got %s; want %s and both ends recognised", c.f, got, c.want)
		}
	}
	for _, f := range []string{`SUM([1]Jan:Mar!A1,'[1]Mar:Jan'!A1)`, `"Jan:Mar!A1"&"Mar:Jan!A1"`, "SUM(T[Jan:Mar!A1])"} {
		for _, name := range []string{"Jan", "Mar"} {
			if EndsSpan(f, name) || RefersToSheet(f, name) || RenameSheet(f, name, "Other") != f || DropSheet(f, name) != f {
				t.Errorf("%s names %s here", f, name)
			}
		}
	}
	if f := "SUM(D!A1:D!B2)"; EndsSpan(f, "D") || RenameSheet(f, "D", "X") != "SUM(X!A1:X!B2)" {
		t.Errorf("%s is one range", f)
	}
}
