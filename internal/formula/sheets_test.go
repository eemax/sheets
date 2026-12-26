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
