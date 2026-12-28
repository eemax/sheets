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

// Both sheet names can look like columns, rows or cells. Only what follows
// the ! shifts on a copy, including for a span of another workbook.
func TestShiftSheetSpans(t *testing.T) {
	for f, want := range map[string]string{
		"SUM(Jan:Mar!A1)+A1":                 "SUM(Jan:Mar!B2)+B2",
		"SUM(S1:S3!B$2:$C4)":                 "SUM(S1:S3!C$2:$C5)",
		"SUM(1:4!A:B,Feb:Dec!2:3)":           "SUM(1:4!B:C,Feb:Dec!3:4)",
		"SUM(Jan:'It''s'!B2,'Q 1':Feb!B2)":   "SUM(Jan:'It''s'!C3,'Q 1':Feb!C3)",
		"SUM([1]Jan:Mar!A1,'[2]Jan:Mar'!B1)": "SUM([1]Jan:Mar!B2,'[2]Jan:Mar'!C2)",
		"SUM(A1 : B2!B1,Jan:Dec,D!A1:D!B2)":  "SUM(A1 : B2!C2,JAO:DED,D!B2:D!C3)",
	} {
		if got := Shift(f, 1, 1); got != want {
			t.Errorf("Shift(%s) = %s, want %s", f, got, want)
		}
	}
	f := "SUM(Jan:Mar!$A$1)"
	if HasRelativeRefs(f) {
		t.Errorf("%s has only an absolute reference", f)
	}
	for _, home := range []string{"Total", "Jan", "Mar"} {
		if got := OffSheet(OnSheet(f, home), home); got != f {
			t.Errorf("on %s: got %s, want %s", home, got, f)
		}
		for _, edit := range []func(string, string, string, bool, int, int) string{InsertLines, DeleteLines} {
			if got := edit(f, "Total", home, true, 1, 1); got != f {
				t.Errorf("changing %s!A: got %s, want %s", home, got, f)
			}
		}
	}
}

func TestSpanNotAName(t *testing.T) {
	const f = "SUM(Jan : Mar!A1)"
	if got := OwnSheet(f, "Mar"); got != f {
		t.Errorf("own sheet removed from %s: %s", f, got)
	}
	if got := RenameName(f, "Total", "Jan", "Tax", nil); got != f {
		t.Errorf("sheet read as a name in %s: %s", f, got)
	}
	// Conversely, a name of LET here makes a range on just one sheet.
	for _, f := range []string{"LET(s,D!A1,SUM(s:D!A4))", "LET(start,D!A1,SUM(start:D!A4))"} {
		if EndsSpan(f, "D") || DepsOf(f).Multi || EndsSpan(ToFile(f), "D") {
			t.Errorf("range in %s taken for a span", f)
		}
	}
}
