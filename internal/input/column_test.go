package input

import (
	"reflect"
	"strings"
	"testing"
)

// CSV of one column has no comma to know it by: its quotes tell, where they are CSV's.
func TestQuotedColumn(t *testing.T) {
	for in, want := range map[string]string{
		"a\n1\n\"4,25\"\n":             "a|1|4,25",
		"\"a\"\n\"b c\"\n":             "a|b c",
		"a\r\n\"say \"\"hi\"\"\"\r\n":  `a|say "hi"`,
		"a\n\"two\nlines\"\n":          "a|two\nlines",
		"\"P\"\n10\n\n30\n\n":          "P|1||1", // a blank line is a row, but at the end
		"\"id\"\n\"b\"\n\n\"c\"\n":     "id|b||c",
		"P\r\n\"4,25\"\r\n\r\n\"5,1\"": "P|4,25||5,1",
		"a,b\n1,2\n\n\n3,4\n":          "a|b|1|1|||1|1",
		"\n\na,b\n\"x\n\ny\",2\n":      "||a|b|x\n\ny|1",
		"\"V\"\n1.5\n2\n":              "V|1|1", // quotes around texts alone
		"\"D\"\n2026-03-01\n\n-3%\n":   "D|1||1",
		// No CSV: a word in quotes among others, inches, a comma nobody quoted, tabs. Quotes
		// around a field are none of its own there either, as in Excel.
		"a\n\"b\"\nc\n":    "a|b|c",
		"a\n5\"\n6\"\n":    `a|5"|6"`,
		"a\nSmith, John\n": "a|Smith, John",
		"\"4,25\"\tb\n":    "4,25|b",
	} {
		rows, _, err := Table(strings.NewReader(in), "auto", false)
		if err != nil {
			t.Fatal(err)
		}
		var got []string
		for _, r := range rows {
			for _, v := range r {
				if v.Text == "" && !v.IsEmpty() {
					v.Text = "1"
				}
				got = append(got, v.Text)
			}
		}
		if g := strings.Join(got, "|"); g != want {
			t.Errorf("%q is %q, not %q", in, g, want)
		}
	}
}

// Rows written as CSV are read back as they were, empty ones too.
func TestCSVReadsBack(t *testing.T) {
	for _, rows := range [][][]string{
		{{""}, {"a", "b"}, {""}, {"=SUM(A1,B1)", `say "x"`}, {"two\n\nlines", " "}, {""}},
		{{"=A1"}, {""}, {`"q"`}, {"4,25"}, {""}},
	} {
		if got, _, err := Records(CSV(rows), "csv", false); err != nil || !reflect.DeepEqual(got, rows) {
			t.Errorf("%q came back as %q (%v)", rows, got, err)
		}
	}
}
