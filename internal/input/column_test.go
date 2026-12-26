package input

import (
	"strings"
	"testing"
)

// CSV of one column has no comma to know it by: its quotes tell, where they are CSV's.
func TestQuotedColumn(t *testing.T) {
	for in, want := range map[string]string{
		"a\n1\n\"4,25\"\n":            "a|1|4,25",
		"\"a\"\n\"b c\"\n":            "a|b c",
		"a\r\n\"say \"\"hi\"\"\"\r\n": `a|say "hi"`,
		"a\n\"two\nlines\"\n":         "a|two\nlines",
		"\"V\"\n1.5\n2\n":             "V|1|1", // quotes around texts alone
		"\"D\"\n2026-03-01\n\n-3%\n":  "D|1|1",
		// No CSV: a word in quotes among others, inches, a comma nobody quoted, tabs.
		"a\n\"b\"\nc\n":    `a|"b"|c`,
		"a\n5\"\n6\"\n":    `a|5"|6"`,
		"a\nSmith, John\n": "a|Smith, John",
		"\"4,25\"\tb\n":    `"4,25"|b`,
	} {
		rows, _, err := Table(strings.NewReader(in), "auto", false)
		if err != nil {
			t.Fatal(err)
		}
		var got []string
		for _, r := range rows {
			for _, v := range r {
				if v.Text == "" {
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
