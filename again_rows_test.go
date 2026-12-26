package sheets

import (
	"strings"
	"testing"
)

// Rows given to write are read, when the change is made again, as the command read them:
// their format is that it found or was told, a formula nobody quoted is whole, a blank line is
// a row, and what is written raw is no formula.
func TestAgainRowsAsRead(t *testing.T) {
	for _, tt := range []struct{ in, flags, above, amid string }{
		{"\"=A5\"\n\"=A6&\"\"x\"\"\"\n", "", `D6 =A6|D7 =A7&"x"`, `D5 =A5|D7 =A7&"x"`},
		{"a,b\n1,=SUM(A5,A6)\n", "", "D6 a|E6 b|D7 1|E7 =SUM(A6,A7)", "D5 a|E5 b|D7 1|E7 =SUM(A5,A7)"},
		{"a,b\n\n1,=A5\n", "", "D6 a|E6 b|D8 1|E8 =A6", "D5 a|E5 b|D8 1|E8 =A5"},
		{"a\n\"=A5\"\n\n\"4,5\"\n", "", "D6 a|D7 =A6|D9 4,5", "D5 a|D7 =A5|D9 4,5"},
		{"a\tb\n\n1\t=A5\n", "", "D6 a|E6 b|D8 1|E8 =A6", "D5 a|E5 b|D8 1|E8 =A5"},
		{"a,b\n1,=A5\n", "--raw", "D6 a|E6 b|D7 1|E7 '=A5", "D5 a|E5 b|D7 1|E7 '=A5"},
		{"a,b\n1,=A5\n", "--from=tsv", "D6 a,b|D7 1,=A5", "D5 a,b|D7 1,=A5"},
	} {
		w, err := New("a.xlsx")
		if err != nil {
			t.Fatal(err)
		}
		start, err := w.Run(Cmd("sheet", "add", "S"), Cmd("set", "S!A1", "1", "S!A5", "5", "S!A6", "6"))
		if err != nil {
			t.Fatal(err)
		}
		st := Cmd(append([]string{"write", "S!D5"}, strings.Fields(tt.flags)...)...)
		st.Input = tt.in
		wrote, err := start.After.Run(st)
		if err != nil {
			t.Fatal(err)
		}
		for at, want := range map[string]string{"S!2": tt.above, "S!6": tt.amid} {
			put, err := start.After.Run(Cmd("rows", "insert", at))
			if err != nil {
				t.Fatal(err)
			}
			again, err := wrote.Again(put.After, put.Way)
			if err != nil {
				t.Errorf("%q %s, a row at %s: %v", tt.in, tt.flags, at, err)
				continue
			}
			var got []string
			for p, c := range again.After.Cells(Area{"S", 5, 4, 12, 5}) {
				said := c.Formula
				switch {
				case said != "":
				case c.Kind == Text && strings.HasPrefix(c.Text, "="):
					said = "'" + c.Text
				case c.Kind == Text:
					said = c.Text
				case c.Kind == Number:
					said = "1"
				default:
					continue
				}
				got = append(got, strings.TrimPrefix(p.String(), "S!")+" "+said)
			}
			if g := strings.Join(got, "|"); g != want {
				t.Errorf("%q %s, a row at %s: %s, not %s", tt.in, tt.flags, at, g, want)
			}
		}
	}
}
