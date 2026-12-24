package cli

import (
	"bytes"
	"path/filepath"
	"strings"
	"testing"
)

// No command says the marks a file has on the names of LET and LAMBDA: a person who
// typed s reads s.
func TestLetNamesShown(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	for _, editor := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", editor)
		dir := t.TempDir()
		book, old := filepath.Join(dir, "b.xlsx"), filepath.Join(dir, "old.xlsx")
		run := func(in string, args ...string) string {
			var out bytes.Buffer
			Main(args, strings.NewReader(in), &out, &out)
			if strings.Contains(out.String(), "_xl") {
				t.Errorf("%s: %v says\n%s", editor, args, out.String())
			}
			return out.String()
		}
		make := func(book string) {
			run("Name\tUnits\tPrice\tTotal\na\t1\t2\t=LET(s,B2,e,C2,SUM(s:e))\nb\t3\t4\t=LET(s,B3,e,C3,SUM(s:e))\nc\t5\t6\t=LET(s,B4,e,C4,SUM(s:e))\nd\t7\t8\t=LET(s,B5,e,C5,SUM(s:e))\n", "write", book, "D!A1")
			run("", "set", book, "D!H1", "=LET(k2,B2,SUM(k2:B5))", "D!H2", "=LET(k,2,SUM(J:J)*k)", "D!H3", "=LET(x,B2:B5,SUM(x))+[1]Other!A1", "D!H4", "=MAP(B2:B5,LAMBDA(c,SUM(B$2:c)))")
			run("", "name", book, "Whole", "=LET(s,D!$B$2,e,D!$B$5,SUM(s:e))")
			run("", "cond", book, "D!A2:C5", "=LET(s,$B2,e,$C2,SUM(s:e))>5", "bold")
			run("", "validate", book, "D!F2:F5", "=LET(s,$B2,e,$C2,SUM(s:e))>5")
		}
		make(old)
		make(book)
		for _, args := range [][]string{
			{"cols", "insert", "", "D!A"}, {"info", ""}, {"info", "", "--json"}, {"peek", "", "D"}, {"peek", "", "D", "--json"},
			{"read", "", "D!A1:K9", "--formulas"}, {"read", "", "D!A1:K9", "--json"}, {"lint", ""}, {"lint", "", "--json"},
			{"find", "", "SUM", "--formulas"}, {"name", "", "--list"}, {"cond", "", "--list"}, {"validate", "", "--list"}, {"style", "", "--list"},
			{"style", "", "--list", "--json"}, {"check", ""}, {"check", "", "--json"}, {"check", "", "--against", old}, {"check", "", "--against", old, "--json"},
			{"diff", old, ""}, {"diff", old, "", "--json"}, {"sort", "", "D!A1:E5", "Units:desc"}, {"sort", "", "D!B2:I5", "C:desc"},
			{"rows", "insert", "", "D!4"}, {"rows", "delete", "", "D!3"}, {"fill", "", "D!E2:E3", "D!E2:E9"}, {"copy", "", "D!E2", "D!E8:E9"},
			{"move", "", "D!C2:C4", "D!N2"}, {"table", "", "D!A1:E6", "Tab"}, {"table", "add", "", "D!A1:E6"}, {"write", "", "D", "--append"},
			{"replace", "", "SUM", "MAX", "--formulas"}, {"sheet", "copy", "", "D", "E"}, {"sheet", "rename", "", "D", "F"}, {"fmt", ""},
			{"check", "", "--fix"}, {"convert", "", filepath.Join(dir, "x.csv")}, {"copy", "", "F!A1:I6", "E!K1", "--values"}, {"clear", "", "F!B1:B3"},
		} {
			for i := range args {
				if args[i] == "" {
					args[i] = book
				}
			}
			run("e\t9\t9\n", args...)
		}
	}
}
