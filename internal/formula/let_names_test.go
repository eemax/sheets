package formula

import (
	"os"
	"strings"
	"testing"
)

// letNames are the formulas desktop Excel was asked about, each as typed, its
// value and what the file has.
func letNames(t *testing.T) (out [][3]string) {
	t.Helper()
	b, err := os.ReadFile("testdata/let_names.txt")
	if err != nil {
		t.Fatal(err)
	}
	for _, l := range strings.Split(string(b), "\n") {
		if f := strings.Split(l, "\t"); len(f) == 4 && !strings.HasPrefix(l, "#") {
			out = append(out, [3]string{strings.TrimPrefix(f[1], "="), f[2], f[3]})
		}
	}
	if len(out) != 20 {
		t.Fatalf("%d answers", len(out))
	}
	return out
}

func TestLetNamesAsExcel(t *testing.T) {
	for _, x := range letNames(t) {
		typed, stored := x[0], x[2]
		if stored == "" {
			if Check(typed) == nil {
				t.Errorf("=%s is taken: Excel refuses it", typed)
			}
			continue
		}
		if err := Check(typed); err != nil {
			t.Errorf("=%s: %v", typed, err)
		}
		plain := func(s string) string { return strings.ReplaceAll(s, "'D'!", "D!") } // Excel's quotes after a :
		if got := ToFile(typed); got != plain(stored) {
			t.Errorf("=%s is stored as\n%s, Excel has\n%s", typed, got, stored)
		}
		held := FromFile(stored)
		if got := ToFile(held); got != stored {
			t.Errorf("%s, read and stored again, is\n%s", stored, got)
		}
		if got := plain(Shown(stored)); got != typed {
			t.Errorf("%s is shown as %s", stored, got)
		}
		// Neither as typed nor as held is a name taken for cells.
		for _, f := range []string{typed, held} {
			for _, r := range Refs(f) {
				if !strings.EqualFold(r.Sheet, "D") {
					t.Errorf("%s is said to read %v", f, r)
				}
			}
			if got := Shown(ToFile(InsertLines(f, "S", "S", true, 1, 2))); plain(got) != typed {
				t.Errorf("%s, columns put in on its sheet, is %s", f, got)
			}
		}
	}
}

// Out of its LET a name is a column again, and a column may come to be called as
// a name is: the mark tells them apart.
func TestLetNamesBesideColumns(t *testing.T) {
	for _, x := range []struct{ typed, moved, stored string }{
		{"LET(s,B2,SUM(s:B5))+SUM(S:S)", "LET(s,C2,SUM(s:C5))+SUM(T:T)", "_xlfn.LET(_xlpm.s,C2,SUM(_xlpm.s:C5))+SUM(T:T)"},
		{"LET(s,SUM(s:t),s+1)", "LET(s,SUM(T:U),s+1)", "_xlfn.LET(_xlpm.s,SUM(T:U),_xlpm.s+1)"},
		{"LET(k,2,SUM(J:J)*k)", "LET(k,2,SUM(K:K)*k)", "_xlfn.LET(_xlpm.k,2,SUM(K:K)*_xlpm.k)"},
		{"LET(k2,2,J2*k2)", "LET(k2,2,K2*k2)", "_xlfn.LET(_xlpm.k2,2,K2*_xlpm.k2)"},
		{"LAMBDA(c,[k],SUM(J:J,c:k))(B2)", "LAMBDA(c,[k],SUM(K:K,c:k))(C2)", "_xlfn.LAMBDA(_xlpm.c,_xlop.k,SUM(K:K,_xlpm.c:_xlpm.k))(C2)"},
		{"LET(R,B2,LET(r,B3,SUM(R:B9))+SUM(r:B9))", "LET(R,C2,LET(r,C3,SUM(R:C9))+SUM(r:C9))", "_xlfn.LET(_xlpm.R,C2,_xlfn.LET(_xlpm.r,C3,SUM(_xlpm.R:C9))+SUM(_xlpm.r:C9))"},
	} {
		got := InsertLines(x.typed, "S", "S", true, 1, 1)
		if ToFile(got) != x.stored || ShowAt(got) != x.moved || ToFile(FromFile(x.stored)) != x.stored {
			t.Errorf("%s: %s stored as %s; read again %s", x.typed, ShowAt(got), ToFile(got), ToFile(FromFile(x.stored)))
		}
	}
	table := []Table{{Name: "tax", Sheet: "S", Ref: Table{}.Ref, Headers: 1, Columns: []string{"A"}}}
	if got, _ := ExpandTables("LET(tax,2,tax*3)", "S", 1, 1, table, false); got != "LET(tax,2,tax*3)" {
		t.Errorf("a name of LET taken for a table: %s", got)
	}
	if got := RenameTable(FromFile("_xlfn.LET(_xlpm.tax,2,_xlpm.tax*3)"), "tax", "Levy"); ShowAt(got) != "LET(tax,2,tax*3)" {
		t.Errorf("a name of LET renamed with a table: %s", got)
	}
}
