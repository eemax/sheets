package formula

import (
	"os"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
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

// What moves references gives a formula back in the form it was given: typed without
// marks, held with the same ones. A name that is called has none in either, a1(5).
func TestFormsComeBack(t *testing.T) {
	rows := grid.Deleted([]grid.Run{{From: 4, To: 4}, {From: 1, To: 1}})
	moves := map[string]func(f string) string{
		"Shift":           func(f string) string { return Shift(f, 1, 1) },
		"ShiftRows":       func(f string) string { return ShiftRows(f, 1, 1) },
		"InsertLines":     func(f string) string { return InsertLines(f, "S", "S", false, 2, 1) },
		"DeleteRows":      func(f string) string { return DeleteRows(f, "S", "S", rows) },
		"DeleteLines":     func(f string) string { return DeleteLines(f, "S", "S", false, 1, 1) },
		"InsertCells":     func(f string) string { return InsertCells(f, "S", "S", 1, 9, 1, 1) },
		"DeleteCells":     func(f string) string { return DeleteCells(f, "S", "S", 1, 9, 1, 1) },
		"InsertCellsDown": func(f string) string { return InsertCellsDown(f, "S", "S", 1, 9, 2, 1) },
		"DeleteCellsUp":   func(f string) string { return DeleteCellsUp(f, "S", "S", 1, 9, 1, 1) },
		"MoveTotal":       func(f string) string { return MoveTotal(f, "S", "S", 1, 9, 5, 7) },
		"ExtendRanges":    func(f string) string { return ExtendRanges(f, "S", "S", 5, 7) },
		"GrowRanges":      func(f string) string { return GrowRanges(f, "S", "S", 2, 5, 7, 1, 9) },
		"GrowUp":          func(f string) string { return GrowUp(f, "S", "S", 1, 1, 4, 1, 9) },
		"MoveRefs": func(f string) string {
			return MoveRefs(f, "S", "S", Move{From: "S", Src: grid.Range{R1: 1, C1: 1, R2: 9, C2: 9}, To: "S", DR: 1})
		},
		"OnSheet": func(f string) string { return OnSheet(f, "T") },
		"Lead": func(f string) string {
			return Lead(f, func(_ string, a, b Spot) (Spot, Spot, bool) {
				return Spot{a.Row + 1, a.Col}, Spot{b.Row + 1, b.Col}, true
			})
		},
		"FixedRefs": func(f string) string { return FixedRefs(f, "S", func(string, string) string { return "Q9" }) },
		"MapRanges": func(f string) string {
			return MapRanges(f, "S", func(r CellRange) grid.Range { return grid.Range{R1: 3, C1: 3, R2: 8, C2: 3} })
		},
	}
	for name, move := range moves {
		changed := false
		for _, typed := range []string{"LET(s,$B$2,e,B5,SUM(B2:B5)+SUM(s:e))", "LET(a1,LAMBDA(row,SUM($D$4:row)),a1(D7)+SUM(B2:B5))", "LAMBDA(c,[k],SUM(c:k)+SUM(B2:B5))($B$2)"} {
			held := FromFile(ToFile(typed))
			a, b := move(typed), move(held)
			changed = changed || a != typed
			if strings.Contains(a, "_xl") || FromFile(ToFile(a)) != b {
				t.Errorf("%s: =%s gives\n%s, and as held\n%s", name, typed, a, b)
			}
		}
		if !changed {
			t.Errorf("%s moves nothing here", name)
		}
	}
}
