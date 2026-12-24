package xlsx

import (
	"os"
	"path/filepath"
	"slices"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// Why one result is unknown is said as checking the whole workbook says it, of
// every formula of the test workbooks, whether only what it stands on was gone through
// or all of them.
func TestWhyAsCheck(t *testing.T) {
	var files []string
	for _, dir := range []string{"../*/testdata/*.xlsx", "../*/testdata/*/*.xlsx", "../../cmd/sheets/testdata/*.xlsx"} {
		some, _ := filepath.Glob(dir)
		files = append(files, some...)
	}
	slices.Sort(files)
	files = slices.Compact(files)
	made, loose := filepath.Join(t.TempDir(), "made.xlsx"), filepath.Join(t.TempDir(), "loose.xlsx")
	for file, more := range map[string][][3]string{made: nil, loose: {
		{"Rep", "C1", `=INDIRECT("Data!A2")`}, {"Rep", "C2", "=C1+1"}, {"Rep", "C3", `=INDIRECT("'It''s (one)'!A3")`}, {"Rep", "C4", `=OFFSET(Data!A1,3,0)`},
	}} {
		if err := os.WriteFile(file, unknownsMade(t, more), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	asked, unknown, far := 0, 0, 0
	for _, file := range append(files, made, loose) {
		data, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		res, err := CheckResults(file, data, CheckOptions{Budget: time.Hour, Compare: 1})
		if err != nil || res.FixError != "" {
			if file == made || file == loose {
				t.Fatal(err, res.FixError)
			}
			continue // no workbook sheets takes, or fixes
		}
		want := map[CellAt]string{}
		for _, u := range res.Unknown {
			why, _ := RootReason(u.Why)
			want[CellAt{u.Sheet, u.Row, u.Col}] = why
		}
		wb, _ := ReadBytes(data)
		all := &calc{wb: wb}
		all.once.Do(all.analyse)
		whole := *wb
		whole.Resolver = all
		alone := *wb
		alone.Resolver = nil
		for _, s := range wb.Sheets {
			s.Each(s.Used(), func(r, c int, cell *grid.Cell) {
				if cell.Formula == "" || !cell.Pending {
					return
				}
				if cell.Unprefixed { // of which check says that it lacks the prefix
					if why, from := WhyUnknown(&whole, s.Name, r, c); why != unprefixedNote(cell.Formula) || from != (CellAt{s.Name, r, c}) {
						t.Errorf("%s %s!%s: %q", file, s.Name, grid.CellName(r, c), why)
					}
					return
				}
				asked++
				at := CellAt{s.Name, r, c}
				why, from := WhyUnknown(&whole, s.Name, r, c)
				if why != want[at] {
					t.Errorf("%s %v =%s:\nwhy   %q\ncheck %q", file, at, cell.Formula, why, want[at])
				}
				if few, there := WhyUnknown(&alone, s.Name, r, c); few != why || there != from {
					t.Errorf("%s %v =%s:\nby itself %q, %v\nwith all  %q, %v", file, at, cell.Formula, few, there, why, from)
				}
				if why == "" {
					return
				}
				unknown++
				if from != at { // that one says it of itself
					far++
					if again, itself := WhyUnknown(&whole, from.Sheet, from.Row, from.Col); again != why || itself != from {
						t.Errorf("%s %v is said to come from %v (%q), which says %q, from %v", file, at, from, why, again, itself)
					}
				}
			})
		}
	}
	t.Logf("%d workbooks, %d formulas without a result, %d unknown, %d of them by another", len(files), asked, unknown, far)
	if unknown < 70 || far < 40 {
		t.Error("too few to tell")
	}
}

// unknownsMade is a workbook of what cannot be known, for reasons of many kinds and
// read in many ways.
func unknownsMade(t *testing.T, more [][3]string) []byte {
	e, err := OpenEditor(filepath.Join(t.TempDir(), "made.xlsx"), true)
	if err != nil {
		t.Fatal(err)
	}
	defer e.Close()
	for _, s := range []string{"Data", "It's (one)", "Rep"} {
		if _, _, err := e.EnsureSheet(s); err != nil {
			t.Fatal(err)
		}
	}
	if _, err := e.SetName("Total", "", "SUM(Data!$A$1:$A$9)", ""); err != nil {
		t.Fatal(err)
	}
	for _, c := range append([][3]string{
		{"Data", "A1", "1"}, {"Data", "A2", `=CUBEVALUE("x","(a")`}, {"Data", "A3", "=A2+1"}, {"Data", "A4", "=A3*2"}, {"Data", "A5", "=A1+1"},
		{"Data", "B1", "=SUM(A1:A9)"}, {"Data", "B2", "=SUM(A5:A9)"}, {"Data", "B3", "=IF(A1=1,A1,A2)"}, {"Data", "B4", "=Total"}, {"Data", "B5", "=B4&A1"},
		{"Data", "C1", "=C2"}, {"Data", "C2", "=C1"}, {"Data", "C3", "=C2+1"}, {"Data", "C4", "=C3+A2"}, {"Data", "C5", "=A2+C3"}, {"Data", "C6", "=C6"},
		{"It's (one)", "A1", "=Data!A3"}, {"It's (one)", "A2", `=CELL("filename",A1)`}, {"It's (one)", "A3", "=A2&1"},
		{"Rep", "A1", "='It''s (one)'!A3"}, {"Rep", "A2", "='It''s (one)'!A1"}, {"Rep", "A3", `=PHONETIC(A1)`}, {"Rep", "A4", "=SUM(Data:Rep!A1)"}, {"Rep", "A5", "=A4+1"},
		{"Rep", "B1", "=MAX(Data!B1:C9)"}, {"Rep", "B2", "=MAX(Data!C:C)"}, {"Rep", "B3", "=VLOOKUP(1,Data!A1:B9,2,FALSE)"}, {"Rep", "B4", "=Data!A5"},
	}, more...) {
		r, err := grid.ParseRange(c[1])
		if err != nil {
			t.Fatal(err)
		}
		if err := e.Set(c[0], r.R1, r.C1, input.Parse(c[2], false)); err != nil {
			t.Fatalf("%v: %v", c, err)
		}
	}
	out, err := e.Render()
	if err != nil {
		t.Fatal(err)
	}
	return out
}
