package xlsx

import (
	"math/rand"
	"os"
	"path/filepath"
	"slices"
	"strings"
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
	asked, unknown, far, walked := 0, 0, 0, 0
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
		st := NewState(data)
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
					if why, from := WhyUnknown(&whole, s.Name, r, c, nil); why != unprefixedNote(cell.Formula) || from != (CellAt{s.Name, r, c}) {
						t.Errorf("%s %s!%s: %q", file, s.Name, grid.CellName(r, c), why)
					}
					return
				}
				asked++
				at := CellAt{s.Name, r, c}
				why, from := WhyUnknown(&whole, s.Name, r, c, nil)
				if why != want[at] {
					t.Errorf("%s %v =%s:\nwhy   %q\ncheck %q", file, at, cell.Formula, why, want[at])
				}
				if few, there := WhyUnknown(&alone, s.Name, r, c, nil); few != why || there != from {
					t.Errorf("%s %v =%s:\nby itself %q, %v\nwith all  %q, %v", file, at, cell.Formula, few, there, why, from)
				}
				if st.Acyclic(true) { // as where they are too many for that
					if c, k := firstUnknown(wb, s.Name, r, c); c != nil {
						walked++
						f := c.at[k]
						ok, first := c.j.holds(f)
						if ok != (why == "" || first == "") || !ok && (first != why || CellAt{f.sheet, f.row, f.col} != from) {
							if !ok || from != at { // else why check stores none, though it is known
								t.Errorf("%s %v =%s:\nthe first %q, %v\nwith all  %q, %v", file, at, cell.Formula, first, k, why, from)
							}
						}
					}
				}
				if why == "" {
					return
				}
				unknown++
				if from != at { // that one says it of itself
					far++
					if again, itself := WhyUnknown(&whole, from.Sheet, from.Row, from.Col, nil); again != why || itself != from {
						t.Errorf("%s %v is said to come from %v (%q), which says %q, from %v", file, at, from, why, again, itself)
					}
				}
			})
		}
	}
	t.Logf("%d workbooks, %d formulas without a result, %d unknown, %d of them by another; %d asked up to the first", len(files), asked, unknown, far, walked)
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

// Going up to the first unknown result finds the one that judging all does, of made-up
// workbooks: formulas in rows and columns that read cells, blocks and arrays before
// them, some of which nobody but Excel can compute, some only as they are computed.
func TestFirstUnknown(t *testing.T) {
	unknown, far := 0, 0
	for seed := range 60 {
		r := rand.New(rand.NewSource(int64(seed)))
		wb := &grid.Workbook{Formats: []grid.Format{{}}}
		for _, name := range []string{"One", "It's two"} {
			wb.Sheets = append(wb.Sheets, grid.NewSheet(name))
		}
		const rows, cols = 14, 5
		// The n-th cell in this order reads only those before it. The order is not that
		// of the sheet, so that what is read first is not what was made first.
		order := r.Perm(2 * rows * cols)
		place := map[[3]int]int{}
		for i, k := range order {
			place[[3]int{k / (rows * cols), k%(rows*cols)/cols + 1, k%cols + 1}] = i
		}
		ref := func(sheet, i int) string { // a block all of which comes before i, or one cell
			for range 30 {
				s, r1, c1 := r.Intn(2), 1+r.Intn(rows), 1+r.Intn(cols)
				r2, c2 := min(rows, r1+r.Intn(6)), min(cols, c1+r.Intn(3))
				before := true
				for y := r1; y <= r2; y++ {
					for x := c1; x <= c2; x++ {
						before = before && place[[3]int{s, y, x}] < i
					}
				}
				if before {
					return grid.FormatRef(wb.Sheets[s].Name, grid.Range{R1: r1, C1: c1, R2: r2, C2: c2})
				}
			}
			return "1"
		}
		for i, k := range order {
			si, row, col := k/(rows*cols), k%(rows*cols)/cols+1, k%cols+1
			sh := wb.Sheets[si]
			x := grid.Cell{Kind: grid.Number, Num: float64(i)}
			a, b := ref(si, i), ref(si, i)
			switch p := r.Intn(40); {
			case p < 8: // a number
			case p < 10:
				x = grid.Cell{Formula: `CUBEVALUE("x",` + a + ")", Pending: true}
			case p < 11:
				x = grid.Cell{Formula: "PHONETIC(" + a + ")", Kind: grid.Text, Text: "stored by Excel"}
			case p < 12: // stored, and not what the calculator gets
				x.Formula = "SUM(" + a + ")+0.5"
			case p < 14:
				x = grid.Cell{Formula: `CELL("filename",` + a + ")", Pending: true}
			default:
				x = grid.Cell{Formula: []string{"SUM(%a,%b)", "MAX(%b)-SUM(%a)", "IF(SUM(%a)>9,SUM(%b),1)", "COUNT(%a)&\"x\""}[r.Intn(4)], Pending: true}
				x.Formula = strings.NewReplacer("%a", a, "%b", b).Replace(x.Formula)
			}
			sh.Set(row, col, x)
		}
		all := &calc{wb: wb}
		all.once.Do(all.analyse)
		if len(all.j.members) > 0 {
			t.Fatal("a circle was made")
		}
		whole := *wb
		whole.Resolver = all
		for _, s := range wb.Sheets {
			s.Each(s.Used(), func(row, col int, cell *grid.Cell) {
				if cell.Formula == "" || !cell.Pending {
					return
				}
				defer all.timed()()
				ok, why := all.j.holds(all.at[keyOf(s.Name, row, col)])
				c, k := firstUnknown(wb, s.Name, row, col)
				if c == nil {
					t.Fatalf("seed %d, %s!%s: nothing found", seed, s.Name, grid.CellName(row, col))
				}
				f := c.at[k]
				is, says := c.j.holds(f)
				if is != ok {
					t.Fatalf("seed %d, %s!%s =%s: %v, not %v (%s)", seed, s.Name, grid.CellName(row, col), cell.Formula, is, ok, why)
				}
				if ok {
					return
				}
				unknown++
				root, _ := RootReason(why)
				from := all.j.origin(all.at[keyOf(s.Name, row, col)])
				if says != root || (CellAt{f.sheet, f.row, f.col}) != from {
					t.Fatalf("seed %d, %s!%s =%s:\nthe first %q, %v\nwith all  %q, %v", seed, s.Name, grid.CellName(row, col), cell.Formula, says, k, root, from)
				}
				if from != (CellAt{s.Name, row, col}) {
					far++
				}
			})
		}
	}
	t.Logf("%d unknown, %d of them by another", unknown, far)
	if unknown < 1000 || far < 500 {
		t.Error("too few to tell")
	}
}
