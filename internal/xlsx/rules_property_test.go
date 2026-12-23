package xlsx

import (
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// TestRulesFollowTheirCells puts rules at random over a table, beside it and
// over both, several in one element too, and has rows of the table come or go.
// Every cell must hold just the rules it held, in the same order of the ones
// that did not part, each formula following what it read as the cell's own
// would; a rule of the whole range (top, duplicates, bars) stays one.
func TestRulesFollowTheirCells(t *testing.T) {
	bothEditors(t, func(t *testing.T) {
		r := rand.New(rand.NewSource(20261223))
		refused := 0
		const books = 200
		for i := range books {
			if !rulesFollow(t, r, i) {
				refused++
			}
			if t.Failed() {
				return
			}
		}
		if refused > books/5 {
			t.Errorf("%d of %d edits refused", refused, books)
		}
	})
}

type cellRules map[[2]int][]string

// rulesHeld are the rules of each cell of D, a formula as the cell reads it, and
// how many rules over a whole range there are.
func rulesHeld(t *testing.T, data []byte) (held cellRules, wide int) {
	t.Helper()
	fs, err := Features(data)
	if err != nil {
		t.Fatal(err)
	}
	held = cellRules{}
	for _, f := range fs {
		if f.Kind != FeatureCond {
			continue
		}
		areas := sqrefRanges(f.Where)
		home := topLeft(areas)
		if f.Type != "expression" {
			wide++
		}
		for _, a := range areas {
			for row := a.R1; row <= a.R2; row++ {
				for col := a.C1; col <= a.C2; col++ {
					says := f.Type + "|" + f.What
					if f.Type == "expression" {
						says = "expression|" + formula.Shift(f.Rule, row-home[0], col-home[1])
					}
					held[[2]int{row, col}] = append(held[[2]int{row, col}], says)
				}
			}
		}
	}
	for _, l := range held {
		slices.Sort(l)
	}
	return held, wide
}

func rulesFollow(t *testing.T, r *rand.Rand, i int) bool {
	t.Helper()
	path := filepath.Join(t.TempDir(), fmt.Sprintf("b%d.xlsx", i))
	f := excelize.NewFile()
	f.SetSheetName("Sheet1", "D")
	for row := 1; row <= 14; row++ {
		for col := 1; col <= 6; col++ {
			if row == 1 || col != 4 {
				f.SetCellValue("D", grid.CellName(row, col), map[bool]any{true: fmt.Sprint("H", col), false: row*col%7 + 1}[row == 1])
			}
		}
	}
	if err := f.AddTable("D", &excelize.Table{Range: "A1:C9", Name: "T"}); err != nil {
		t.Fatal(err)
	}
	format, err := f.NewConditionalStyle(&excelize.Style{Fill: excelize.Fill{Type: "pattern", Color: []string{"FFFF00"}, Pattern: 1}})
	if err != nil {
		t.Fatal(err)
	}
	// A rule that stands where it reads has its own row alone in it: one that
	// reads another there parts in Excel, and not in sheets (rule-reads-within).
	formulas := func(where string) []string {
		areas := sqrefRanges(where)
		in := !slices.ContainsFunc(areas, func(a grid.Range) bool { return a.C2 > 3 })
		out := !slices.ContainsFunc(areas, func(a grid.Range) bool { return a.C1 <= 3 })
		at := topLeft(areas)[0]
		list := []string{"=$B@>2", "=$E@>2", "=$B$4>1", "=1=1"}
		if !in {
			list = append(list, "=$B^>2", "=SUM($B@:$C_)>4", "=SUM($B$2:$B@)>9")
		}
		if !out {
			list = append(list, "=$E^>$F$3", "=$E_>2")
		}
		if !in && !out {
			list = append(list, "=B@>2", "=$F_>B^")
		}
		for i := range list {
			list[i] = strings.NewReplacer("@", fmt.Sprint(at), "^", fmt.Sprint(at-1), "_", fmt.Sprint(at+1)).Replace(list[i])
		}
		return list
	}
	area := func() string {
		from := 2 + r.Intn(5)
		c1 := 1 + r.Intn(6)
		return grid.Range{R1: from, C1: c1, R2: min(14, from+r.Intn(10)), C2: c1 + r.Intn(7-c1)}.String()
	}
	seen := map[string]bool{}
	var said []string
	mixed := false // Excel parts a whole-range rule with a formula's it shares an element with
	for range 1 + r.Intn(4) {
		where := area()
		if r.Intn(4) == 0 {
			if other := area(); refs(t, where).Intersect(refs(t, other)).Empty() {
				where += " " + other
			}
		}
		if seen[where] {
			continue
		}
		seen[where] = true
		fs := formulas(where)
		var opts []excelize.ConditionalFormatOptions
		for range 1 + r.Intn(2) {
			switch r.Intn(6) {
			case 0:
				opts = append(opts, excelize.ConditionalFormatOptions{Type: "top", Criteria: "=", Value: "2", Format: &format})
			case 1:
				opts = append(opts, excelize.ConditionalFormatOptions{Type: "duplicate", Criteria: "=", Format: &format})
			case 2:
				opts = append(opts, excelize.ConditionalFormatOptions{Type: "data_bar", Criteria: "=", MinType: "min", MaxType: "max", BarColor: "#638EC6"})
			default:
				opts = append(opts, excelize.ConditionalFormatOptions{Type: "formula", Criteria: fs[r.Intn(len(fs))], Format: &format})
			}
			said = append(said, where+" "+opts[len(opts)-1].Type+" "+opts[len(opts)-1].Criteria)
		}
		mixed = mixed || len(opts) == 2 && (opts[0].Type == "formula") != (opts[1].Type == "formula")
		if err := f.SetConditionalFormat("D", where, opts); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	before, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	table := grid.Range{R1: 1, C1: 1, R2: 9, C2: 3}
	at := 2 + r.Intn(7)
	n := 1 + r.Intn(2)
	out := r.Intn(2) == 0
	last := min(9, at+n-1)
	if out {
		n = last - at + 1
	}
	a, err := OpenAuto(path, before)
	if err != nil {
		t.Fatal(err)
	}
	defer a.Close()
	what := fmt.Sprintf("book %d, %d rows put in at %d", i, n, at)
	if out {
		what = fmt.Sprintf("book %d, rows %d to %d deleted", i, at, last)
		err = a.DeleteTableRows("D", table, at, last)
	} else {
		err = a.InsertTableRows("D", table, at, n)
	}
	what += "\n" + strings.Join(said, "\n")
	if err != nil {
		if !strings.Contains(err.Error(), "cannot be parted") {
			t.Errorf("%s: %v", what, err)
		}
		return false
	}
	if err := a.Save(false); err != nil {
		t.Fatal(err)
	}
	after, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	was, wideWas := rulesHeld(t, before)
	now, wideNow := rulesHeld(t, after)
	want := cellRules{}
	for c, l := range was {
		to := c
		if c[1] <= 3 && c[0] >= at {
			switch {
			case !out:
				to[0] += n
			case c[0] <= last:
				continue
			default:
				to[0] -= n
			}
		}
		for _, s := range l {
			if text, ok := strings.CutPrefix(s, "expression|"); ok {
				if out {
					text = formula.DeleteCellsUp(text, "D", "D", 1, 3, at, last)
				} else {
					text = formula.InsertCellsDown(text, "D", "D", 1, 3, at, n)
				}
				s = "expression|" + text
			}
			want[to] = append(want[to], s)
		}
		slices.Sort(want[to])
	}
	for c, l := range want {
		if !slices.Equal(l, now[c]) {
			t.Errorf("%s\n%s holds %q, and should hold %q", what, grid.CellName(c[0], c[1]), now[c], l)
		}
	}
	for c, l := range now {
		if fresh := !out && c[1] <= 3 && c[0] >= at && c[0] < at+n; want[c] == nil && !fresh {
			t.Errorf("%s\n%s holds %q, and should hold none", what, grid.CellName(c[0], c[1]), l)
		}
	}
	if wideNow > wideWas && !mixed {
		t.Errorf("%s\n%d rules over a whole range became %d", what, wideWas, wideNow)
	}
	return true
}

func refs(t *testing.T, s string) grid.Range {
	t.Helper()
	r, err := grid.ParseRange(s)
	if err != nil {
		t.Fatal(err)
	}
	return r
}
