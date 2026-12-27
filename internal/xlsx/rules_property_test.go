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
	"github.com/eemax/sheets/internal/style"
	"github.com/eemax/sheets/internal/testwork"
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
		books := testwork.Size(200, 60)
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

// TestRulesFollowAfterParting goes on editing where TestRulesFollowTheirCells
// stops: rules sheets cond made part as a table's rows move, and then cells are
// copied and moved, rows and columns come and go, and the table's rows again.
// After each edit the record says what the rules do, cell by cell, and fmt loses
// none; a copy changes the rules of no cell but those pasted over.
func TestRulesFollowAfterParting(t *testing.T) {
	bothEditors(t, func(t *testing.T) {
		r := rand.New(rand.NewSource(20261224))
		parted, held, done := 0, 0, map[string]int{}
		books := testwork.Size(50, 24)
		for i := range books {
			afterParting(t, r, i, &parted, &held, done)
			if t.Failed() {
				return
			}
		}
		t.Logf("%d of %d edits on a sheet with a rule over several ranges, %d copies or moves reached one; %v", parted, books*4, held, done)
		// Require the original minimum in both runs and all six outcomes.
		for _, kind := range []string{"column", "copy", "move", "refused", "row", "table"} {
			if done[kind] == 0 {
				t.Errorf("no %s after parting", kind)
			}
		}
		if parted < 50 || held < 50/4 {
			t.Errorf("only %d edits after a rule parted into several ranges, %d reaching it", parted, held)
		}
	})
}

// tableOf is where the only table of a workbook is.
func tableOf(t *testing.T, data []byte) grid.Range {
	t.Helper()
	wb, err := ReadBytes(data)
	if err != nil {
		t.Fatal(err)
	}
	return wb.Sheets[0].Tables[0].Range
}

// recordsHeld are the rules of each cell of D as the record says them.
func recordsHeld(t *testing.T, data []byte) map[[2]int][]string {
	t.Helper()
	recs, _, err := rawRecords(data)
	if err != nil {
		t.Fatal(err)
	}
	held := map[[2]int][]string{}
	for _, rec := range recs {
		if rec.Kind != "cond" {
			continue
		}
		home := topLeft(rec.Areas)
		for _, a := range rec.Areas {
			for row := a.R1; row <= a.R2; row++ {
				for col := a.C1; col <= a.C2; col++ {
					says := "wide"
					if strings.HasPrefix(rec.Args[0], "=") {
						says = formula.Shift(rec.Args[0][1:], row-home[0], col-home[1])
					}
					held[[2]int{row, col}] = append(held[[2]int{row, col}], says)
				}
			}
		}
	}
	for _, l := range held {
		slices.Sort(l)
	}
	return held
}

// asRecorded is what rulesHeld gives, as recordsHeld says it.
func asRecorded(held cellRules) map[[2]int][]string {
	out := map[[2]int][]string{}
	for c, l := range held {
		for _, s := range l {
			if text, ok := strings.CutPrefix(s, "expression|"); ok {
				if strings.HasPrefix(text, "MOD(ROW()") {
					continue // fmt's banding
				}
				out[c] = append(out[c], text)
			} else {
				out[c] = append(out[c], "wide")
			}
		}
		slices.Sort(out[c])
	}
	return out
}

func sameHeld(t *testing.T, what string, got, want map[[2]int][]string) {
	t.Helper()
	for _, m := range []map[[2]int][]string{got, want} {
		for c := range m {
			if !slices.Equal(got[c], want[c]) {
				t.Errorf("%s\n%s: %q, want %q", what, grid.CellName(c[0], c[1]), got[c], want[c])
				return
			}
		}
	}
}

func afterParting(t *testing.T, r *rand.Rand, i int, parted, reached *int, done map[string]int) {
	t.Helper()
	path := filepath.Join(t.TempDir(), fmt.Sprintf("p%d.xlsx", i))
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
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	read := func() []byte {
		b, err := os.ReadFile(path)
		if err != nil {
			t.Fatal(err)
		}
		return b
	}
	var log []string
	edit := func(what string, fn func(a *Auto) error) bool {
		t.Helper()
		a, err := OpenAuto(path, read())
		if err != nil {
			t.Fatal(err)
		}
		defer a.Close()
		if err := fn(a); err != nil {
			log = append(log, what+": refused, "+err.Error())
			return false
		}
		if err := a.Save(false); err != nil {
			t.Fatalf("%s: %v", what, err)
		}
		log = append(log, what)
		return true
	}
	for k := range 1 + r.Intn(2) {
		look := []string{"fill=yellow", "bold"}[k] // two that look alike would be one rule
		from := 2 + r.Intn(3)
		at := grid.Range{R1: from, C1: 1 + r.Intn(3), R2: 8 + r.Intn(5), C2: 5 + r.Intn(2)}
		rule := [][]string{{fmt.Sprintf("=$B%d>2", from), look}, {fmt.Sprintf("=$E%d>2", from), look},
			{fmt.Sprintf("=$B%d>$F$3", from), look}, {"=$B$4>1", look}, {"top 2", look}, {"duplicates", look}, {"bars"}}[r.Intn(7)]
		edit(fmt.Sprint("cond ", at, rule), func(a *Auto) error { _, err := a.Cond("D", at, rule); return err })
	}
	tableRows := func() (string, func(a *Auto) error) {
		all := tableOf(t, read())
		at := all.R1 + 1 + r.Intn(all.R2-all.R1)
		if r.Intn(2) == 0 && all.R2-all.R1 > 3 {
			return fmt.Sprintf("table row %d deleted", at), func(a *Auto) error { return a.DeleteTableRows("D", all, at, at) }
		}
		return fmt.Sprintf("table row put in at %d", at), func(a *Auto) error { return a.InsertTableRows("D", all, at, 1) }
	}
	what, fn := tableRows()
	edit(what, fn)
	for range 4 {
		before := read()
		all := tableOf(t, before)
		recs, _, err := rawRecords(before)
		if err != nil {
			t.Fatal(err)
		}
		several := slices.ContainsFunc(recs, Record.several)
		if several {
			*parted++
		}
		c1, r1 := 1+r.Intn(8), 2+r.Intn(12)
		src := grid.Range{R1: r1, C1: c1, R2: r1 + r.Intn(4), C2: c1 + r.Intn(3)}
		dst := grid.Range{R1: 2 + r.Intn(14), C1: 1 + r.Intn(10)}
		if r.Intn(4) == 0 { // the whole table and what is beside it
			src, dst.C1 = grid.Range{R1: all.R1, C1: all.C1, R2: 16, C2: all.C1 + 6}, all.C1+8
		}
		dst.R2, dst.C2 = dst.R1+src.R2-src.R1, dst.C1+src.C2-src.C1
		n := 2 + r.Intn(12)
		kind := r.Intn(7)
		ok := false
		switch kind {
		case 0, 1:
			ok = edit(fmt.Sprintf("copy %s to %s", src, dst), func(a *Auto) error {
				_, err := a.CopyRange("D", src, "D", dst, CopyOptions{})
				return err
			})
		case 2, 3:
			ok = edit(fmt.Sprintf("move %s to %s", src, dst), func(a *Auto) error {
				_, err := a.MoveRange("D", src, "D", dst)
				return err
			})
		case 4:
			if r.Intn(2) == 0 {
				ok = edit(fmt.Sprint("row in at ", n), func(a *Auto) error { return a.InsertRows("D", n, 1) })
			} else {
				ok = edit(fmt.Sprint("row out at ", n), func(a *Auto) error { return a.DeleteRows("D", n, n) })
			}
		case 5:
			c := 4 + r.Intn(3)
			if r.Intn(2) == 0 {
				ok = edit(fmt.Sprint("column in at ", c), func(a *Auto) error { return a.InsertCols("D", c, 1) })
			} else {
				ok = edit(fmt.Sprint("column out at ", c), func(a *Auto) error { return a.DeleteCols("D", c, c) })
			}
		default:
			what, fn := tableRows()
			ok = edit(what, fn)
		}
		if !ok {
			done["refused"]++
			continue
		}
		done[strings.Fields(log[len(log)-1])[0]]++
		all4 := fmt.Sprintf("book %d\n%s", i, strings.Join(log, "\n"))
		data := read()
		was, _ := rulesHeld(t, before)
		now, _ := rulesHeld(t, data)
		// A rule over one range that a copy both takes a part of and lands on keeps
		// the cells pasted over (docs/deferred.md): not asked here.
		itself := kind <= 1 && slices.ContainsFunc(recs, func(rec Record) bool {
			return !rec.several() && !within(rec.Areas, src) && overlaps(rec.Areas, []grid.Range{src}) && overlaps(rec.Areas, []grid.Range{dst})
		})
		if kind <= 3 && !itself {
			if several && slices.ContainsFunc(recs, func(rec Record) bool { return rec.several() && overlaps(rec.Areas, []grid.Range{src, dst}) }) {
				*reached++
			}
			a, b := asRecorded(was), asRecorded(now)
			want := map[[2]int][]string{}
			for c, l := range a {
				if !dst.Contains(c[0], c[1]) && (kind <= 1 || !src.Contains(c[0], c[1])) {
					want[c] = l
				}
				if src.Contains(c[0], c[1]) {
					var there []string
					for _, s := range l {
						if s != "wide" && kind <= 1 {
							s = formula.Shift(s, dst.R1-src.R1, dst.C1-src.C1)
						}
						there = append(there, s)
					}
					slices.Sort(there)
					want[[2]int{c[0] + dst.R1 - src.R1, c[1] + dst.C1 - src.C1}] = there
				}
			}
			if kind >= 2 { // what a rule reads may have moved: only how many there are
				count := func(m map[[2]int][]string) map[[2]int][]string {
					for c, l := range m {
						m[c] = slices.Repeat([]string{"a rule"}, len(l))
					}
					return m
				}
				b, want = count(b), count(want)
			}
			sameHeld(t, all4+"\nthe rules", b, want)
		}
		sameHeld(t, all4+"\nthe record", recordsHeld(t, data), asRecorded(now))
		tidy := path + ".fmt.xlsx"
		if err := os.WriteFile(tidy, data, 0o600); err != nil {
			t.Fatal(err)
		}
		if _, err := Format(tidy, FormatOptions{Preset: style.Default}); err != nil {
			t.Fatalf("%s\nfmt: %v", all4, err)
		}
		tidied, err := os.ReadFile(tidy)
		if err != nil {
			t.Fatal(err)
		}
		left, _ := rulesHeld(t, tidied)
		sameHeld(t, all4+"\nafter fmt", asRecorded(left), asRecorded(now))
		if t.Failed() {
			for _, b := range [][]byte{before, data} {
				fs, _ := Features(b)
				recs, _, _ := rawRecords(b)
				for _, f := range fs {
					t.Logf("%s %s %s %s", f.Kind, f.Where, f.Type, f.Rule)
				}
				for _, rec := range recs {
					t.Logf("record %s %s", rec.Ref, rec.Text())
				}
			}
			return
		}
	}
}
