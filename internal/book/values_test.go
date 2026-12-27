package book

import (
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
)

// TestValuesAsFull makes the same random edits on made-up CSV files on the
// cells in memory (xlsx.Values) and, from the first edit or some later one on,
// with the full editor: the same file, the same results, the same cells
// written.
func TestValuesAsFull(t *testing.T) {
	rounds := 240 // SHEETS_VALUES_ROUNDS=5000 for longer
	if n, err := strconv.Atoi(os.Getenv("SHEETS_VALUES_ROUNDS")); err == nil {
		rounds = n
	}
	const parts = 8
	for part := range parts {
		t.Run(strconv.Itoa(part), func(t *testing.T) {
			t.Parallel()
			for seed := part; seed < rounds; seed += parts {
				valuesAsFull(t, seed)
			}
		})
	}
}

func valuesAsFull(t *testing.T, seed int) {
	dir := t.TempDir()
	{
		rnd := rand.New(rand.NewSource(int64(seed)))
		text := madeUp(rnd)
		n := 1 + rnd.Intn(6)
		file := filepath.Join(dir, "data.csv")
		run := func(full int) (out, said string) {
			rnd := rand.New(rand.NewSource(int64(seed)))
			if err := os.WriteFile(file, []byte(text), 0o644); err != nil {
				t.Fatal(err)
			}
			ed, err := Edit(file, false)
			if err != nil {
				t.Fatal(err)
			}
			defer ed.Close()
			var log strings.Builder
			for i := range n {
				if i == full {
					if _, err := ed.Looks("data", grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}); err != nil { // the full editor takes over
						t.Fatal(err)
					}
				}
				what, res, err := randomEdit(rnd, ed)
				fmt.Fprintf(&log, "%s: %s %v\n", what, res, err)
				if err != nil {
					return "", log.String()
				}
			}
			if err := ed.Save(false); err != nil {
				return "", log.String() + err.Error()
			}
			fmt.Fprintf(&log, "cells written: %d\n%v\n", writtenIn(ed), ed.Warnings())
			b, _ := os.ReadFile(file)
			return string(b), log.String()
		}
		got, said := run(-1)
		for _, full := range []int{0, rnd.Intn(n)} {
			want, wanted := run(full)
			if got != want || said != wanted {
				t.Fatalf("seed %d, full editor from edit %d:\n%q\n%s\ngives %q\nfull  %q\n%s", seed, full, text, said, got, want, wanted)
			}
		}
	}
}

func writtenIn(ed Editor) int {
	var set xlsx.CellSet
	for _, ef := range ed.(Tracked).Effects() {
		for _, op := range ef.Ops {
			set = set.Moved(func(r, c int) (int, int, bool) {
				at := &r
				if op.Cols {
					at = &c
				}
				if *at >= op.At {
					if *at < op.At-op.N {
						return 0, 0, false
					}
					*at += op.N
				}
				return r, c, true
			})
		}
		set.Join(&ef.Cells)
		for _, own := range ef.Written.Sheets() {
			set.Join(own)
		}
	}
	return set.Len()
}

func madeUp(rnd *rand.Rand) string {
	sep := []string{",", ",", ";", "\t"}[rnd.Intn(4)]
	kinds := [][]string{
		{"1", "2", "30", "4"}, {"1.50", "2.25", "3.00", "10.10"}, {"1,200", "3,400", "50"}, {"$5.50", "$1,200.00", "$3"},
		{"12%", "5%", "7.5%"}, {"2026-01-02", "2026-03-04", "2025-12-31"}, {"10:30", "09:15"}, {"2026-01-02 10:30", "2026-01-02 10:30:15"},
		{"a", "b", "Name", "b, c", `say "x"`, "two\nlines"}, {"TRUE", "true", "FALSE"}, {"1", "x", "", "2026-01-02"}, {"5 kr", "7 kr"}, {"", "", "9"}, {"3,5", "4,25"}, {"_x41_", "é v"},
	}
	cols := 1 + rnd.Intn(4)
	col := make([][]string, cols)
	for i := range col {
		col[i] = kinds[rnd.Intn(len(kinds))]
	}
	var b strings.Builder
	nl := []string{"\n", "\n", "\r\n"}[rnd.Intn(3)]
	rows := rnd.Intn(9)
	for r := range rows {
		for c := range cols {
			if c > 0 {
				b.WriteString(sep)
			}
			v := col[c][rnd.Intn(len(col[c]))]
			if r == 0 && rows > 2 {
				v = fmt.Sprintf("Head%d", c)
			}
			if strings.ContainsAny(v, "\n\""+sep) {
				v = `"` + strings.ReplaceAll(v, `"`, `""`) + `"`
			}
			b.WriteString(v)
		}
		if r < rows-1 || rnd.Intn(3) > 0 {
			b.WriteString(nl)
		}
	}
	return b.String()
}

func randomEdit(rnd *rand.Rand, ed Editor) (what, res string, err error) {
	typed := []string{"7", "1.5", "2.10", "1,300", "$9.99", "15%", "2026-05-06", "11:45", "2026-05-06 11:45:30", "word", "TRUE", "", "'007", "'", "8 kr", "a,b", "_x000D_"}
	row, col, n := 1+rnd.Intn(11), 1+rnd.Intn(5), 1+rnd.Intn(3)
	r := grid.Range{R1: row, C1: col, R2: row + rnd.Intn(6), C2: col + rnd.Intn(3)}
	if rnd.Intn(4) == 0 {
		r = grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols}
	}
	switch k := rnd.Intn(14); k {
	case 0:
		return fmt.Sprint("insert rows ", row, n), "", ed.InsertRows("data", row, n)
	case 1:
		return fmt.Sprint("delete rows ", row, n), "", ed.DeleteRows("data", row, row+n-1)
	case 2:
		return fmt.Sprint("insert cols ", col, n), "", ed.InsertCols("data", col, n)
	case 3:
		return fmt.Sprint("delete cols ", col, n), "", ed.DeleteCols("data", col, col+n-1)
	case 4:
		keys := []xlsx.SortKey{{Col: r.C1, Desc: rnd.Intn(2) == 0}, {Col: min(r.C1+1, r.C2)}}
		x, err := ed.SortRange("data", r, keys)
		return fmt.Sprint("sort ", r, keys), fmt.Sprint(x), err
	case 5:
		x, skipped, err := ed.Replace("", nil, func(s string) (string, bool) { return strings.ReplaceAll(s, "0", "4"), true }, false)
		return "replace", fmt.Sprint(x, skipped), err
	case 6:
		x, err := ed.ClearRange("data", r, xlsx.ClearWhat{Contents: true})
		return fmt.Sprint("clear ", r), fmt.Sprint(x), err
	case 7:
		used := ed.Workbook().Sheets[0].Used()
		if used.Empty() {
			return "", "", nil
		}
		ed.ExtendTable("data", used, n)
		for i := range n {
			for c := 1; c <= used.C2; c++ {
				v := typed[rnd.Intn(len(typed))]
				what += fmt.Sprintf(" %q", v)
				if err := ed.Set("data", used.R2+1+i, c, input.Parse(v, false)); err != nil {
					return what, "", err
				}
			}
		}
		return "append" + what, "", nil
	case 8:
		if rnd.Intn(4) == 0 {
			return "clear all", "", ed.Clear("data")
		}
		v, why, ok := ed.(ValuesOnly).EvalAt("data", row, col, "SUM(A1:C5)*2")
		return "eval", fmt.Sprint(v, why, ok), nil
	}
	v := typed[rnd.Intn(len(typed))]
	return fmt.Sprintf("set %s %q", grid.CellName(row, col), v), "", ed.Set("data", row, col, input.Parse(v, false))
}

// Text no cell of an xlsx file holds as it is (control characters, escapes,
// more than 32,767 characters) stays what it was in the rows around an edit.
func TestValuesKeepOddText(t *testing.T) {
	file := filepath.Join(t.TempDir(), "odd.csv")
	long := strings.Repeat("x", 40000)
	text := "a,b\n1,\x0bv\n2,_x0041_\n3," + long + "\n"
	if err := os.WriteFile(file, []byte(text), 0o644); err != nil {
		t.Fatal(err)
	}
	ed, err := Edit(file, false)
	if err != nil {
		t.Fatal(err)
	}
	for row := 2; row <= 4; row++ {
		if err := ed.Set("odd", row, 1, input.Parse("7", false)); err != nil {
			t.Fatal(err)
		}
	}
	if err := ed.Save(false); err != nil {
		t.Fatal(err)
	}
	b, _ := os.ReadFile(file)
	if want := "a,b\n7,\x0bv\n7,_x0041_\n7," + long + "\n"; string(b) != want {
		t.Errorf("got %.60q", b)
	}
}

// A copy or a move goes through a workbook, which cannot hold such a text: it
// is refused, and says which cell.
func TestOddTextRefusedByWorkbook(t *testing.T) {
	at := func(cell string) grid.Range {
		r, c, _ := grid.ParseCell(cell)
		return grid.Range{R1: r, C1: c, R2: r, C2: c}
	}
	for name, c := range map[string]struct{ text, says string }{
		"long":    {strings.Repeat("x", 32768), "!B3 is longer than"},
		"control": {"p\x07q", "!B3 has a control character"},
		"fits":    {strings.Repeat("x", 32767), ""},
		"escape":  {"_x0007_ \t é 😀", ""},
	} {
		text := "a,b\n1,2\n3," + c.text + "\n"
		for _, edit := range []string{"copy", "move"} {
			file := filepath.Join(t.TempDir(), name+".csv")
			if err := os.WriteFile(file, []byte(text), 0o644); err != nil {
				t.Fatal(err)
			}
			ed, err := Edit(file, false)
			if err != nil {
				t.Fatal(err)
			}
			if edit == "copy" {
				_, err = ed.CopyRange(name, at("A2"), name, at("C2"), CopyOptions{})
			} else {
				_, err = ed.MoveRange(name, at("A2"), name, at("C2"))
			}
			if c.says != "" {
				if err == nil || !strings.Contains(err.Error(), name+c.says) {
					t.Errorf("%s, %s: %v", name, edit, err)
				}
				continue
			}
			if err != nil {
				t.Errorf("%s, %s: %v", name, edit, err)
				continue
			}
			if err := ed.Save(false); err != nil {
				t.Fatal(err)
			}
			if b, _ := os.ReadFile(file); !strings.Contains(string(b), c.text) {
				t.Errorf("%s, %s: the text was changed: %.60q", name, edit, b)
			}
		}
	}
}
