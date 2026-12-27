package sheets

import (
	"bytes"
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"sync/atomic"
	"testing"

	"github.com/eemax/sheets/internal/testwork"
)

// books are the test workbooks a program could hold.
func books(t testing.TB) []string {
	var out []string
	for _, dir := range []string{"internal/xlsx/testdata", "internal/xlsx/testdata/sight"} {
		found, err := filepath.Glob(dir + "/*.xlsx")
		if err != nil {
			t.Fatal(err)
		}
		out = append(out, found...)
	}
	if len(out) < 20 {
		t.Fatalf("%d test workbooks found", len(out))
	}
	return out
}

func opened(t testing.TB, file string) *Workbook {
	data, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	w, err := Open(filepath.Base(file), data)
	if err != nil {
		return nil // one to be refused
	}
	return w
}

// something to type in a cell, near what is there.
func something(r *rand.Rand, w *Workbook) (cell, value string) {
	names := w.Sheets()
	sheet := names[r.Intn(len(names))]
	u := w.Used(sheet)
	at := func() Place {
		return Place{sheet, 1 + r.Intn(u.Row2+2), 1 + r.Intn(u.Col2+2)}
	}
	p := at()
	ref := func() string {
		q := at()
		q.Sheet = sheet
		return strings.TrimPrefix(q.String()[strings.LastIndex(q.String(), "!"):], "!")
	}
	switch r.Intn(12) {
	case 0:
		value = "a word"
	case 1:
		value = "12%"
	case 2:
		value = "2027-03-0" + fmt.Sprint(1+r.Intn(9))
	case 3:
		value = ""
	case 4:
		value = "=" + ref() + "+" + ref()
	case 5:
		value = "=SUM(" + ref() + ":" + ref() + ")"
	case 6:
		value = "=IF(" + ref() + ">3,\"yes\"," + ref() + ")"
	case 7:
		value = "TRUE"
	case 8:
		value = "=" + ref() + "/0"
	default:
		value = fmt.Sprint(r.Intn(4000)) + []string{"", ".5", ".125"}[r.Intn(3)]
	}
	return p.String(), value
}

func sameWorkbook(a, b *Workbook) error {
	x, err := a.Bytes()
	if err != nil {
		return err
	}
	y, err := b.Bytes()
	if err != nil {
		return err
	}
	if !bytes.Equal(x, y) {
		if dir := os.Getenv("DIFFER"); dir != "" {
			os.WriteFile(dir+"/a.xlsx", x, 0o644)
			os.WriteFile(dir+"/b.xlsx", y, 0o644)
		}
		return fmt.Errorf("the files differ: %d and %d bytes", len(x), len(y))
	}
	return nil
}

func sameCells(a, b *Workbook, but ...string) error {
	for _, sheet := range a.Sheets() {
		if slices.Contains(but, sheet) {
			continue
		}
		if x, y := a.Used(sheet), b.Used(sheet); x != y {
			return fmt.Errorf("%s reaches %v and %v", sheet, x, y)
		}
		for p, c := range a.Cells(a.Used(sheet)) {
			if d := b.Cell(p); c != d {
				return fmt.Errorf("%v is %+v %s and %+v %s", p, c, c.Formula, d, d.Formula)
			}
		}
	}
	return nil
}

// eachBook runs a test on every fixture, side by side: what is held of one
// workbook has nothing to do with another. It ends when they all have. The race
// detector gets a sixth of them; the plain run has them all.
func eachBook(t *testing.T, test func(t *testing.T, i int, file string)) {
	bookCases(t, false, test)
}

func bookCases(t *testing.T, rotate bool, test func(t *testing.T, i int, file string)) {
	t.Run("books", func(t *testing.T) {
		files := books(t)
		for i, file := range files {
			if rotate && (testwork.Sampling() || testwork.Whole()) {
				if !testwork.Take(i, len(files)) && filepath.Base(file) != "aud_plain.xlsx" {
					continue
				}
			} else if raceSlow > 1 && i%6 != 0 {
				continue
			}
			t.Run(filepath.Base(file), func(t *testing.T) {
				t.Parallel()
				test(t, i, file)
			})
		}
	})
}

// Cells typed one after the other into a held workbook, whose file is written
// now and then, leave what saving and opening the file after each would have:
// the same answers, the same cells, and the same file to the byte. And no
// version ever changes under another.
func TestTyped(t *testing.T) {
	var quick atomic.Int64
	eachBook(t, func(t *testing.T, i int, file string) {
		w := opened(t, file)
		if w == nil {
			return
		}
		r := rand.New(rand.NewSource(int64(i)))
		steps := 24
		if testing.Short() {
			steps = 8
		}
		reopened := opened(t, file)
		type version struct {
			w     *Workbook
			cells string
		}
		var kept []version
		for n := range steps {
			var cmds []Command
			for range 1 + r.Intn(2)*r.Intn(4) {
				cell, value := something(r, w)
				if value == "" {
					cmds = append(cmds, Cmd("clear", cell))
				} else {
					cmds = append(cmds, Cmd("set", cell, value))
				}
			}
			what := fmt.Sprint("step ", n, ": ", cmds)
			kept = append(kept, version{w, all(w)})
			a, errA := w.Run(cmds...)
			b, errB := reopened.Run(cmds...)
			if (errA == nil) != (errB == nil) || errA != nil && errA.Error() != errB.Error() {
				t.Fatalf("%s: held %v, reopened %v", what, errA, errB)
			}
			if errA != nil {
				continue
			}
			for i := range a.Said {
				if a.Said[i].Text != b.Said[i].Text || a.Said[i].Problems != b.Said[i].Problems {
					t.Fatalf("%s: held, it says\n%s\nreopened\n%s", what, a.Said[i].Text, b.Said[i].Text)
				}
			}
			if a.Changed() && !a.After.state.Written() {
				quick.Add(1)
			}
			if err := sameCells(a.After, b.After); err != nil {
				t.Fatalf("%s: held and reopened, %v", what, err)
			}
			if n%5 == 4 {
				if x, y := a.Report(), b.Report(); x != y {
					t.Fatalf("%s: held, the report is\n%s\nreopened\n%s", what, x, y)
				}
			}
			if n%6 == 3 {
				if err := sameView(a.After, b.After); err != nil {
					t.Fatalf("%s: held and reopened, %v", what, err)
				}
			}
			if n%3 == 2 {
				if err := sameWorkbook(a.After, b.After); err != nil {
					t.Fatalf("%s: %v", what, err)
				}
			}
			w = a.After
			data, err := b.After.Bytes()
			if err != nil {
				t.Fatal(err)
			}
			if reopened, err = Open(w.Name(), data); err != nil {
				t.Fatal(err)
			}
		}
		for n, v := range kept {
			if all(v.w) != v.cells {
				t.Fatalf("the workbook before step %d is not as it was", n)
			}
		}
	})
	if raceSlow == 1 && quick.Load() < 200 {
		t.Errorf("only %d changes were quick ones", quick.Load())
	}
	t.Log(quick.Load(), "quick")
}

func all(w *Workbook) string {
	var b strings.Builder
	for _, sheet := range w.Sheets() {
		for p, c := range w.Cells(w.Used(sheet)) {
			fmt.Fprintf(&b, "%v %+v\n", p, c)
		}
	}
	return b.String()
}

// TestTypedOverCategories types the name over a chart's categories, which says its language
// and is named nowhere in its part: the chart is drawn anew at once, not when its file is
// written.
func TestTypedOverCategories(t *testing.T) {
	data, err := os.ReadFile("internal/xlsx/testdata/chart_saved_openpyxl.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	w, err := Open("book.xlsx", data)
	if err != nil {
		t.Fatal(err)
	}
	run, err := w.Run(Cmd("set", "Course!A3", "a word")) // the first has the workbook known
	if err != nil {
		t.Fatal(err)
	}
	if _, err := run.After.View("Course"); err != nil {
		t.Fatal(err)
	}
	if run, err = run.After.Run(Cmd("set", "Rank!H20", "1")); err != nil {
		t.Fatal(err)
	}
	if run, err = run.After.Run(Cmd("set", "Course!A1", "yes")); err != nil {
		t.Fatal(err)
	}
	held, err := run.After.View("Course")
	if err != nil {
		t.Fatal(err)
	}
	format := func(v *View) string { return v.Charts[0].ValueFormat }
	was, now := format(held), ""
	file, err := run.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	if w, err = Open("book.xlsx", file); err != nil {
		t.Fatal(err)
	}
	if held, err = w.View("Course"); err != nil {
		t.Fatal(err)
	}
	if now = format(held); was != now || !strings.Contains(now, `"M"`) {
		t.Errorf("the chart's values are written %s, and in the file %s", was, now)
	}
}
