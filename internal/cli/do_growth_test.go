//go:build unix

package cli

import (
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/testwork"
	"github.com/eemax/sheets/internal/work"
)

// Repeat a complete operation, including its inverse if needed, so each
// iteration has work to do. For growing lists put each edit on a fresh row.
// Total allocation is independent of the clock and includes discarded saves.
func TestGrowthOfBatchLines(t *testing.T) {
	ops := []string{
		"info", "peek", "read Data", "find item", "lint", "check", "query 'SELECT * FROM Data'", "chart list",
		"write Data!A2 <<END\nitem\nEND", "clear Data!D2", "copy Data!A2 Data!E2", "move Data!A2 Data!E2\nmove Data!E2 Data!A2",
		"fill Data!D2:D5 1 2", "sort Data Value:desc\nsort Data Value", "replace item thing\nreplace thing item", "fmt",
		"link Data!A@ https://example.com", "name Data!A1 Label", "view Data --freeze B2", "filter Data!A1:B4 Value=1\nfilter Data --off",
		"validate Data!B@ whole between 1 and 9", "cond Data!B2 '> 2' bold\ncond Data --clear",
		"sheet add Extra\nsheet rename Extra One\nsheet hide One\nsheet show One\nsheet move One --first\nsheet delete One",
		"sheet copy Data Other\nsheet delete Other", "sheet redate Data --months 1",
		"table add Data!A1:B4 Goods\ntable style Goods TableStyleLight9\ntable resize Goods A1:B5\ntable total Goods Value=sum\ntable rename Goods Sold\ntable remove Sold",
		"chart add Data!A1:B4 --type bar --at H2\nchart set Data!H2 --title New\nchart delete Data!H2",
		"rows group Data!2:3\nrows fold Data!2:3\nrows unfold Data!2:3\nrows ungroup Data!2:3",
		"cols group Data!A:B\ncols fold Data!A:B\ncols unfold Data!A:B\ncols ungroup Data!A:B",
		"rows delete Data!8", "cols delete Data!H",
		"copy Data!A2 Data!E@", "fill Data!E@:G@ 1 2", "move Data!A2 Data!E@\nmove Data!E@ Data!A2",
		"write Data!D@ <<END\nhello\t23\nEND", "name Data!A@ Item_@",
		"style Data!A@:C@ bold", "style Data!A@ format=0.00", "style Data!A@ height=20",
		"note Data!C@ hi --author Bo", "validate Data!D@:E@ whole between 1 and 9 --warn",
		"cond Data!A@ '> 5' fill=red",
		"style Data!A@ bold\nnote Data!B@ hello", "set Data!C@ 2\nstyle Data!C@ bold",
		"set Data!B@:C@ 7 --raw", "link Data!A@ https://example.com/@\nset Data!C@ hello",
		"set Data!C@ 1", "note Data!C@ test", "style Data!C@ bold", "rows insert Data!2", "cols insert Data!B",
	}
	seen := map[string]bool{}
	root := (&app{}).root()
	dir := t.TempDir()
	file := filepath.Join(dir, "book.xlsx")
	if out, code := runCLI("Item\tValue\nitem\t1\nb\t2\nc\t3\n", "write", file, "Data!A1"); code != 0 {
		t.Fatal(out)
	}
	original, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	// A real workbook often has formulas and names before the first
	// edit. Grow both the cells and the style records on those books.
	type batchCase struct{ label, setup, op string }
	const pairs = "set Data!B@ 5\nstyle Data!B@ bold"
	cases := []batchCase{
		{"pairs-with-formula", "set Data!Z1 =SUM(Y2:Y9)", pairs},
		{"pairs-with-name", "name Data!A1 Label", pairs},
		{"pairs-with-dates", "", "set Data!B@ 2026-01-02\nstyle Data!B@ bold"},
		{"pairs-with-new-formulas", "", "set Data!D@ =B@+1\nstyle Data!D@ bold"},
		{"pairs-with-named-input", "name Data!B2 Rate", "set Data!B@ 5 Data!D@ =B@*Rate\nstyle Data!B@:D@ bold"},
	}
	for _, op := range ops {
		cases = append(cases, batchCase{op: op})
	}
	for _, tc := range cases {
		op := tc.op
		steps, err := parseScript(op)
		if err != nil {
			t.Fatal(err)
		}
		name := tc.label
		for _, st := range steps {
			c, _, err := root.Find(st.args)
			if err != nil {
				t.Fatal(err)
			}
			seen[wordsOf(c)] = true
			if name == "" {
				name = wordsOf(c)
			}
		}
		t.Run(name, func(t *testing.T) {
			base := original
			if tc.setup != "" {
				if err := os.WriteFile(file, original, 0600); err != nil {
					t.Fatal(err)
				}
				if out, code := runCLI(tc.setup, "do", file, "-q"); code != 0 {
					t.Fatal(out)
				}
				base = mustRead(t, file)
			}
			if name == "rows insert" {
				// Shifting notes used to re-read the drawing for each line.
				var notes strings.Builder
				for i := range 100 {
					fmt.Fprintf(&notes, "note Data!B%d item\n", i+2)
				}
				if err := os.WriteFile(file, original, 0600); err != nil {
					t.Fatal(err)
				}
				if out, code := runCLI(notes.String(), "do", file, "-q"); code != 0 {
					t.Fatal(out)
				}
				base = mustRead(t, file)
			}
			measure := func(n int) (uint64, time.Duration) {
				if err := os.WriteFile(file, base, 0600); err != nil {
					t.Fatal(err)
				}
				var b strings.Builder
				if name == "sheet redate" {
					b.WriteString("cond Data!B2 '=B2>DATE(2026,3,1)' bold\n")
				}
				for i := range n {
					b.WriteString(strings.ReplaceAll(op, "@", fmt.Sprint(i+2)))
					b.WriteByte('\n')
				}
				var was, now runtime.MemStats
				runtime.ReadMemStats(&was)
				start := used(t)
				out, code := runCLI(b.String(), "do", file, "-q")
				elapsed := used(t) - start
				runtime.ReadMemStats(&now)
				if code != 0 {
					t.Fatalf("%s: %.600s", op, out)
				}
				return now.TotalAlloc - was.TotalAlloc, elapsed
			}
			n := 10
			if strings.Contains(op, "@") || strings.Contains(op, " insert ") {
				n = testwork.Size(100, 32)
			}
			checkBatchGrowth(t, n, measure)
		})
	}
	for name := range writes {
		if !seen[name] && notInBatch[strings.Fields(name)[0]] == "" {
			t.Errorf("add batch growth case for %s", name)
		}
	}
}

// Grow the number of columns, not their height: making another pass
// over all previous columns for every line would cost sixteen times as
// much for four times the work. Include making and reporting the file.
func TestGrowthOfBatchFormulas(t *testing.T) {
	const rows = 1050
	file := filepath.Join(t.TempDir(), "book.xlsx")
	if out, code := runCLI(strings.Repeat("12\n", rows), "write", file, "Data!A1"); code != 0 {
		t.Fatal(out)
	}
	original := mustRead(t, file)
	for _, f := range []string{"A1*2", "TODAY()-A1", `INDIRECT("A"&ROW())`, "OFFSET($A$1,ROW()-1,0)"} {
		t.Run(f, func(t *testing.T) {
			measure := func(n int) (uint64, time.Duration) {
				if err := os.WriteFile(file, original, 0600); err != nil {
					t.Fatal(err)
				}
				var b strings.Builder
				for i := range n {
					col := 'B' + i
					fmt.Fprintf(&b, "set Data!%c1:%c%d '=%s+%d'\n", col, col, rows, f, i)
				}
				var was, now runtime.MemStats
				runtime.ReadMemStats(&was)
				start := used(t)
				var out string
				var code int
				work.In(work.New(time.Hour), func() { out, code = runCLI(b.String(), "do", file) })
				elapsed := used(t) - start
				runtime.ReadMemStats(&now)
				if code != 0 || strings.Count(out, "formulas: ") != n || strings.Contains(out, "not evaluated:") {
					t.Fatalf("unexpected reports: %.600s", out)
				}
				return now.TotalAlloc - was.TotalAlloc, elapsed
			}
			checkBatchGrowth(t, testwork.Size(3, 2), measure)
		})
	}
}

func checkBatchGrowth(t *testing.T, n int, measure func(int) (uint64, time.Duration)) {
	t.Helper()
	a, small := measure(n)
	b, large := measure(4 * n)
	// Only repeat a noisy measurement. CPU includes collection
	// that may have begun in another subtest.
	if large > 6*small {
		_, again := measure(n)
		_, then := measure(4 * n)
		small, large = small+again, large+then
	}
	t.Logf("%d to %d bytes, %s to %s CPU", a, b, small, large)
	if large > 6*small {
		t.Errorf("4x lines took %v instead of %v", large, small)
	}
	if b > 6*a {
		t.Errorf("4x lines allocated %.2fx", float64(b)/float64(a))
	}
}
