package cli

import (
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsxtest"
)

// Grow both the column of formulas and the batch. Saving the workbook
// after each insertion walks every formula for every line of the batch.
func TestGrowthOfBatchInserts(t *testing.T) {
	for _, unit := range []string{"rows", "cols"} {
		t.Run(unit, func(t *testing.T) {
			allocated := func(n int) uint64 {
				file := filepath.Join(t.TempDir(), "book.xlsx")
				var data, script strings.Builder
				data.WriteString("Price\tCount\tTotal\tTax\tNet\n")
				for i := 2; i <= n*80; i++ {
					fmt.Fprintf(&data, "2\t%d\t=A%d*B%d\t=C%d/10\t=C%d-D%d\n", i, i, i, i, i, i)
				}
				if out, code := runCLI(data.String(), "write", file, "Data!A1"); code != 0 {
					t.Fatal(out)
				}
				for i := range n {
					at := "3"
					if unit == "cols" {
						at = grid.ColName(i + 2)
					}
					fmt.Fprintf(&script, "%s insert Data!%s\n", unit, at)
				}
				var start, end runtime.MemStats
				runtime.ReadMemStats(&start)
				out, code := runCLI(script.String(), "do", file)
				runtime.ReadMemStats(&end)
				if code != 0 || strings.Count(out, "inserted 1 ") != n {
					t.Fatalf("%s: %.600s", unit, out)
				}
				return end.TotalAlloc - start.TotalAlloc
			}
			small, large := allocated(6), allocated(24)
			t.Logf("%d to %d bytes", small, large)
			if large > 6*small {
				t.Errorf("4x as many formulas and inserts allocated %.2fx", float64(large)/float64(small))
			}
		})
	}
}

// With the workbook written out on each line every edit gets its own
// editor. Compare not just what was saved but what each command said.
func TestBatchInsertsAsSeparate(t *testing.T) {
	file := filepath.Join(t.TempDir(), "book.xlsx")
	if out, code := runCLI("Item\tCount\tCost\nApples\t3\t=B2*2\nPears\t4\t=B3*2\n", "write", file, "Data!A1"); code != 0 {
		t.Fatal(out)
	}
	if out, code := runCLI("", "set", file, "Totals!A1", "=SUM(Data!C2:C3)", "Totals!B1", "=ROWS(Data!B2:B3)", "Totals!C1", "=COLUMNS(Data!A1:C1)"); code != 0 {
		t.Fatal(out)
	}
	original := mustRead(t, file)
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		for _, trial := range []struct {
			script, flag, says string
			fails              bool
		}{
			{"style Data!A1:C1 bold\n" + strings.Repeat("rows insert Data!2\n", 5) + "read Data", "", "inserted 1 row", false},
			{"rows insert Data!3\nrows insert Data!4:5\nrows insert Data!6 -n 2\nrows insert 5\nread Totals", "--json", "inserted 2 rows", false},
			{"cols insert Data!B\ncols insert Data!C --count 2\ncols insert Data!C:D\ncols insert E\nread Totals", "", "inserted 2 columns", false},
			{strings.Repeat("rows insert Data!3\n", 4) + "rows insert Data!2\nrows insert Totals!1\nread Totals", "", "Totals!1", false},
			{strings.Repeat("cols insert Data!B\n", 4) + "read Data\ncols insert Data!B\nread Totals", "--json", "inserted 1 column", false},
			{strings.Repeat("rows insert Data!3\n", 4) + "rows insert Data!2:4 -n 2", "-q", "line 5", true},
			{"set Data!F2 =A1048573\n" + strings.Repeat("rows insert Data!2\n", 5), "-q", "#REF!", false},
			{"set Data!F2 =XFA2\n" + strings.Repeat("cols insert Data!B\n", 5), "--json", "#REF!", false},
			{"set Data!F2 '=IF(ROW()=5,INDIRECT(\"F5\"),0)'\n" + strings.Repeat("rows insert Data!2\n", 5), "-q", "circular", false},
		} {
			args := []string{"do", file}
			if trial.flag != "" {
				args = append(args, trial.flag)
			}
			run := func(lines string) (string, []byte) {
				if err := os.WriteFile(file, original, 0600); err != nil {
					t.Fatal(err)
				}
				out, code := runCLI(lines, args...)
				if (code != 0) != trial.fails || !strings.Contains(out, trial.says) {
					t.Fatalf("%s %s: exit %d, wanted %q in %s", mode, lines, code, trial.says, out)
				}
				data := mustRead(t, file)
				if trial.fails && !bytes.Equal(original, data) {
					t.Fatalf("%s: a refusal changed the file", lines)
				}
				return strings.ReplaceAll(out, " insert book.xlsx ", " insert "), data
			}
			want, before := run(strings.ReplaceAll(trial.script, " insert ", " insert book.xlsx "))
			got, after := run(trial.script)
			if got != want {
				t.Errorf("%s %s: %s; want %s", mode, trial.script, got, want)
			}
			if err := xlsxtest.SameSpelledOut(before, after); err != nil {
				t.Errorf("%s %s: %v", mode, trial.script, err)
			}
		}
	}
}
