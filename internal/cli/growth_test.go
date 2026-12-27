//go:build unix

package cli

import (
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"syscall"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/testwork"
)

// used is the processor's time this process has taken.
func used(t *testing.T) time.Duration {
	t.Helper()
	var u syscall.Rusage
	if err := syscall.Getrusage(syscall.RUSAGE_SELF, &u); err != nil {
		t.Fatal(err)
	}
	return time.Duration(u.Utime.Nano())
}

// TestGrowthOfCommands has commands take on four times as much, where what they do to one row,
// column or line once went over all the others: the processor's time grows by about four, and
// by sixteen where that comes back. (What calculating costs a row is TestGrowth's, in the
// engine.) A new command that goes over many of a kind is added here.
func TestGrowthOfCommands(t *testing.T) {
	dir := t.TempDir()
	run := func(input string, args ...string) {
		if out, code := runCLI(input, args...); code != 0 {
			t.Fatalf("%s: exit %d\n%.600s", args[0], code, out)
		}
	}
	// rows is a table of so many rows, of which many look alike, with a running total.
	rows := func(file string, n int) {
		r := rand.New(rand.NewSource(3))
		var b strings.Builder
		b.WriteString("Key\tUnits\tNote\tSo far\n")
		for i := 2; i <= n+1; i++ {
			units, note := "", ""
			if r.Intn(3) == 0 {
				units = fmt.Sprint(r.Intn(1e6))
			}
			if r.Intn(8) == 0 {
				note = fmt.Sprintf("s%d", r.Intn(200))
			}
			fmt.Fprintf(&b, "k%d\t%s\t%s\t=SUM(B$2:B%d)\n", r.Intn(30), units, note, i)
		}
		run(b.String(), "write", file, "S!A1")
	}
	for _, c := range []struct {
		name string
		n    int
		make func(file string, n int)
		do   func(file string, n int) (input string, args []string)
	}{
		{"sort rows that look alike", 7000, rows, func(file string, n int) (string, []string) {
			return "", []string{"sort", file, "S", "Key"}
		}},
		// Each pair of notes lands beside a pair of amounts in B. Every
		// running total ends in B too. Trying every pair for every total
		// must show even when the random example has few such pairs.
		{"sort rows that look alike/paired notes", 1200, func(file string, n int) {
			var b strings.Builder
			b.WriteString("Key\tUnits\tNote\tSo far\n")
			for i := range n {
				units, note := "", ""
				if i%3 < 2 {
					units = "1"
					if i%6 < 3 {
						note = "memo"
					}
				}
				// Swap the two triples. The third row of each keeps pairs apart.
				fmt.Fprintf(&b, "k%06d\t%s\t%s\t=SUM(B$2:B%d)\n", (i/3)^1, units, note, i+2)
			}
			run(b.String(), "write", file, "S!A1")
		}, func(file string, n int) (string, []string) {
			return "", []string{"sort", file, "S", "Key"}
		}},
		{"fmt many columns", 800, func(file string, n int) {
			head, row := make([]string, n), make([]string, n)
			for i := range head {
				head[i], row[i] = fmt.Sprintf("Column %d", i), fmt.Sprint(i)
			}
			run(strings.Join(head, "\t")+"\n"+strings.Repeat(strings.Join(row, "\t")+"\n", 3), "write", file, "S!A1")
		}, func(file string, n int) (string, []string) {
			return "", []string{"fmt", file}
		}},
		{"cells emptied under running totals", 4000, rows, func(file string, n int) (string, []string) {
			return "", []string{"clear", file, fmt.Sprintf("S!B5:B%d", n/2)}
		}},
		{"lint a running total of row sums", 2000, func(file string, n int) {
			var b strings.Builder
			b.WriteString("Units\tMore\tRow\tSo far\tAll\n")
			for i := 2; i <= n+1; i++ {
				fmt.Fprintf(&b, "%d\t%d\t=SUM(A%d:B%d)\t=SUM(C$2:C%d)\t=SUM(A$2:D%d)\n", i, i%7, i, i, i, i)
			}
			run(b.String(), "write", file, "S!A1")
		}, func(file string, n int) (string, []string) {
			return "", []string{"lint", file}
		}},
		{"one cell of many", 5000, rows, func(file string, n int) (string, []string) {
			return "", []string{"set", file, "S!B9", "5"}
		}},
		{"rows deleted under a filter", 800, func(file string, n int) {
			run("State\tUnit\tCount\n"+strings.Repeat("Old\tB\t3\n", n/2)+strings.Repeat("New\tA\t6\n", n/2), "write", file, "S!A1")
			run("", "filter", file, "S", "State = New")
		}, func(file string, n int) (string, []string) {
			return "", []string{"rows", "delete", file, fmt.Sprintf("S!3:%d", n/8)}
		}},
	} {
		t.Run(c.name, func(t *testing.T) {
			took := func(n int) time.Duration {
				from, file := filepath.Join(dir, "from.xlsx"), filepath.Join(dir, "book.xlsx")
				os.Remove(from)
				c.make(from, n)
				data, err := os.ReadFile(from)
				if err != nil {
					t.Fatal(err)
				}
				least := time.Hour
				for range 2 { // what else goes on makes one longer, none shorter
					if err := os.WriteFile(file, data, 0o644); err != nil {
						t.Fatal(err)
					}
					input, args := c.do(file, n)
					// Leave collection for making the workbook out of the measurement.
					runtime.GC()
					before := used(t)
					run(input, args...)
					least = min(least, used(t)-before)
				}
				return least
			}
			// The original sort still reaches the split at 2,048 rows.
			n := testwork.Size(c.n, c.n/2)
			small, large := took(n), took(4*n)
			t.Logf("%v, and %v for four times as much", small, large)
			if large > 6*small {
				t.Errorf("four times as much takes %.1f times as long (%v, %v)", float64(large)/float64(small), small, large)
			}
		})
	}
}

// One batch is no dearer than its lines in two: rules after formulas and fmt once had every
// line of it write all rows, at three times the cost.
func TestBatchCostsItsParts(t *testing.T) {
	file := filepath.Join(t.TempDir(), "book.xlsx")
	var b strings.Builder
	b.WriteString("Code\tUnits\tKind\n")
	for i := range 5000 {
		fmt.Fprintf(&b, "C%d\t%d\tR%d\n", i*7919%1500, i%500, i%32)
	}
	do := func(lines string) {
		if out, code := runCLI(lines, "do", file); code != 0 {
			t.Fatalf("exit %d\n%.600s", code, out)
		}
	}
	first := "set S!D2:D5001 '=COUNTIF($A$2:$A$5001,A{r})'\nfmt\n"
	var rules strings.Builder
	for _, c := range "ABCD" {
		fmt.Fprintf(&rules, "cond S!%c2:%c5001 '> 490' color=red\nvalidate S!%c2:%c5001 whole '>=' 0\n", c, c, c, c)
	}
	took := func(batches ...string) time.Duration {
		least := time.Hour
		for range 2 {
			os.Remove(file)
			if out, code := runCLI(b.String(), "write", file, "S!A1"); code != 0 {
				t.Fatalf("exit %d\n%.600s", code, out)
			}
			before := used(t)
			for _, lines := range batches {
				do(lines)
			}
			least = min(least, used(t)-before)
		}
		return least
	}
	two, one := took(first, rules.String()), took(first+rules.String())
	t.Logf("%v in two, %v in one", two, one)
	if one > two*3/2 {
		t.Errorf("one batch takes %v, its lines in two %v", one, two)
	}
}
