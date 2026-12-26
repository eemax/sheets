//go:build unix

package cli

import (
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"strings"
	"syscall"
	"testing"
	"time"
)

// TestGrowthOfCommands has commands take on four times as much, where what they do to one row,
// column or line once went over all the others: the processor's time grows by about four, and
// by sixteen where that comes back. (What calculating costs a row is TestGrowth's, in the
// engine.) TestLinesOfABatch holds that a line of a batch costs what
// it costs alone. A new command that goes over many of a kind is added here.
func TestGrowthOfCommands(t *testing.T) {
	spent := func() time.Duration {
		var u syscall.Rusage
		if err := syscall.Getrusage(syscall.RUSAGE_SELF, &u); err != nil {
			t.Fatal(err)
		}
		return time.Duration(u.Utime.Nano())
	}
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
		{"fmt many columns", 800, func(file string, n int) {
			head, row := make([]string, n), make([]string, n)
			for i := range head {
				head[i], row[i] = fmt.Sprintf("Column %d", i), fmt.Sprint(i)
			}
			run(strings.Join(head, "\t")+"\n"+strings.Repeat(strings.Join(row, "\t")+"\n", 3), "write", file, "S!A1")
		}, func(file string, n int) (string, []string) {
			return "", []string{"fmt", file}
		}},
		{"one cell of many", 5000, rows, func(file string, n int) (string, []string) {
			return "", []string{"set", file, "S!B9", "5"}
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
					before := spent()
					run(input, args...)
					least = min(least, spent()-before)
				}
				return least
			}
			small, large := took(c.n), took(4*c.n)
			t.Logf("%v, and %v for four times as much", small, large)
			if large > 6*small {
				t.Errorf("four times as much takes %.1f times as long (%v, %v)", float64(large)/float64(small), small, large)
			}
		})
	}
}
