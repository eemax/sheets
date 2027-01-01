package cli

import (
	"fmt"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
	"github.com/eemax/sheets/internal/xlsx"
)

// The time runs out on a column of growing ranges. Each command reopens the file:
// the next edit must not take another turn at those formulas without being asked.
func TestLeftOutOnDisk(t *testing.T) {
	for _, mode := range []string{"always", "never"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			file := filepath.Join(t.TempDir(), "book.xlsx")
			run := func(cmd string, args ...string) string {
				t.Helper()
				out, code := runCLI("", append([]string{cmd, file}, args...)...)
				if code != 0 {
					t.Fatalf("%s %v: %s", cmd, args, out)
				}
				return out
			}
			missing := func(want int, said string) {
				t.Helper()
				wb, err := xlsx.ReadBytes(mustRead(t, file))
				if err != nil {
					t.Fatal(err)
				}
				n := 0
				sh := wb.Sheet("D")
				sh.Each(sh.Used(), func(r, c int, v *grid.Cell) {
					if v.Formula != "" && v.Kind == grid.Empty {
						n++
					}
				})
				if n != want {
					t.Fatalf("missing %d, want %d: %s", n, want, said)
				}
				if want > 0 && (!strings.Contains(said, fmt.Sprintf("%d formula", want)) || !strings.Contains(said, "check --fix")) {
					t.Errorf("missing count and retry: %s", said)
				}
			}
			run("set", "D!A1:A10", "5")
			var first string
			work.In(work.New(time.Nanosecond), func() {
				first = run("set", "D!E1:E10", "=STDEV.P(A$1:A1)")
			})
			missing(10, first)
			// Another writer invalidates the stamp. Even if it leaves
			// the timeout note in place, this is a fresh calculation.
			original := file
			file = filepath.Join(t.TempDir(), "external.xlsx")
			rewriteSheet(t, original, file, func(b []byte) []byte { return append(b, '\n') })
			missing(0, run("set", "D!G1", "3"))
			file = original
			missing(10, run("set", "D!G1", "3"))
			missing(10, run("style", "D!G1", "bold"))
			// A changed input reaches only the last two ranges. A new formula
			// is calculated as usual, but cannot rely on a missing input.
			missing(8, run("set", "D!A9", "8", "D!G2", "=E9+2"))
			missing(9, run("set", "D!G3", "=E1+1"))
			missing(8, run("set", "D!E5", "4"))
			missing(0, run("check", "--fix"))
		})
	}
}
