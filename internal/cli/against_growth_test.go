//go:build unix

package cli

import (
	"fmt"
	"path/filepath"
	"strings"
	"testing"
	"time"
)

// A lookup in every sorted row reads every other row. MATCH changes with
// its position, COUNTIF keeps its result. Both must be traced just once.
func TestGrowthOfCheckAgainstSort(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	took := func(n int) time.Duration {
		dir := t.TempDir()
		before := filepath.Join(dir, "before.xlsx")
		var b strings.Builder
		b.WriteString("Key\tUnits\tPosition\tCount\n")
		for i := range n {
			fmt.Fprintf(&b, "k%d\t%d\t=MATCH(A{r},A:A,0)\t=COUNTIF(B:B,B{r})\n", i, n-i)
		}
		if out, code := runCLI(b.String(), "write", before, "Data!A1"); code != 0 {
			t.Fatal(out)
		}
		after := edited(t, before, filepath.Join(dir, "after.xlsx"), []string{"sort", "Data", "Units"})
		best := time.Hour
		for range 2 {
			start := used(t)
			out, code := runCLI("", "check", after, "--against", before)
			best = min(best, used(t)-start)
			if code != 0 || !strings.Contains(out, fmt.Sprintf("0 inputs changed, 0 formulas changed, %d computed values moved", n)) ||
				!strings.Contains(out, fmt.Sprintf("0 unexplained, 0 features lost, 0 unknown, %d rows moved", n)) {
				t.Fatalf("exit %d: %.1500s", code, out)
			}
		}
		return best
	}
	if raceSlow > 1 {
		took(200)
		return
	}
	small, large := took(750), took(3000)
	t.Log(small, large)
	if large > 6*small {
		t.Errorf("four times as many rows took %.1f times as long", float64(large)/float64(small))
	}
}
