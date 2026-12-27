//go:build unix

package cli

import (
	"path/filepath"
	"strings"
	"testing"
	"time"
)

// Each chart used to have every earlier one read, drawn and saved again.
// Leave the placement to the command too: it must not start the search
// for a free place at the top of the sheet every time.
func TestGrowthOfChartAdds(t *testing.T) {
	took := func(n int) time.Duration {
		file := filepath.Join(t.TempDir(), "book.xlsx")
		if out, code := runCLI("Town\tUnits\nHill\t4\nLake\t7\n", "write", file, "Data!A1"); code != 0 {
			t.Fatal(out)
		}
		script := strings.Repeat("chart add Data\n", n)
		before := used(t)
		out, code := runCLI(script, "do", file)
		elapsed := used(t) - before
		if code != 0 || strings.Count(out, "added column chart") != n {
			t.Fatalf("adding %d charts: %.600s", n, out)
		}
		return elapsed
	}
	small, large := took(10), took(40)
	t.Logf("%v, and %v for four times as many charts", small, large)
	if large > 6*small {
		t.Errorf("four times as many charts takes %.1f times as long", float64(large)/float64(small))
	}
}
