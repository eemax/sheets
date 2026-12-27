//go:build unix

package cli

import (
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"
)

func TestGrowthOfRemovingDuplicates(t *testing.T) {
	t.Setenv("SHEETS_STREAM", "always")
	t.Setenv("SHEETS_UNDO", "off")
	file := filepath.Join(t.TempDir(), "pairs.xlsx")
	run := func(input string, args ...string) string {
		out, code := runCLI(input, args...)
		if code != 0 {
			t.Fatal(out)
		}
		return out
	}
	took := func(n int) time.Duration {
		var b strings.Builder
		b.WriteString("Key\tNumber\tNote\n")
		for i := range n {
			fmt.Fprintf(&b, "k%d\t%d\tdata\n", i/2, i)
		}
		run(b.String(), "write", file, "Data!A1")
		data, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		best := time.Hour
		for range 2 {
			if err := os.WriteFile(file, data, 0600); err != nil {
				t.Fatal(err)
			}
			start := used(t)
			out := run("", "script", file, "-e", `console.log(workbook.getActiveWorksheet().getUsedRange().removeDuplicates([0],true).getRemoved())`)
			best = min(best, used(t)-start)
			if !strings.Contains(out, fmt.Sprint(n/2)) {
				t.Fatal(out)
			}
		}
		out := run("", "read", file, fmt.Sprintf("Data!B%d", 1+n/2))
		if !strings.Contains(out, fmt.Sprint(n-2)) {
			t.Fatal(out)
		}
		return best
	}
	small, large := took(2000), took(8000)
	t.Log(small, large)
	if large > 6*small {
		t.Errorf("four times as many rows took %.1f times as long", float64(large)/float64(small))
	}
}
