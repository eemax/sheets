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
	for _, c := range []struct {
		name, code string
		formulas   bool
	}{
		{"plain", "console.log(range.removeDuplicates([0],true).getRemoved())", false},
		{"formulas", "console.log(range.removeDuplicates([0],true).getRemoved())", true},
		{"bottom-up", `let n=0
			for(let r=range.getRowCount()-1;r>=1;r--) {
				if(range.getCell(r,1).getValue()%2) {
					range.getRow(r).delete("Up")
					n++
				}
			}
			console.log(n)`, true},
		{"computed", `let n=0
			for(let r=range.getRowCount()-1;r>=1;r--) {
				if(range.getCell(r,2).getValue()%4) {
					range.getRow(r).delete("Up")
					n++
				}
			}
			console.log(n)`, true},
	} {
		t.Run(c.name, func(t *testing.T) {
			growthOfDeletions(t, c.code, c.formulas)
			if c.formulas {
				t.Run("full", func(t *testing.T) {
					t.Setenv("SHEETS_STREAM", "never")
					growthOfDeletions(t, c.code, true)
				})
			}
		})
	}
}

func growthOfDeletions(t *testing.T, script string, formulas bool) {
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
			if formulas {
				fmt.Fprintf(&b, "k%d\t%d\t=B%d*2\n", i/2, i, i+2)
			} else {
				fmt.Fprintf(&b, "k%d\t%d\tdata\n", i/2, i)
			}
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
			out := run("", "script", file, "-e", "const range=workbook.getActiveWorksheet().getUsedRange(); "+script)
			best = min(best, used(t)-start)
			if !strings.Contains(out, fmt.Sprint(n/2)) {
				t.Fatal(out)
			}
		}
		out := run("", "read", file, fmt.Sprintf("Data!B%d", 1+n/2))
		if !strings.Contains(out, fmt.Sprint(n-2)) {
			t.Fatal(out)
		}
		if formulas {
			out = run("", "read", file, fmt.Sprintf("Data!C%d", 1+n/2))
			if !strings.Contains(out, fmt.Sprint((n-2)*2)) {
				t.Fatal(out)
			}
		}
		return best
	}
	n := 2000
	if formulas {
		n = 1000
	}
	small, large := took(n), took(4*n)
	t.Log(small, large)
	if large > 6*small {
		t.Errorf("four times as many rows took %.1f times as long", float64(large)/float64(small))
	}
}
