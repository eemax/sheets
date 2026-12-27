//go:build unix

package cli

import (
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/testwork"
)

func TestGrowthOfCSVImports(t *testing.T) {
	dir := t.TempDir()
	csv := filepath.Join(dir, "rows.csv")
	for _, op := range []string{"convert", "copy"} {
		t.Run(op, func(t *testing.T) {
			took := func(n int) time.Duration {
				var data strings.Builder
				data.WriteString("id,qty,name\n")
				for i := range n {
					fmt.Fprintf(&data, "%d,%d,item %d\n", i, i%7, i)
				}
				// Make the check for formulas run too.
				data.WriteString("1,2,=A2+B2\n")
				if err := os.WriteFile(csv, []byte(data.String()), 0600); err != nil {
					t.Fatal(err)
				}
				file := filepath.Join(t.TempDir(), "out.xlsx")
				args := []string{"convert", csv, file}
				if op == "copy" {
					if out, code := runCLI("", "set", file, "Cover!A1", "title"); code != 0 {
						t.Fatal(out)
					}
					args = []string{"sheet", "copy", file, "rows", "--from", csv}
				}
				start := used(t)
				if out, code := runCLI("", args...); code != 0 {
					t.Fatal(out)
				}
				return used(t) - start
			}
			n := testwork.Size(4000, 2000)
			small, large := took(n), took(4*n)
			t.Log(small, large)
			if large > 6*small {
				t.Errorf("four times as many rows took %.1f times the CPU", float64(large)/float64(small))
			}
		})
	}
}
