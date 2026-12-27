//go:build unix

package cli

import (
	"path/filepath"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
)

// On a new workbook the full editor used to search the row from the
// beginning for every cell, both before the write and on saving.
func TestGrowthOfWideWrites(t *testing.T) {
	took := func(cols int) time.Duration {
		file := filepath.Join(t.TempDir(), "book.xlsx")
		at := "Data!A1:" + grid.CellName(2, cols)
		before := used(t)
		out, code := runCLI("", "set", file, at, "7")
		elapsed := used(t) - before
		if code != 0 {
			t.Fatalf("%s: %s", at, out)
		}
		return elapsed
	}
	const n = 3000
	small, large := took(n), took(4*n)
	if large > 6*small { // a collection may have fallen in just one run
		small += took(n)
		large += took(4 * n)
	}
	t.Logf("%v, and %v for four times as many columns", small, large)
	if large > 6*small {
		t.Errorf("four times as many columns takes %.1f times as long", float64(large)/float64(small))
	}
}
