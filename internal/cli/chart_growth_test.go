//go:build unix

package cli

import (
	"fmt"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"
)

// Each chart used to have every earlier one read, drawn and saved again.
// Leave the placement to the command too: it must not start the search
// for a free place at the top of the sheet every time.
func TestGrowthOfChartAdds(t *testing.T) {
	took := func(n int, many bool) time.Duration {
		file := filepath.Join(t.TempDir(), "book.xlsx")
		var script strings.Builder
		if many {
			f := excelize.NewFile()
			defer f.Close()
			for i := range n {
				sheet := fmt.Sprintf("Towns%d", i)
				if _, err := f.NewSheet(sheet); err != nil {
					t.Fatal(err)
				}
				for j, row := range [][]any{{"Town", "Units"}, {"Hill", 4}, {"Lake", 7}} {
					if err := f.SetSheetRow(sheet, fmt.Sprintf("A%d", j+1), &row); err != nil {
						t.Fatal(err)
					}
				}
				fmt.Fprintf(&script, "chart add %s\n", sheet)
			}
			if err := f.SaveAs(file); err != nil {
				t.Fatal(err)
			}
		} else {
			if out, code := runCLI("Town\tUnits\nHill\t4\nLake\t7\n", "write", file, "Data!A1"); code != 0 {
				t.Fatal(out)
			}
			script.WriteString(strings.Repeat("chart add Data\n", n))
		}
		before := used(t)
		out, code := runCLI(script.String(), "do", file)
		elapsed := used(t) - before
		if code != 0 || strings.Count(out, "added column chart") != n {
			t.Fatalf("adding %d charts: %.600s", n, out)
		}
		return elapsed
	}
	for _, many := range []bool{false, true} {
		small, large := took(10, many), took(40, many)
		t.Logf("separate sheets %t: %v, and %v for four times as many charts", many, small, large)
		if large > 6*small {
			t.Errorf("four times as many charts takes %.1f times as long", float64(large)/float64(small))
		}
	}
}
