//go:build unix

package cli

import (
	"encoding/json"
	"fmt"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"
)

// Clearing C shortens every C:D rule and removes the rules on C alone.
// Include both distinct thresholds and a formula repeated down the sheet:
// grouping by what a rule says alone still leaves a long list of peers.
func TestGrowthOfRuleReport(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetCellValue("Sheet1", "A1", "Rules"); err != nil {
		t.Fatal(err)
	}
	buf, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	parts, order := partsOf(t, buf.Bytes())
	base := parts[invSheet]
	file := filepath.Join(t.TempDir(), "rules.xlsx")
	took := func(n int) time.Duration {
		var rules strings.Builder
		for i := range n {
			row := i + 2
			where, threshold := fmt.Sprintf("C%d:D%d", row, row), "0"
			switch i % 4 {
			case 0:
				where = fmt.Sprintf("C%d", row)
				threshold = fmt.Sprintf("A%d", row)
			case 1:
				threshold = fmt.Sprint(row)
			case 2:
				threshold = fmt.Sprintf("A%d", row)
			}
			fmt.Fprintf(&rules, `<conditionalFormatting sqref="%s"><cfRule type="cellIs" priority="%d" operator="greaterThan"><formula>%s</formula></cfRule></conditionalFormatting>`, where, i+1, threshold)
		}
		parts[invSheet] = strings.Replace(base, "</sheetData>", "</sheetData>"+rules.String(), 1)
		data := zipOf(t, parts, order)
		least := time.Hour
		for range 2 {
			writeText(t, file, string(data))
			runtime.GC()
			before := used(t)
			out, code := runCLI("", "--json", "cond", file, fmt.Sprintf("Sheet1!C2:C%d", n+1), "--clear")
			least = min(least, used(t)-before)
			var result struct{ Change changeReport }
			if err := json.Unmarshal([]byte(out), &result); code != 0 || err != nil {
				t.Fatalf("exit %d: %v: %.600s", code, err, out)
			}
			r := result.Change
			if r.FeaturesLost != n/4 || r.FeaturesChanged != n-n/4 || r.FeaturesUnchecked != "" {
				t.Fatalf("%d rules: %d lost, %d changed: %.800s", n, r.FeaturesLost, r.FeaturesChanged, out)
			}
			for i, lost := range r.FeaturesLostList {
				if lost.Where != fmt.Sprintf("Sheet1!C%d", 4*i+2) {
					t.Fatalf("wrong rule lost: %+v", lost)
				}
			}
		}
		return least
	}
	const n = 320
	small, large := took(n), took(4*n)
	t.Logf("%v and %v for four times as many rules", small, large)
	if large > 6*small {
		t.Errorf("four times as many rules took %.1f times as long", float64(large)/float64(small))
	}
}
