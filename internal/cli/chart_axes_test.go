package cli

import (
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// A chart with a second axis drawn anew in the house style has one: figures a
// thousand times smaller than the others would lie flat on it, and are refused.
func TestHouseOfTwoAxes(t *testing.T) {
	for _, c := range []struct {
		name    string
		second  []int
		refused bool
	}{
		{"far apart", []int{4, 5, 3}, true},
		{"alike", []int{3900, 5200, 3100}, false},
	} {
		t.Run(c.name, func(t *testing.T) {
			f := excelize.NewFile()
			for i, row := range [][]any{{"Month", "Revenue", "Orders"}, {"Jan", 4000, c.second[0]}, {"Feb", 5000, c.second[1]}, {"Mar", 3000, c.second[2]}} {
				at, _ := excelize.CoordinatesToCellName(1, i+1)
				f.SetSheetRow("Sheet1", at, &row)
			}
			series := func(col string) []excelize.ChartSeries {
				return []excelize.ChartSeries{{Name: "Sheet1!$" + col + "$1", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$" + col + "$2:$" + col + "$4"}}
			}
			if err := f.AddChart("Sheet1", "E2", &excelize.Chart{Type: excelize.Col, Series: series("B")},
				&excelize.Chart{Type: excelize.Line, Series: series("C"), YAxis: excelize.ChartAxis{Secondary: true}}); err != nil {
				t.Fatal(err)
			}
			path := filepath.Join(t.TempDir(), "a.xlsx")
			if err := f.SaveAs(path); err != nil {
				t.Fatal(err)
			}
			before, _ := os.ReadFile(path)
			cmd := exec.Command(os.Args[0], "chart", "set", path, "Sheet1!E2", "--house", "--type", "line")
			cmd.Env = append(os.Environ(), "SHEETS_TEST_MAIN=1", "SHEETS_UNDO=off")
			out, err := cmd.CombinedOutput()
			after, _ := os.ReadFile(path)
			if refused := err != nil; refused != c.refused || refused && (string(before) != string(after) || !strings.Contains(string(out), "Orders")) {
				t.Errorf("refused is %v: %s", refused, out)
			}
			t.Logf("%s", out)
		})
	}
}
