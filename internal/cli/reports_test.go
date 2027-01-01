package cli

import (
	"github.com/xuri/excelize/v2"
	"strings"
	"testing"
)

func TestMovingSparklineReport(t *testing.T) {
	for _, cmd := range [][]string{{"sort", "Data!A1:E4", "W:desc"}, {"move", "Data!A2:E3", "Data!A3"}} {
		file := followBook(t, func(f *excelize.File) error {
			return f.AddSparkline("Data", &excelize.SparklineOptions{Location: []string{"E2", "E3"}, Range: []string{"Data!B2:D2", "Data!B3:D3"}})
		})
		out, code := runCLI("", cmd[0], file, cmd[1], cmd[2])
		if code != 0 || strings.Contains(out, "sparkline") {
			t.Errorf("%s: %s", cmd[0], out)
		}
	}
}

func TestBriefUnmergedText(t *testing.T) {
	cells := make([]string, 20000)
	for i := range cells {
		cells[i] = "A1:B1"
	}
	if got := unmergedText(cells); len(got) > 150 || !strings.Contains(got, "20000") || !strings.Contains(got, "19996 more") {
		t.Errorf("%.150s", got)
	}
}
