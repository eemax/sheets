package render

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

func TestOmittedWithinView(t *testing.T) {
	file := filepath.Join(t.TempDir(), "words.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetCellRichText("Sheet1", "B2", []excelize.RichTextRun{{Text: "normal "}, {Text: "bold", Font: &excelize.Font{Bold: true}}}); err != nil {
		t.Fatal(err)
	}
	if err := f.AddSparkline("Sheet1", &excelize.SparklineOptions{Location: []string{"C2"}, Range: []string{"Sheet1!A3:A8"}}); err != nil {
		t.Fatal(err)
	}
	if err := f.SaveAs(file); err != nil {
		t.Fatal(err)
	}
	for _, area := range []string{"A1:A3", "A1:C3", "B2", "C2"} {
		rg, _ := grid.ParseRange(area)
		for _, mode := range []opening{openAll, openPart} {
			sh, err := load(file, Options{Range: &rg, open: mode})
			if err != nil {
				t.Fatal(err)
			}
			list := strings.Join(sh.missing, " ")
			if strings.Contains(list, "sparklines") != rg.Contains(2, 3) || strings.Contains(list, "formatting within") != rg.Contains(2, 2) {
				t.Errorf("%s: %s", area, list)
			}
		}
	}
}
