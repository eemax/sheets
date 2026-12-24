package xlsx

import (
	"testing"

	"github.com/xuri/excelize/v2"
)

// What a cell shows is asked for and changes nothing: excelize alone writes a number back
// with 15 digits.
func TestShownKeeps(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	id, err := f.NewStyle(&excelize.Style{NumFmt: 2})
	if err != nil {
		t.Fatal(err)
	}
	const long = "0.6041666666666666"
	for _, cell := range []string{"A1", "C3", "D4"} {
		if err := f.SetCellDefault("Sheet1", cell, long); err != nil {
			t.Fatal(err)
		}
		if err := f.SetCellStyle("Sheet1", cell, cell, id); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.MergeCell("Sheet1", "D4", "E5"); err != nil {
		t.Fatal(err)
	}
	x := plainFile(f)
	for _, cell := range []string{"A1", "C3", "E5"} {
		if got, err := x.GetCellValue("Sheet1", cell); err != nil || got != "0.60" {
			t.Errorf("%s shows %q, %v", cell, got, err)
		}
		if got, _ := f.GetCellValue("Sheet1", cell, excelize.Options{RawCellValue: true}); got != long {
			t.Errorf("%s holds %s now", cell, got)
		}
	}
}
