package xlsx

import (
	"path/filepath"
	"testing"

	"github.com/xuri/excelize/v2"
)

// A fill is handed to the full editor from the start only where that goes without the rows
// of the workbook: with them it costs half as much again as streaming.
func TestFullyWithoutRowsOnly(t *testing.T) {
	array := excelize.STCellFormulaTypeArray
	for name, c := range map[string]struct {
		put    func(f *excelize.File) error
		stream bool
	}{
		"plain": {func(f *excelize.File) error { return f.SetCellFormula("Sheet1", "D1", "") }, false},
		"an array formula": {func(f *excelize.File) error {
			return f.SetCellFormula("Sheet1", "D1", "SUM(A1:A9*B1:B9)", excelize.FormulaOpts{Ref: &[]string{"D1:D1"}[0], Type: &array})
		}, true},
		"a formula without a result": {func(f *excelize.File) error { return f.SetCellFormula("Sheet1", "D1", "SUM(A1:A9)") }, true},
	} {
		t.Run(name, func(t *testing.T) {
			f := excelize.NewFile()
			for row := 1; row <= 9; row++ {
				if err := f.SetSheetRow("Sheet1", "A"+string(rune('0'+row)), &[]any{row, row * 2, "x"}); err != nil {
					t.Fatal(err)
				}
			}
			if err := c.put(f); err != nil {
				t.Fatal(err)
			}
			at := filepath.Join(t.TempDir(), "b.xlsx")
			if err := f.SaveAs(at); err != nil {
				t.Fatal(err)
			}
			b, by, err := OnDisk(at, false, nil)
			if err != nil {
				t.Fatal(err)
			}
			defer b.End()
			a, err := OpenState(at, b.State())
			if err != nil {
				t.Fatal(err)
			}
			defer a.Close()
			if err := a.Fully(); err != nil {
				t.Fatal(err)
			}
			if a.Streaming() != c.stream {
				t.Errorf("it streams: %v (%s), want %v", a.Streaming(), by.Kept(), c.stream)
			}
			if why := by.Why(); why != "" {
				t.Errorf("the run is made again: %s", why)
			}
		})
	}
}
