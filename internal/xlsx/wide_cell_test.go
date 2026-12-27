package xlsx

import (
	"testing"

	"github.com/xuri/excelize/v2"
)

// A row may grow, lose formulas and gain merges between questions.
func TestWideCellReads(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	x := plainFile(f)
	const sheet = "Sheet1"
	raw := excelize.Options{RawCellValue: true}
	check := func(cells ...string) {
		t.Helper()
		for _, cell := range cells {
			got, err := x.GetCellValue(sheet, cell, raw)
			must(t, err)
			want, err := f.GetCellValue(sheet, cell, raw)
			must(t, err)
			if got != want {
				t.Errorf("%s: got value %q, want %q", cell, got, want)
			}
			got, err = x.GetCellFormula(sheet, cell)
			must(t, err)
			want, err = f.GetCellFormula(sheet, cell)
			must(t, err)
			if got != want {
				t.Errorf("%s: got formula %q, want %q", cell, got, want)
			}
		}
	}
	must(t, f.SetCellInt(sheet, "IV1", 72))
	check("IV1", "IW1", "XFD1")
	must(t, f.SetCellStr(sheet, "IW1", "Blue"))
	must(t, f.SetCellBool(sheet, "IX1", true))
	must(t, f.SetCellFormula(sheet, "IZ1", "IV1+1"))
	must(t, f.SetCellFormula(sheet, "XFD1", "IZ1+1"))
	check("IV1", "IW1", "IX1", "IY1", "IZ1", "XFD1")
	must(t, f.SetCellInt(sheet, "IZ1", 9))
	check("IZ1")
	must(t, f.MergeCell(sheet, "IZ1", "JB1"))
	check("IZ1", "JA1", "JB1")
}
