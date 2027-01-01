package xlsx

import (
	"path/filepath"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestColumnStyleKeepsColumnsVisible(t *testing.T) {
	// The same columns made bold in desktop Excel, including the
	// ten-character default in workbooks saved on a Mac.
	for _, tc := range []struct {
		base        uint8
		width, want float64
	}{
		{0, 0, 8.83203125},
		{10, 0, 10.83203125},
		{6, 0, 6.83203125},
		{0, 18.25, 18.25},
		{10, 18.25, 18.25},
	} {
		file := filepath.Join(t.TempDir(), "width.xlsx")
		f := excelize.NewFile()
		if tc.base != 0 || tc.width != 0 {
			must(t, f.SetSheetProps("Sheet1", &excelize.SheetPropsOptions{BaseColWidth: &tc.base, DefaultColWidth: &tc.width}))
		}
		must(t, f.SetColWidth("Sheet1", "B", "C", 29.5))
		must(t, f.SetCellInt("Sheet1", "A1", 1))
		must(t, f.SaveAs(file))
		must(t, f.Close())
		change(t, file, func(e *Editor) { _, err := e.Style("Sheet1", rng("A:H"), look(t, "bold")); must(t, err) })
		got, err := excelize.OpenFile(file)
		must(t, err)
		for col, want := range map[string]float64{"A": tc.want, "B": 29.5, "C": 29.5, "H": tc.want} {
			if w, err := got.GetColWidth("Sheet1", col); err != nil || w != want {
				t.Errorf("base %d, default %g: %s width %g, want %g (%v)", tc.base, tc.width, col, w, want, err)
			}
		}
		must(t, got.Close())
	}
}
