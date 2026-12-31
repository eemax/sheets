package xlsx

import (
	"github.com/xuri/excelize/v2"
	"path/filepath"
	"testing"
)

func TestColumnStyleKeepsColumnsVisible(t *testing.T) {
	for _, width := range []float64{0, 18.25} {
		file := filepath.Join(t.TempDir(), "width.xlsx")
		f := excelize.NewFile()
		if width > 0 {
			must(t, f.SetSheetProps("Sheet1", &excelize.SheetPropsOptions{DefaultColWidth: &width}))
		}
		must(t, f.SetCellInt("Sheet1", "A1", 1))
		must(t, f.SaveAs(file))
		must(t, f.Close())
		change(t, file, func(e *Editor) { _, err := e.Style("Sheet1", rng("A:H"), look(t, "bold")); must(t, err) })
		got, err := excelize.OpenFile(file)
		must(t, err)
		want := width
		if want == 0 {
			want = 8.83203125
		}
		for _, col := range []string{"A", "H"} {
			if w, err := got.GetColWidth("Sheet1", col); err != nil || w != want {
				t.Errorf("%s width %g, want %g (%v)", col, w, want, err)
			}
		}
		must(t, got.Close())
	}
}
