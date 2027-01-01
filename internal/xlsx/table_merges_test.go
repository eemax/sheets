package xlsx

import (
	"path/filepath"
	"slices"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

func TestTableTakesMergesTogether(t *testing.T) {
	file := filepath.Join(t.TempDir(), "book.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	for i, label := range []string{"Code", "Item", "Price", "Count"} {
		must(t, f.SetCellStr("Sheet1", grid.CellName(1, i+1), label))
	}
	for _, pair := range [][2]string{{"C3", "D3"}, {"E2", "F2"}, {"B2", "C2"}} {
		must(t, f.SetCellStr("Sheet1", pair[0], "keep"))
		must(t, f.MergeCell("Sheet1", pair[0], pair[1]))
	}
	must(t, f.SaveAs(file))
	edit(t, file, func(e *Editor) error {
		res, err := e.AddTable("Sheet1", rng("A1:B3"), TableOptions{})
		if err == nil && (res.Range != "Sheet1!A1:D3" || !slices.Equal(res.Unmerged, []string{"C3:D3", "B2:C2"})) {
			t.Errorf("table: %+v", res)
		}
		return err
	})
	wb := read(t, file)
	if got := wb.Sheet("Sheet1").Merges; !slices.Equal(got, []grid.Range{rng("E2:F2")}) {
		t.Errorf("merges left: %v", got)
	}
	expect(t, wb, "Sheet1", map[string]string{"B2": "keep", "C3": "keep", "E2": "keep"})
}
