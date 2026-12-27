package xlsx

import (
	"bytes"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// One run goes in one pass, whether it is shown or hidden. A run of
// both must still be refused: Excel leaves the hidden rows behind.
func TestDeleteFilteredRun(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	const sheet = "Sheet1"
	_, err := f.NewSheet("Other")
	must(t, err)
	must(t, f.SetCellFormula("Other", "A1", "Sheet1!E8"))
	must(t, f.SetCellValue("Other", "C4", "stays"))
	must(t, f.SetCellValue(sheet, "A1", "Color"))
	for row := 2; row <= 8; row++ {
		hide := row >= 4 && row <= 6
		must(t, f.SetCellValue(sheet, grid.CellName(row, 1), map[bool]string{true: "Red", false: "Blue"}[hide]))
		must(t, f.SetCellValue(sheet, grid.CellName(row, 5), row))
		must(t, f.SetRowVisible(sheet, row, !hide))
	}
	must(t, f.SetRowHeight(sheet, 8, 41))
	must(t, f.AutoFilter(sheet, "A1:E8", []excelize.AutoFilterOptions{{Column: "A", Expression: "x == Blue"}}))
	b, err := f.WriteToBuffer()
	must(t, err)
	for _, c := range []struct {
		from, to int
		hidden   []grid.Run
	}{
		{2, 3, []grid.Run{{From: 2, To: 4}}},
		{4, 5, []grid.Run{{From: 4, To: 4}}},
		{3, 4, nil},
	} {
		bothEditors(t, func(t *testing.T) {
			out := editedBy(t, b.Bytes(), func(e fixEditor) error {
				err := e.(rowEditor).DeleteRows(sheet, c.from, c.to)
				if a, ok := e.(*Auto); ok && !a.Streaming() {
					t.Fatal("a block under a filter did not stream")
				}
				if c.hidden == nil {
					if err == nil || !strings.Contains(err.Error(), "deleting only those shown") {
						t.Fatalf("mixed block: %v", err)
					}
					return nil
				}
				return err
			})
			if c.hidden == nil {
				return
			}
			wb, err := ReadBytes(out)
			must(t, err)
			sh := wb.Sheet(sheet)
			if !sh.Filtered() || sh.Filter.String() != "A1:E6" || !slices.Equal(sh.HiddenRows, c.hidden) || sh.Get(6, 5).Num != 8 {
				t.Errorf("from %d: filter %s, hidden %v, E6 %+v", c.from, sh.Filter, sh.HiddenRows, sh.Get(6, 5))
			}
			if other := wb.Sheet("Other"); other.Get(1, 1).Num != 8 || other.Get(4, 3).Text != "stays" {
				t.Errorf("other sheet: %+v, %+v", other.Get(1, 1), other.Get(4, 3))
			}
			saved, err := excelize.OpenReader(bytes.NewReader(out))
			must(t, err)
			defer saved.Close()
			if height, err := saved.GetRowHeight(sheet, 6); err != nil || height != 41 {
				t.Errorf("height of row 6 = %v, %v", height, err)
			}
		})
	}
}
