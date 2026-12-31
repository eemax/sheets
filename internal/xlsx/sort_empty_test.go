package xlsx

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// Desktop Excel, sorting A1:B3 with headers and then A1:C3 back again.
// The blank cells in C keep their formats in the first sort and exchange
// them in the second. The selected columns decide, even past the last value.
func TestSortEmptyBeside(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	for i, row := range [][]any{{"Key", "Qty"}, {"z", 2}, {"a", 1}} {
		must(t, f.SetSheetRow("Sheet1", grid.CellName(i+1, 1), &row))
	}
	for i, code := range []string{"0.0000", "0.0"} {
		id, err := f.NewStyle(&excelize.Style{CustomNumFmt: &code})
		must(t, err)
		at := grid.CellName(i+2, 3)
		must(t, f.SetCellStyle("Sheet1", at, at, id))
	}
	for _, table := range []bool{false, true} {
		if table {
			must(t, f.AddTable("Sheet1", &excelize.Table{Range: "A1:B3", Name: "Orders"}))
		}
		buf, err := f.WriteToBuffer()
		must(t, err)
		for _, cols := range []int{2, 3} {
			if cols == 3 && table {
				continue
			}
			full, stream, _ := sortedBy(t, buf.Bytes(), "Sheet1", grid.Range{R1: 2, R2: 3, C1: 1, C2: cols}, []SortKey{{Col: 1}})
			for _, file := range []string{full, stream} {
				g, err := excelize.OpenFile(file)
				must(t, err)
				val, err := g.GetCellValue("Sheet1", "A2")
				must(t, err)
				id, err := g.GetCellStyle("Sheet1", "C2")
				must(t, err)
				st, err := g.GetStyle(id)
				must(t, err)
				if val != "a" || st.CustomNumFmt == nil || *st.CustomNumFmt != map[int]string{2: "0.0000", 3: "0.0"}[cols] {
					t.Errorf("%s, table %v, %d columns: A2=%q, C2 style %d", file, table, cols, val, id)
				}
				must(t, g.Close())
			}
		}
	}
}
