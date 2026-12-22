package xlsx

import (
	"path/filepath"
	"testing"

	"github.com/xuri/excelize/v2"
)

// A column with a look of its own right of the table, over rows that hold
// nothing there: the cells shifted leave no gap in a row, where excelize
// would then take one cell for another.
func TestAddTableColumnBesideStyledColumn(t *testing.T) {
	f := excelize.NewFile()
	// First, for excelize gives rows there a cell in the column.
	id, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	if err != nil {
		t.Fatal(err)
	}
	if err := f.SetColStyle("Sheet1", "D", id); err != nil {
		t.Fatal(err)
	}
	for i, row := range [][]any{{"Item", "Qty"}, {"a", 1}, {"b", 2}} {
		if err := f.SetSheetRow("Sheet1", "A"+string(rune('1'+i)), &row); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.AddTable("Sheet1", &excelize.Table{Range: "A1:B3", Name: "T"}); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "gap.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	ed, err := OpenEditor(path, false)
	if err != nil {
		t.Fatal(err)
	}
	if _, err := ed.AddTableColumn("T", "Net", "", "=[@Qty]*2"); err != nil {
		t.Fatal(err)
	}
	for _, cell := range []string{"C2", "C3"} {
		if got, _ := ed.f.GetCellFormula("Sheet1", cell); got != "T[[#This Row],[Qty]]*2" {
			t.Errorf("%s holds %q", cell, got)
		}
	}
}
