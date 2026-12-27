package xlsx

import (
	"path/filepath"
	"testing"

	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// Excel reserves History when naming a sheet. A workbook that already
// has it, from another producer, can still be read and edited.
func TestExistingHistorySheet(t *testing.T) {
	file := filepath.Join(t.TempDir(), "old.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	must(t, f.SetSheetName("Sheet1", "History"))
	must(t, f.SetCellValue("History", "A1", "kept"))
	must(t, f.SaveAs(file))

	e, err := OpenEditor(file, false)
	must(t, err)
	defer e.Close()
	name, created, err := e.EnsureSheet("history")
	must(t, err)
	if created || name != "History" {
		t.Fatalf("got %q, created %v", name, created)
	}
	must(t, e.Set(name, 2, 1, input.Parse("added", false)))
	must(t, e.Save(false))
	wb, err := Read(file)
	must(t, err)
	if s := wb.Sheet(name); s == nil || s.Get(1, 1).Text != "kept" || s.Get(2, 1).Text != "added" {
		t.Fatal("lost the sheet or one of its cells")
	}
}
