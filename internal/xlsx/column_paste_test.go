package xlsx

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// Without a style record the only source of the look is the column itself.
// Take all of the defaults before changing any, even on overlapping cuts.
func TestColumnPasteDefaults(t *testing.T) {
	const sheet = "Sheet1"
	file := filepath.Join(t.TempDir(), "paste.xlsx")
	f := excelize.NewFile()
	bold, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	must(t, err)
	italic, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Italic: true}})
	must(t, err)
	must(t, f.SetColStyle(sheet, "B", bold))
	must(t, f.SetColStyle(sheet, "C", italic))
	must(t, f.SetColStyle(sheet, "D:F", bold))
	must(t, f.SetColWidth(sheet, "B", "C", 21))
	must(t, f.SetColWidth(sheet, "D", "F", 17))
	must(t, f.SetCellValue(sheet, "A4000", 1))
	must(t, f.SetCellValue(sheet, "C2", 2))
	must(t, f.SetCellStyle(sheet, "B3", "B3", italic))
	must(t, f.SaveAs(file))
	must(t, f.Close())
	change(t, file, func(e *Editor) {
		_, err := e.MoveRange(sheet, rng("B:C"), sheet, rng("C:D"))
		must(t, err)
	})
	change(t, file, func(e *Editor) {
		_, err := e.CopyRange(sheet, rng("B:B"), sheet, rng("E1"), CopyOptions{Formats: true})
		must(t, err)
	})
	change(t, file, func(e *Editor) {
		_, err := e.CopyRange(sheet, rng("D:D"), sheet, rng("F:F"), CopyOptions{Values: true})
		must(t, err)
	})
	if xml := sheetXML(t, file, dataPart); strings.Count(xml, "<c ") > 6 {
		t.Fatalf("a paste filled gaps with cells: %d bytes of XML", len(xml))
	}
	g, err := excelize.OpenFile(file)
	must(t, err)
	defer g.Close()
	for col, want := range map[string]int{"B": 0, "C": bold, "D": italic, "E": 0, "F": bold} {
		if id, err := g.GetColStyle(sheet, col); err != nil || id != want {
			t.Errorf("column %s: style %d, want %d (%v)", col, id, want, err)
		}
	}
	for cell, want := range map[string]int{"B3": 0, "C2": bold, "C3": italic, "D2": italic} {
		if id, err := g.GetCellStyle(sheet, cell); err != nil || id != want {
			t.Errorf("%s: style %d, want %d (%v)", cell, id, want, err)
		}
	}
	for col, want := range map[string]float64{"B": 21, "C": 21, "D": 17, "E": 17, "F": 17} {
		if w, err := g.GetColWidth(sheet, col); err != nil || w != want {
			t.Errorf("column %s: width %g, want %g (%v)", col, w, want, err)
		}
	}
}
