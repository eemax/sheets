package xlsx

import (
	"path/filepath"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// Cells without a look moved onto a styled column stay without one, past the
// sheet's last row too; the cells they left as well.
func TestMovePlainOntoStyledColumn(t *testing.T) {
	f := excelize.NewFile()
	id, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	if err != nil {
		t.Fatal(err)
	}
	if err := f.SetColStyle("Sheet1", "D", id); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellValue("Sheet1", "A1", 1); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "move.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	for _, c := range []struct{ from, to string }{{"B5:B6", "D5"}, {"D5:D6", "B5"}} {
		ed, err := OpenEditor(path, false)
		if err != nil {
			t.Fatal(err)
		}
		src, _ := grid.ParseRange(c.from)
		at, _ := grid.ParseRange(c.to)
		if _, err := ed.MoveRange("Sheet1", src, "Sheet1", at); err != nil {
			t.Fatal(err)
		}
		for _, cell := range []string{"D5", "D6"} {
			if got, _ := ed.f.GetCellStyle("Sheet1", cell); !ed.xfsNow().isPlain(got) {
				t.Errorf("%s to %s: %s has a look", c.from, c.to, cell)
			}
		}
		if got, _ := ed.f.GetCellStyle("Sheet1", "D7"); ed.xfsNow().isPlain(got) {
			t.Errorf("%s to %s: D7 lost its look", c.from, c.to)
		}
	}
}

func TestTextThatReadsAsAnEscape(t *testing.T) {
	for _, s := range []string{"_x0041_", "_x005F_x0041_", "_x0041_x0042_", "_x_x0041_", "a_b", "_x00_"} {
		if got := grid.UnescapedText(grid.EscapedText(s)); got != s {
			t.Errorf("%q reads back as %q", s, got)
		}
		if got := grid.UnescapedText(encodeColumnName(s)); got != s {
			t.Errorf("column %q reads back as %q", s, got)
		}
	}
	if got := grid.UnescapedText(encodeColumnName("a\nb\tc")); got != "a\nb\tc" {
		t.Errorf("%q", got)
	}
}
