package xlsx

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// A far value must not turn a column look into a rectangle of cells, even
// with a number format that measures how wide each column should be.
func TestColumnLooksSparse(t *testing.T) {
	const sheet = "Sheet1"
	file := filepath.Join(t.TempDir(), "columns.xlsx")
	f := excelize.NewFile()
	italic, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Italic: true}})
	must(t, err)
	must(t, f.SetColStyle(sheet, "F:J", italic))
	must(t, f.SetColWidth(sheet, "F", "J", 23))
	must(t, f.SetColVisible(sheet, "G", false))
	must(t, f.SetCellValue(sheet, "A1", 3))
	must(t, f.SetCellValue(sheet, "H30000", 42))
	must(t, f.SetCellStyle(sheet, "D7", "D7", italic))
	must(t, f.SaveAs(file))
	must(t, f.Close())

	sparse := func() *Sight {
		t.Helper()
		text := sheetXML(t, file, dataPart)
		if n := strings.Count(text, "<c "); n > 3 || strings.Count(text, "<row ") > 3 || len(text) > 4096 {
			t.Fatalf("a look wrote %d cells, %d bytes of XML", n, len(text))
		}
		data, err := os.ReadFile(file)
		must(t, err)
		s, err := Sights(data)
		must(t, err)
		return s
	}
	change(t, file, func(e *Editor) {
		_, err := e.Style(sheet, rng("A:H"), look(t, "bold format=percent"))
		must(t, err)
	})
	s := sparse()
	for _, cell := range []string{"A1", "B145", "D7", "G2", "H30000", "H1048576", "J3"} {
		row, col, _ := grid.ParseCell(cell)
		l := s.LookAt(sheet, row, col)
		if l.Bold != (col <= 8) || l.Italic != (cell == "D7" || col >= 6) || (l.NumberFormat == "0%") != (col <= 8) {
			t.Errorf("%s: %+v", cell, l)
		}
	}
	change(t, file, func(e *Editor) {
		_, err := e.ClearRange(sheet, rng("C:G"), ClearWhat{Formats: true})
		must(t, err)
	})
	s = sparse()
	for _, cell := range []string{"A1", "B1048576", "D7", "G30000", "H30000", "H1048576", "J3"} {
		row, col, _ := grid.ParseCell(cell)
		l := s.LookAt(sheet, row, col)
		if l.Bold != (col < 3 || col == 8) || l.Italic != (col >= 8) {
			t.Errorf("after clearing C:G, %s: %+v", cell, l)
		}
	}
	g, err := excelize.OpenFile(file)
	must(t, err)
	defer g.Close()
	if visible, _ := g.GetColVisible(sheet, "G"); visible {
		t.Error("G lost its visibility setting")
	}
	for _, col := range []string{"F", "G", "H", "I", "J"} {
		if w, _ := g.GetColWidth(sheet, col); w != 23 {
			t.Errorf("%s: width %g, want 23", col, w)
		}
	}
	change(t, file, func(e *Editor) {
		_, err := e.ClearRange(sheet, rng("A:Z"), ClearWhat{Formats: true})
		must(t, err)
		if recs := e.Records(); len(recs) != 0 {
			t.Errorf("column look left behind: %v", recs)
		}
	})
	s = sparse()
	for _, row := range []int{1, 30000, grid.MaxRows} {
		for col := 1; col <= 10; col++ {
			if id := s.Styles(sheet).At(row, col); id != 0 {
				t.Errorf("%s: style %d left", grid.CellName(row, col), id)
			}
		}
	}
	if got := read(t, file).Sheet(sheet).Get(30000, 8); got.Num != 42 {
		t.Errorf("lost the far value: %+v", got)
	}
}

func TestColumnLooksAcrossRow(t *testing.T) {
	file := filepath.Join(t.TempDir(), "row.xlsx")
	f := excelize.NewFile()
	row, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Italic: true}})
	must(t, err)
	must(t, f.SetRowStyle("Sheet1", 9, 9, row))
	must(t, f.SetCellValue("Sheet1", "A1", 1))
	must(t, f.SaveAs(file))
	must(t, f.Close())
	change(t, file, func(e *Editor) {
		_, err := e.Style("Sheet1", rng("B:E"), look(t, "bold"))
		must(t, err)
	})
	change(t, file, func(e *Editor) {
		_, err := e.ClearRange("Sheet1", rng("C:D"), ClearWhat{Formats: true})
		must(t, err)
	})
	for _, c := range []string{"A9", "B9", "C9", "D9", "E9", "F9"} {
		st := cellLook(t, file, "Sheet1", c)
		if (st.Font != nil && st.Font.Italic) != (c != "C9" && c != "D9") || (st.Font != nil && st.Font.Bold) != (c == "B9" || c == "E9") {
			t.Errorf("%s: %+v", c, st.Font)
		}
	}
	change(t, file, func(e *Editor) {
		_, err := e.Style("Sheet1", rng("A:XFD"), look(t, "bold"))
		must(t, err)
	})
	if xml := sheetXML(t, file, dataPart); len(xml) > 4096 || !cellLook(t, file, "Sheet1", "N9").Font.Italic {
		t.Error("a whole-sheet look expanded or replaced the row's look")
	}
	change(t, file, func(e *Editor) {
		_, err := e.ClearRange("Sheet1", rng("A:XFD"), ClearWhat{Formats: true})
		must(t, err)
	})
	if xml := sheetXML(t, file, dataPart); len(xml) > 4096 || strings.Contains(xml, "customFormat=") {
		t.Error("clearing the whole sheet expanded or kept the row's look")
	}
}

// A held version must know the defaults even before its file is requested,
// and a later version clearing a column must not change the earlier one.
func TestColumnLooksHeld(t *testing.T) {
	f := excelize.NewFile()
	must(t, f.SetCellValue("Sheet1", "B5", 2))
	buf, err := f.WriteToBuffer()
	must(t, err)
	must(t, f.Close())
	const at = "/held/columns.xlsx"
	b := Hold(at, NewState(buf.Bytes()))
	defer b.End()
	by := b.Thinly(nil)
	b.AsBatch()
	edit := func(clear bool) *State {
		t.Helper()
		a, err := OpenState(at, b.State())
		must(t, err)
		defer a.Close()
		if clear {
			_, err = a.ClearRange("Sheet1", rng("B:C"), ClearWhat{Formats: true})
		} else {
			_, err = a.Style("Sheet1", rng("A:XFD"), look(t, "bold"))
		}
		must(t, err)
		must(t, a.Save(false))
		if by.Why() != "" || by.Kept() != "" {
			t.Fatalf("needed the whole file: %s%s", by.Why(), by.Kept())
		}
		return b.State()
	}
	styled := edit(false)
	cleared := edit(true)
	for i, version := range []*State{styled, cleared} {
		s, err := version.Sight()
		must(t, err)
		for _, cell := range []string{"B5", "C30000", "XFD1048576"} {
			row, col, _ := grid.ParseCell(cell)
			if s.LookAt("Sheet1", row, col).Bold != (i == 0 || col == grid.MaxCols) {
				t.Errorf("version %d: %s has the wrong look", i, cell)
			}
		}
	}
}
