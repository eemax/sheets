package xlsx

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// TestNothingBeside: rows of a table are deleted as rows of the sheet only
// where nothing at all stands outside its columns.
func TestNothingBeside(t *testing.T) {
	all := grid.Range{R1: 1, C1: 1, R2: 4, C2: 2}
	for _, tc := range []struct {
		name string
		edit func(f *excelize.File) error
		want bool
	}{
		{"a table alone", func(f *excelize.File) error { return f.SetCellValue("D", "A9", "below") }, true},
		{"a rule and a merge in its columns", func(f *excelize.File) error {
			if err := f.MergeCell("D", "A9", "B9"); err != nil {
				return err
			}
			return f.SetConditionalFormat("D", "A2:B4", []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: "$B2>2"}})
		}, true},
		{"a name in its columns", func(f *excelize.File) error {
			return f.SetDefinedName(&excelize.DefinedName{Name: "Qty", RefersTo: "D!$B$2:$B$4"})
		}, true},
		{"a cell", func(f *excelize.File) error { return f.SetCellValue("D", "D3", 1) }, false},
		{"a look", func(f *excelize.File) error {
			id, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
			if err != nil {
				return err
			}
			return f.SetCellStyle("D", "D3", "D3", id)
		}, false},
		{"a rule", func(f *excelize.File) error {
			return f.SetConditionalFormat("D", "A2:E4", []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: "$B2>2"}})
		}, false},
		{"a dropdown", func(f *excelize.File) error {
			dv := excelize.NewDataValidation(true)
			dv.SetSqref("E2:E4")
			if err := dv.SetDropList([]string{"x"}); err != nil {
				return err
			}
			return f.AddDataValidation("D", dv)
		}, false},
		{"a link", func(f *excelize.File) error { return f.SetCellHyperLink("D", "E2", "D!A1", "Location") }, false},
		{"a note", func(f *excelize.File) error { return f.AddComment("D", excelize.Comment{Cell: "E2", Text: "x"}) }, false},
		{"a chart", func(f *excelize.File) error {
			return f.AddChart("D", "E2", &excelize.Chart{Type: excelize.Col, Series: []excelize.ChartSeries{{Values: "D!$B$2:$B$4"}}})
		}, false},
		{"a height", func(f *excelize.File) error { return f.SetRowHeight("D", 3, 40) }, false},
		{"a page break", func(f *excelize.File) error { return f.InsertPageBreak("D", "A3") }, false},
		{"a print area", func(f *excelize.File) error {
			return f.SetDefinedName(&excelize.DefinedName{Name: "_xlnm.Print_Area", RefersTo: "D!$A$1:$H$40", Scope: "D"})
		}, false},
	} {
		f := excelize.NewFile()
		must := func(err error) {
			if err != nil {
				t.Fatalf("%s: %v", tc.name, err)
			}
		}
		must(f.SetSheetName("Sheet1", "D"))
		for r, row := range [][]any{{"Item", "Qty"}, {"a", 1}, {"b", 2}, {"c", 3}} {
			must(f.SetSheetRow("D", grid.CellName(r+1, 1), &row))
		}
		must(f.AddTable("D", &excelize.Table{Range: "A1:B4", Name: "T"}))
		must(tc.edit(f))
		buf, err := f.WriteToBuffer()
		must(err)
		s, err := openStream("t.xlsx", buf.Bytes())
		must(err)
		if got := s.nothingBeside("D", all); got != tc.want {
			t.Errorf("%s: nothing beside the table: %v, want %v", tc.name, got, tc.want)
		}
	}
}
