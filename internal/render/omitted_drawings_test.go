package render

import (
	"io"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// The last column of the report holds only sparklines. The text box
// and button lie entirely outside its cells.
func TestDefaultDrawingOmissions(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	for _, row := range []string{"A1", "A2"} {
		if err := f.SetSheetRow("Sheet1", row, &[]int{1, 2, 3}); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.AddSparkline("Sheet1", &excelize.SparklineOptions{
		Location: []string{"D1", "D2"}, Range: []string{"Sheet1!A1:C1", "Sheet1!A2:C2"},
	}); err != nil {
		t.Fatal(err)
	}
	if err := f.AddShape("Sheet1", &excelize.Shape{Cell: "F2", Type: "rect", Width: 110, Height: 50}); err != nil {
		t.Fatal(err)
	}
	if err := f.AddFormControl("Sheet1", excelize.FormControl{Cell: "H3", Type: excelize.FormControlButton, Text: "Save", Width: 80, Height: 40}); err != nil {
		t.Fatal(err)
	}
	if _, err := f.NewSheet("Other"); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellValue("Other", "A500", "another sheet"); err != nil {
		t.Fatal(err)
	}
	if _, err := f.NewSheet("Only"); err != nil {
		t.Fatal(err)
	}
	if err := f.AddSparkline("Only", &excelize.SparklineOptions{
		Location: []string{"B70"}, Range: []string{"Sheet1!A1:C1"},
	}); err != nil {
		t.Fatal(err)
	}
	file := filepath.Join(t.TempDir(), "report.xlsx")
	if err := f.SaveAs(file); err != nil {
		t.Fatal(err)
	}
	for _, draw := range []func(string, io.Writer, Options) (*Result, error){PNG, HTML} {
		for _, mode := range []opening{openAll, openPart} {
			result := func(opts Options) *Result {
				t.Helper()
				opts.open = mode
				got, err := draw(file, io.Discard, opts)
				if err != nil {
					t.Fatal(err)
				}
				return got
			}
			got := result(Options{})
			if got.Range != "A1:D2" || got.Of != "" {
				t.Errorf("default drawing: %+v", got)
			}
			for _, want := range []string{"sparklines in D1, D2", "text box", "at F2", "button at H3"} {
				if !strings.Contains(got.Missing, want) {
					t.Errorf("want %q in %q", want, got.Missing)
				}
			}
			if got := result(Options{MaxCols: 3}); got.Of != "A1:D2" || got.Range != "A1:C2" || !strings.Contains(got.Missing, "sparklines") {
				t.Errorf("limited drawing: %+v", got)
			}
			rg, _ := grid.ParseRange("A1:C2")
			if got := result(Options{Range: &rg}); got.Missing != "" || got.Range != "A1:C2" {
				t.Errorf("explicit range: %+v", got)
			}
			rg, _ = grid.ParseRange("D2")
			if got := result(Options{Range: &rg}); got.Missing != "sparklines in D2" {
				t.Errorf("single sparkline: %+v", got)
			}
			if got := result(Options{Sheet: "Other", MaxRows: 1}); got.Missing != "" {
				t.Errorf("another sheet: %+v", got)
			}
			if got := result(Options{Sheet: "Only", MaxRows: 3}); got.Range != "A1:B3" || got.Of != "A1:B70" || got.Missing != "sparklines in B70" {
				t.Errorf("no values on the sheet: %+v", got)
			}
		}
	}
}

func TestGroupedTextBox(t *testing.T) {
	// Saved by Excel, grouped with a chart.
	got, err := HTML("../xlsx/testdata/against_before.xlsx", io.Discard, Options{Sheet: "Data"})
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(got.Missing, `text box "TextBox 2" at F2`) {
		t.Errorf("text box not named: %q", got.Missing)
	}
}

func TestOmittedCellStyles(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	code := "0;[Red](0)"
	literal := `0 "[Red]"`
	for i, st := range []excelize.Style{
		{Alignment: &excelize.Alignment{TextRotation: 45}},
		{Fill: excelize.Fill{Type: "pattern", Pattern: 4, Color: []string{"FFCC00"}}},
		{CustomNumFmt: &code},
		{NumFmt: 38},
		{CustomNumFmt: &literal},
	} {
		id, err := f.NewStyle(&st)
		if err != nil {
			t.Fatal(err)
		}
		where := grid.CellName(1, i+1)
		if err := f.SetCellValue("Sheet1", where, -10); err != nil {
			t.Fatal(err)
		}
		if err := f.SetCellStyle("Sheet1", where, where, id); err != nil {
			t.Fatal(err)
		}
	}
	file := filepath.Join(t.TempDir(), "looks.xlsx")
	if err := f.SaveAs(file); err != nil {
		t.Fatal(err)
	}
	for ref, want := range map[string]string{
		"A1":    "text rotation (such as A1)",
		"B1":    "pattern fills (such as B1)",
		"C1:D1": "number format colours (such as [Red] in C1)",
		"D1":    "number format colours (such as [Red] in D1)",
		"E1":    "",
	} {
		rg, _ := grid.ParseRange(ref)
		got, err := HTML(file, io.Discard, Options{Range: &rg})
		if err != nil {
			t.Fatal(err)
		}
		if got.Missing != want {
			t.Errorf("%s: got %q, want %q", ref, got.Missing, want)
		}
	}
}
