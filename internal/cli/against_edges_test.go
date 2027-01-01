package cli

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// Both reports follow the two ends of a 3-D reference as one sheet
// prefix, even when a rename changes where Excel puts the quotes.
func TestFeatureSheetSpans(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		for i, s := range []string{"Jan", "Mar"} {
			if _, err := f.NewSheet(s); err != nil {
				return err
			}
			if err := f.SetCellValue(s, "A1", i+1); err != nil {
				return err
			}
		}
		rule := excelize.NewDataValidation(true)
		rule.Sqref, rule.Type, rule.Formula1 = "A2:A5", "custom", "SUM(Jan:Mar!$A$1)>2"
		if err := f.AddDataValidation("Data", rule); err != nil {
			return err
		}
		id, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
		if err != nil {
			return err
		}
		return f.SetConditionalFormat("Data", "B2:B5", []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: "SUM('Jan:Mar'!$A$1:$B$2)>2", Format: &id}})
	})
	for _, mode := range []string{"always", "never"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			t.Setenv("SHEETS_UNDO", "off")
			p := edited(t, b, filepath.Join(t.TempDir(), "after.xlsx"))
			for _, rn := range [][2]string{{"Mar", "Last"}, {"Jan", "Day one's"}} {
				out, code := runCLI("", "sheet", "rename", p, rn[0], rn[1])
				if code != 0 || !strings.Contains(out, "0 features lost,") {
					t.Errorf("edit: %s", out)
				}
				if r, code := against(t, p, b); code != 0 || len(r.FeaturesLost)+len(r.FeaturesChanged) != 0 {
					t.Errorf("against: %+v", r)
				}
			}
		})
	}
}

// An empty tail and blank columns filled in place can look like whole
// lines removed. Features that moved with the cells survive; those that
// disappeared count as lost even when the lines really were deleted.
func TestFeatureEdges(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if err := f.SetCellFormula("Data", "E5", "C5*D5"); err != nil {
			return err
		}
		if err := f.SetCellFormula("Data", "E6", "C6*D6"); err != nil {
			return err
		}
		if _, err := f.NewSheet("Report"); err != nil {
			return err
		}
		if err := f.SetCellFormula("Report", "A1", "SUM(Data!D2:D10)"); err != nil {
			return err
		}
		if err := f.SetCellFormula("Report", "A2", "SUM(Data!C2:C10)"); err != nil {
			return err
		}
		for cell, value := range map[string]string{"A3": "Total", "A4": "Notes", "D5": "note", "D6": "link"} {
			if err := f.SetCellValue("Report", cell, value); err != nil {
				return err
			}
		}
		if err := f.AddComment("Report", excelize.Comment{Cell: "D5", Text: "check"}); err != nil {
			return err
		}
		if err := f.SetCellHyperLink("Report", "D6", "https://example.org", "External"); err != nil {
			return err
		}
		if err := f.AddSparkline("Report", &excelize.SparklineOptions{Location: []string{"C1", "C2"}, Range: []string{"Data!B2:D2", "Data!B3:D3"}}); err != nil {
			return err
		}
		return f.AddChart("Report", "F9", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Values: "Data!$C$2:$C$10"}}})
	})
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		t.Setenv("SHEETS_UNDO", "off")
		for _, c := range []struct {
			name string
			cmd  []string
			lost []string
		}{
			{"clear", []string{"clear", "BOOK", "Report!C1:D6", "--all"}, []string{"link Report!D6", "note Report!D5", "sparkline Report!C1", "sparkline Report!C2"}},
			{"clear last row", []string{"clear", "BOOK", "Report!D6", "--all"}, []string{"link Report!D6"}},
			{"clear all", []string{"clear", "BOOK", "Report!A1:D6", "--all"}, []string{"link Report!D6", "note Report!D5", "sparkline Report!C1", "sparkline Report!C2"}},
			{"overwrite", []string{"move", "BOOK", "Data!A5:E6", "Report!A1"}, []string{"sparkline Report!C1", "sparkline Report!C2"}},
			{"overwrite on the sheet", []string{"move", "BOOK", "Report!A1:A2", "Report!C1"}, []string{"sparkline Report!C1", "sparkline Report!C2"}},
			{"move up from the edge", []string{"move", "BOOK", "Report!D5:D6", "Report!C1"}, []string{"sparkline Report!C1", "sparkline Report!C2"}},
			{"move across", []string{"move", "BOOK", "Report!D5:D6", "Data!H1"}, nil},
			{"delete rows", []string{"rows", "delete", "BOOK", "Report!5:6"}, []string{"link Report!D6", "note Report!D5"}},
			{"delete all rows", []string{"rows", "delete", "BOOK", "Report!1:6"}, []string{"link Report!D6", "note Report!D5", "sparkline Report!C1", "sparkline Report!C2"}},
			{"delete all columns", []string{"cols", "delete", "BOOK", "Report!A:D"}, []string{"link Report!D6", "note Report!D5", "sparkline Report!C1", "sparkline Report!C2"}},
			{"delete column", []string{"cols", "delete", "BOOK", "Report!D"}, []string{"link Report!D6", "note Report!D5"}},
			{"delete middle", []string{"cols", "delete", "BOOK", "Report!C"}, []string{"sparkline Report!C1", "sparkline Report!C2"}},
		} {
			t.Run(mode+"/"+c.name, func(t *testing.T) {
				p := edited(t, b, filepath.Join(t.TempDir(), "after.xlsx"))
				for i, arg := range c.cmd {
					if arg == "BOOK" {
						c.cmd[i] = p
					}
				}
				out, code := runCLI("", c.cmd...)
				if code != 0 || !strings.Contains(out, plural(len(c.lost), "feature")+" lost,") {
					t.Errorf("edit: %s", out)
				}
				r, code := against(t, p, b)
				if code != min(len(c.lost), 1) || len(r.FeaturesLost) != len(c.lost) || len(r.FeaturesChanged) != 0 {
					t.Errorf("check exit %d, lost %+v, changed %+v, structure %+v", code, r.FeaturesLost, r.FeaturesChanged, r.Structure)
				}
				for _, want := range c.lost {
					found := false
					for _, l := range r.FeaturesLost {
						found = found || l.Kind+" "+l.Where == want
					}
					if !found || !strings.Contains(out, want) {
						t.Errorf("want %s in both: %s; %+v", want, out, r.FeaturesLost)
					}
				}
			})
		}
	}
}
