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
