package cli

import (
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// Observed in desktop Excel: the first deletion splits off one row
// with a broken reference. Removing that row leaves only the good rule.
func TestDeleteRowReadByPreviousRule(t *testing.T) {
	file := followBook(t, func(f *excelize.File) error {
		id, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
		if err != nil {
			return err
		}
		return f.SetConditionalFormat("Data", "A2:B12", []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: "$A2=$A3", Format: &id}})
	})
	original := mustRead(t, file)
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		const last = `s.getRange("12:12").delete()`
		for _, more := range []string{last, "", `s.getRange("2:2").delete()`, `s.getRange("A2").getValue(); s.getRange("2:2").delete()`} {
			writeText(t, file, string(original))
			steps := `s.getRange("3:3").delete();` + more
			if more == last {
				steps = last
			}
			out, code := runCLI("", "script", file, "-e", `const s=workbook.getWorksheet("Data");`+steps)
			if code != 0 {
				t.Fatal(out)
			}
			p, _ := partsOf(t, mustRead(t, file))
			sheet := p["xl/worksheets/sheet1.xml"]
			want := []string{`sqref="A2:B10"`, "$A2=$A3"}
			if more == "" {
				want = []string{`sqref="A3:B11"`, "$A3=$A4", `sqref="A2:B2"`, "$A2=#REF!"}
			} else if more == last {
				want = []string{`sqref="A2:B10"`, "$A2=$A3", `sqref="A11:B11"`, "$A11=#REF!"}
			} else if strings.Contains(sheet, "#REF!") {
				t.Errorf("%s %s: kept a deleted exception", mode, more)
			}
			for _, part := range want {
				if !strings.Contains(sheet, part) {
					_, tail, _ := strings.Cut(sheet, "</sheetData>")
					t.Errorf("%s %s: missing %s in %.480s", mode, more, part, tail)
				}
			}
		}
	}
}
