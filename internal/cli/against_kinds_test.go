package cli

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func followRules(ref string) func(f *excelize.File) error {
	return func(f *excelize.File) error {
		id, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
		if err != nil {
			return err
		}
		if err := f.SetConditionalFormat("Data", ref, []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: "$D2>$C2", Format: &id}}); err != nil {
			return err
		}
		return f.AddTable("Data", &excelize.Table{Range: "A1:D10", Name: "Tb"})
	}
}

// Deleting the column a rule reads breaks the rule: --against says so, as the
// edit itself does.
func TestFollowAgainstBrokenRule(t *testing.T) {
	b := followBook(t, followRules("D2:D10"))
	t.Setenv("SHEETS_UNDO", "off")
	p := filepath.Join(t.TempDir(), "after.xlsx")
	writeText(t, p, string(mustRead(t, b)))
	said, code := runCLI("", "cols", "delete", p, "Tb[W]")
	if code != 0 {
		t.Fatal(said)
	}
	if r, _ := against(t, p, b); len(r.FeaturesLost) == 0 {
		out, code := runCLI("", "check", p, "--against", b)
		t.Errorf("nothing lost (exit %d):\n%s\nthe edit said: %s", code, out, said)
	}
}

// A conditional format cut down to two rows is a change.
func TestFollowAgainstShrunkRule(t *testing.T) {
	b, p := followBook(t, followRules("D2:D10")), followBook(t, followRules("D2:D3"))
	if r, _ := against(t, p, b); len(r.FeaturesLost)+len(r.FeaturesChanged) == 0 {
		out, code := runCLI("", "check", p, "--against", b)
		t.Errorf("silent (exit %d):\n%s", code, out)
	}
}

// So is a chart that draws another column, or nothing.
func TestFollowAgainstChartRepointed(t *testing.T) {
	chart := func(v string) func(f *excelize.File) error {
		return func(f *excelize.File) error {
			return f.AddChart("Data", "F5", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Values: v}}})
		}
	}
	b := followBook(t, chart("Data!$C$2:$C$10"))
	for _, v := range []string{"Data!$D$2:$D$3", "Data!#REF!"} {
		p := followBook(t, chart(v))
		if r, _ := against(t, p, b); len(r.FeaturesLost)+len(r.FeaturesChanged) == 0 {
			out, code := runCLI("", "check", p, "--against", b)
			t.Errorf("%s: silent (exit %d):\n%s", v, code, out)
		}
	}
}

// Two sheets renamed, and nothing else: no feature is lost.
func TestFollowAgainstTwoRenames(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if _, err := f.NewSheet("Sum"); err != nil {
			return err
		}
		for c, x := range map[string]string{"A1": "SUM(Data!C2:C10)", "A2": "SUM(Data!D2:D10)"} {
			if err := f.SetCellFormula("Sum", c, x); err != nil {
				return err
			}
		}
		return f.AddChart("Sum", "D2", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Values: "Data!$C$2:$C$10"}}})
	})
	followClean(t, b, []string{"sheet", "rename", "", "Data", "Orders"}, []string{"sheet", "rename", "", "Sum", "Report"})
}

// A table's last data row deleted, then the table sorted: nothing unexplained.
func TestFollowAgainstDeleteThenSort(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if _, err := f.NewSheet("T"); err != nil {
			return err
		}
		for r, row := range [][]any{{"Key", "Amt"}, {"a", 10}, {"b", 20}, {"c", 30}, {"d", 40}, {"e", 50}, {"f", 60}, {"Total"}} {
			cell, _ := excelize.CoordinatesToCellName(1, r+1)
			if err := f.SetSheetRow("T", cell, &row); err != nil {
				return err
			}
		}
		if err := f.SetCellValue("T", "D3", "side"); err != nil {
			return err
		}
		for c, x := range map[string]string{"T!B8": "SUM(B2:B7)", "Data!F1": "SUM(Tb[Amt])", "Data!F2": "SUM(T!B2:B7)"} {
			s, cell, _ := strings.Cut(c, "!")
			if err := f.SetCellFormula(s, cell, x); err != nil {
				return err
			}
		}
		return f.AddTable("T", &excelize.Table{Range: "A1:B7", Name: "Tb"})
	})
	if out, code := runCLI("", "check", b, "--fix"); code != 0 {
		t.Fatal(out)
	}
	followClean(t, b, []string{"rows", "delete", "", "T!7"}, []string{"sort", "", "Tb", "Key:desc"})
}

func followClean(t *testing.T, b string, cmds ...[]string) {
	t.Helper()
	t.Setenv("SHEETS_UNDO", "off")
	p := filepath.Join(t.TempDir(), "after.xlsx")
	writeText(t, p, string(mustRead(t, b)))
	for _, c := range cmds {
		for i := range c {
			if c[i] == "" {
				c[i] = p
			}
		}
		if out, code := runCLI("", c...); code != 0 {
			t.Fatal(out)
		}
	}
	if r, _ := against(t, p, b); len(r.FeaturesLost)+len(r.Unexplained) > 0 {
		out, code := runCLI("", "check", p, "--against", b)
		t.Errorf("exit %d:\n%s", code, out)
	}
}
