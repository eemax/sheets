package xlsx

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/style"
	"github.com/xuri/excelize/v2"
)

// Check and a second save must agree, including on the parts a reader
// doesn't show (a column run, the results stamp).
func checkFormatted(t *testing.T, path string, opts FormatOptions) {
	t.Helper()
	ok, _, err := Check(path, opts)
	must(t, err)
	if !ok {
		t.Error("fmt --check wants to format again")
	}
	again, err := Format(path, opts)
	must(t, err)
	same, err := samePackage(again.Before, again.After)
	must(t, err)
	if !same {
		t.Error("fmt changed the file a second time")
	}
}

func TestFormatStoresResults(t *testing.T) {
	bothEditors(t, func(t *testing.T) {
		// XlsxWriter's placeholder zero is neither the total nor a
		// result to keep where the formula cannot be computed.
		path := fixture(t, "stale.xlsx")
		opts := FormatOptions{Preset: style.Default, DryRun: true}
		res, err := Format(path, opts)
		must(t, err)
		if c := stored(t, path, dataPart, "C2"); c != "0" {
			t.Errorf("dry run stored %q", c)
		}
		wb, err := ReadBytes(res.After)
		must(t, err)
		if c := wb.Sheets[0].Get(2, 3); c.Pending || c.Num != 15 {
			t.Errorf("dry run gave %+v", c)
		}
		opts.DryRun = false
		res, err = Format(path, opts)
		must(t, err)
		for cell, want := range map[string]string{"C2": "15", "C4": "", "C5": "", "C6": "#DIV/0!", "C8": "30"} {
			if got := stored(t, path, dataPart, cell); got != want {
				t.Errorf("%s stores %q, want %q", cell, got, want)
			}
		}
		if !strings.Contains(strings.Join(res.Warnings, " "), "fmt removes") {
			t.Errorf("did not report the stale results removed: %v", res.Warnings)
		}
		checkFormatted(t, path, opts)

		// No result that Excel vouches for may be replaced. The same
		// workbook has one missing: a save stores it.
		path = fixture(t, "vouched.xlsx")
		_, err = Format(path, opts)
		must(t, err)
		if before, computed := stored(t, path, dataPart, "C3"), stored(t, path, dataPart, "C4"); before != "999" || computed != "9" {
			t.Errorf("Excel's result = %s, computed = %s", before, computed)
		}
		checkFormatted(t, path, opts)
	})
}

func TestFormatWarnsOfKeptResults(t *testing.T) {
	path := filepath.Join(t.TempDir(), "linked.xlsx")
	data := linkedParts(t, map[string]string{"A1": "2", "B1": "=SUM([1]!Sales[Units])|42", "C1": "=A1*7|0"}, ` fullCalcOnLoad="1"`)
	must(t, os.WriteFile(path, data, 0600))
	opts := FormatOptions{Preset: style.Default}
	res, err := Format(path, opts)
	must(t, err)
	if c := read(t, path).Sheet("S").Get(1, 2); !c.Pending || c.Num != 42 {
		t.Errorf("linked result lost or vouched for: %+v", c)
	}
	if w := strings.Join(res.Warnings, " "); !strings.Contains(w, "stale result") || !strings.Contains(w, "S!B1") {
		t.Errorf("missing warning for kept result: %s", w)
	}
	checkFormatted(t, path, opts)
}

func TestFormatCheckStale(t *testing.T) {
	path := writeBook(t, [][]string{{"Price", "Count", "Total"}, {"2", "7", "=A2*B2"}})
	opts := FormatOptions{Preset: style.Default}
	res, err := Format(path, opts)
	must(t, err)
	// An outside writer changes only the stored value, voiding the stamp.
	data := patchZip(t, res.After, dataPart, func(s string) string { return strings.Replace(s, "<v>14</v>", "<v>0</v>", 1) })
	must(t, os.WriteFile(path, data, 0600))
	ok, _, err := Check(path, opts)
	must(t, err)
	if ok || stored(t, path, dataPart, "C2") != "0" {
		t.Error("--check should notice but not repair a stale result")
	}
	_, err = Format(path, opts)
	must(t, err)
	if got := stored(t, path, dataPart, "C2"); got != "14" {
		t.Errorf("stored %q, want 14", got)
	}
	checkFormatted(t, path, opts)
}

func TestFormatSmallNumbers(t *testing.T) {
	for _, preset := range style.Presets {
		t.Run(preset.Name, func(t *testing.T) {
			path := writeBook(t, [][]string{
				{"Rate", "Mixed", "Cost", "Share", "Computed"},
				{"0.00001", "-0.00001", "0.00001", "0.00001", "=A2/1E15"},
				{"-0.00003", "500", "7", "0.32", "=A3/1E15"},
			})
			opts := FormatOptions{Preset: preset, Overrides: []Override{
				{Column: "Cost", Format: grid.Format{Kind: grid.Currency, Symbol: "€"}},
				{Column: "Share", Format: grid.Format{Kind: grid.Percent}},
			}}
			_, err := Format(path, opts)
			must(t, err)
			wb := read(t, path)
			for i, want := range []string{"0.00001", "(0.00001)", "€0.00001", "0.001%", "1.00E-20"} {
				c := wb.Sheets[0].At(2, i+1)
				code := wb.FormatOf(c).Code
				shown := strings.TrimSpace(engine.FormatNumber(c.Num, code, false))
				if c.Pending || shown != want {
					t.Errorf("%s %g with %q shows %q, want %q", grid.CellName(2, i+1), c.Num, code, shown, want)
				}
			}
			checkFormatted(t, path, opts)
		})
	}
}

func TestFormatJoinsEqualWidths(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	path := filepath.Join(t.TempDir(), "widths.xlsx")
	id, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	must(t, err)
	must(t, f.SetColStyle("Sheet1", "B:B", id))
	must(t, f.SetColVisible("Sheet1", "D", false))
	must(t, f.SetSheetRow("Sheet1", "A1", &[]any{"A", "B", "C", "D", "E"}))
	for r := 2; r <= 100; r++ {
		must(t, f.SetSheetRow("Sheet1", grid.CellName(r, 1), &[]any{1, 2, 3, 4, 5}))
	}
	must(t, f.SaveAs(path))
	opts := FormatOptions{Preset: style.Default}
	_, err = Format(path, opts)
	must(t, err)
	xml := sheetXML(t, path, dataPart)
	if n := strings.Count(xml, "<col "); n != 3 || !strings.Contains(xml, `hidden="true"`) {
		t.Errorf("expected equal widths on A:C, hidden D, E; got %s", strings.SplitN(xml, "<sheetData>", 2)[0])
	}
	checkFormatted(t, path, opts)
}
