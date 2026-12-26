package cli

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func nestedIn(call string, n int) string {
	return strings.Repeat(call, n) + "A1" + strings.Repeat(")", n)
}

// TestFormulaLimits: a formula over one of Excel's limits is refused as it is entered, by
// every way in, with the limit named; one that is just within is taken.
func TestFormulaLimits(t *testing.T) {
	cells := func(n int) string { return strings.TrimSuffix(strings.Repeat("A1+", n), "+") }
	for _, tt := range []struct{ name, within, over, says string }{
		{"levels", nestedIn("IF(1,", 64), nestedIn("IF(1,", 65), "65 deep in each other, and 64 is the most"},
		{"text", `"` + strings.Repeat("y", 255) + `"`, `"` + strings.Repeat("y", 256) + `"`, "has 256 characters, and 255 is the most"},
		{"quotes in a text", `"` + strings.Repeat(`""`, 255) + `"`, `"` + strings.Repeat(`""`, 256) + `"`, "has 256 characters, and 255 is the most"},
		{"arguments", "SUM(" + strings.Repeat("1,", 254) + "1)", "SUM(" + strings.Repeat("1,", 255) + "1)", "given 256 arguments, and 255 is the most"},
		{"characters", "1" + strings.Repeat(" ", 8188) + "+1", "1" + strings.Repeat(" ", 8189) + "+1", "has 8193 characters, and 8192 is the most"},
		{"size", cells(2048), cells(2049), "16391 bytes as Excel keeps it, and 16384 is the most"},
	} {
		dir := t.TempDir()
		at := filepath.Join(dir, "book.xlsx")
		if out, code := runCLI("1\n", "write", at, "S!A1"); code != 0 {
			t.Fatal(out)
		}
		if out, code := runCLI("", "set", at, "S!B1", "="+tt.within); code != 0 {
			t.Errorf("%s: within the limit: %s", tt.name, out)
		}
		before := mustRead(t, at)
		for _, args := range [][]string{{"set", at, "S!B2", "=" + tt.over}, {"write", at, "S!C1", "--from", "json"}} {
			in := ""
			if args[0] == "write" {
				in = `[["=` + strings.ReplaceAll(tt.over, `"`, `\"`) + `"]]`
			}
			out, code := runCLI(in, args...)
			if code == 0 || !strings.Contains(out, tt.says) || len(out) > 600 {
				t.Errorf("%s: %s: exit %d: %s", tt.name, args[0], code, out)
			}
		}
		if string(mustRead(t, at)) != string(before) {
			t.Errorf("%s: the file changed", tt.name)
		}
	}
}

// TestFormulaOverLimitInFile: what another program wrote is named by check, as what it is:
// not opened by Excel, or opened and not to be entered again. The latter goes along with
// what is done to the workbook, as it is.
func TestFormulaOverLimitInFile(t *testing.T) {
	at := filepath.Join(t.TempDir(), "book.xlsx")
	make := func(text string) {
		f := excelize.NewFile()
		f.SetCellValue("Sheet1", "A1", "Name")
		f.SetCellValue("Sheet1", "B1", "Says")
		for _, r := range []string{"2", "3", "4"} {
			f.SetCellValue("Sheet1", "A"+r, 9-int(r[0]-'0'))
			f.SetCellFormula("Sheet1", "B"+r, strings.ReplaceAll(text, "{r}", r))
		}
		if err := f.SaveAs(at); err != nil {
			t.Fatal(err)
		}
	}
	make(`"` + strings.Repeat("y", 300) + `"&A{r}`)
	out, _ := runCLI("", "check", at)
	if !strings.Contains(out, "lets nobody enter or change it") || !strings.Contains(out, "300 characters, and 255") || strings.Contains(out, "will not open") {
		t.Errorf("check: %s", out)
	}
	for _, args := range [][]string{{"sort", at, "Sheet1", "Name"}, {"copy", at, "Sheet1!B2:B4", "Sheet1!D2"}, {"rows", "insert", at, "Sheet1!3"}, {"replace", at, "Says", "Told"}, {"set", at, "Sheet1!A2", "5"}} {
		if out, code := runCLI("", args...); code != 0 {
			t.Errorf("%s: %s", args[0], out)
		}
	}
	for _, text := range []string{nestedIn("IF(1,", 66), "CHOOSE(1," + strings.Repeat("1,", 254) + "1)", strings.Repeat("A1+", 2048) + "A1"} {
		make(text)
		if out, code := runCLI("", "check", at); code == 0 || !strings.Contains(out, "Excel will not open this file") || strings.Contains(out, "lets nobody") {
			t.Errorf("check of %.20s: %s", text, out)
		}
	}
	os.Remove(at)
}
