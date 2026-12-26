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
	make(`"` + strings.Repeat("y", 4095) + `"`) // opens still
	if out, _ := runCLI("", "check", at); strings.Contains(out, "will not open") {
		t.Errorf("check: %s", out)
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
	for _, text := range []string{nestedIn("IF(1,", 66), "CHOOSE(1," + strings.Repeat("1,", 254) + "1)", strings.Repeat("A1+", 2048) + "A1",
		`"` + strings.Repeat("y", 4096) + `"`} {
		make(text)
		if out, code := runCLI("", "check", at); code == 0 || !strings.Contains(out, "Excel will not open this file") || strings.Contains(out, "lets nobody") {
			t.Errorf("check of %.20s: %s", text, out)
		}
	}
	os.Remove(at)
}

// TestRuleFormulas: a rule is held to what a cell's formula is, as it is typed, and one that a
// file has already is named by check and by lint.
func TestRuleFormulas(t *testing.T) {
	at := filepath.Join(t.TempDir(), "book.xlsx")
	if out, code := runCLI("N\n1\n2\n", "write", at, "S!A1"); code != 0 {
		t.Fatal(out)
	}
	deep, long := "="+nestedIn("IF(1,", 65), `="`+strings.Repeat("y", 256)+`"=A2`
	before := mustRead(t, at)
	for _, tt := range []struct {
		says string
		args []string
	}{
		{"65 deep", []string{"cond", at, "S!A2:A3", deep}},
		{"65 deep", []string{"cond", at, "S!A2:A3", "between", deep, "and", "9"}},
		{"256 characters", []string{"cond", at, "S!A2:A3", long}},
		{"256 characters", []string{"cond", at, "S!A2:A3", "contains", strings.Repeat("y", 256)}},
		{`sheet "Dat" not found`, []string{"cond", at, "S!A2:A3", "=SUM(Dat!$A$1:$A$3)>1"}},
		{`sheet "Dat" not found`, []string{"cond", at, "S!A2:A3", ">", "=Dat!$A$1"}},
		{"65 deep", []string{"validate", at, "S!A2:A3", "formula", deep}},
		{"256 characters", []string{"validate", at, "S!A2:A3", "formula", long}},
		{`sheet "Dat" not found`, []string{"validate", at, "S!A2:A3", "list", "=Dat!$A$1:$A$3"}},
		{`sheet "Dat" not found`, []string{"validate", at, "S!A2:A3", "whole", "between", "1", "and", "=Dat!$A$1"}},
	} {
		if out, code := runCLI("", tt.args...); code == 0 || !strings.Contains(out, tt.says) {
			t.Errorf("%s %.40s: exit %d: %s", tt.args[0], tt.args[3:], code, out)
		}
	}
	if string(mustRead(t, at)) != string(before) {
		t.Error("the file changed")
	}
	if out, code := runCLI("", "validate", at, "S!A2:A3", "list", "=S!$A$2:$A$3"); code != 0 {
		t.Fatal(out)
	}
	if out, code := runCLI("", "validate", at, "S!A2:A3", "--source", "=Dat!$A$2:$A$3"); code == 0 || !strings.Contains(out, `sheet "Dat" not found`) {
		t.Errorf("--source: %s", out)
	}

	f := excelize.NewFile()
	bold, _ := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	for r, text := range map[string]string{"A2:A3": deep[1:], "B2:B3": "SUM(Dat!$A$1:$A$3)>1"} {
		if err := f.SetConditionalFormat("Sheet1", r, []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: text, Format: &bold}}); err != nil {
			t.Fatal(err)
		}
	}
	dv := excelize.NewDataValidation(true)
	dv.Sqref = "C2:C3"
	dv.SetSqrefDropList("Dat!$A$1:$A$3")
	if err := f.AddDataValidation("Sheet1", dv); err != nil {
		t.Fatal(err)
	}
	if err := f.SetDefinedName(&excelize.DefinedName{Name: "Deep", RefersTo: nestedIn("IF(1,", 64) + "+" + deep[1:]}); err != nil {
		t.Fatal(err)
	}
	if err := f.SaveAs(at); err != nil {
		t.Fatal(err)
	}
	out, _ := runCLI("", "check", at)
	for _, want := range []string{"formula of a conditional format: its functions stand 65 deep", "formula of name Deep: ",
		"Sheet1!B2:B3  a conditional format refers to sheet Dat, which", "Sheet1!C2:C3  a validation refers to sheet Dat, which"} {
		if !strings.Contains(out, want) {
			t.Errorf("check does not say %q: %s", want, out)
		}
	}
	if out, code := runCLI("", "lint", at); code == 0 || strings.Count(out, "refers to sheet Dat") != 2 {
		t.Errorf("lint: %s", out)
	}
}
