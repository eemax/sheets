package cli

import (
	"fmt"
	"html"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestFormulaAdmission(t *testing.T) {
	for _, f := range []string{"2kg", "1+1x", "3rd", "1e", "#", "%", "(,)", "A1##"} {
		file := filepath.Join(t.TempDir(), "typed.xlsx")
		if out, code := runCLI("", "set", file, "Data!D2", "="+f); code != 1 || !strings.Contains(out, "Data!D2") {
			t.Errorf("%s: %d %s", f, code, out)
		}
		book := followBook(t, func(x *excelize.File) error { return x.SetCellFormula("Data", "D2", f) })
		if out, code := runCLI("", "check", book); code != 1 || !strings.Contains(out, "Data!D2") || !strings.Contains(out, fmt.Sprintf("Excel cannot load =%s", f)) {
			t.Errorf("%s: %d %s", f, code, out)
		}
	}
}

func TestSpillExpressions(t *testing.T) {
	for _, mode := range []string{"always", "never"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			file := filepath.Join(t.TempDir(), "spill.xlsx")
			run := func(args ...string) string {
				t.Helper()
				out, code := runCLI("", args...)
				if code != 0 {
					t.Fatalf("%v: exit %d: %s", args, code, out)
				}
				return out
			}
			run("set", file, "S!A1", "=SEQUENCE(3)", "S!C1", "k")
			const lookup = `XLOOKUP("k",C1:C1,A1:A1)#`
			run("set", file, "S!E1", "=SUM("+lookup+")", "S!E2", "=SUM(INDEX(A1:A1,1)#)", "S!E3", "=SUM(OFFSET(A1,0,0)#)", "S!E4", "=SUM((A1)#)")
			run("validate", file, "S!G1", "list", "="+lookup)
			x, err := excelize.OpenFile(file)
			if err != nil {
				t.Fatal(err)
			}
			defer x.Close()
			for _, cell := range []string{"E1", "E2", "E3", "E4"} {
				if got, err := x.GetCellValue("S", cell); err != nil || got != "6" {
					t.Errorf("%s: got %q, %v; want 6", cell, got, err)
				}
			}
			const stored = `_xlfn.ANCHORARRAY(_xlfn.XLOOKUP("k",C1:C1,A1:A1))`
			if got, err := x.GetCellFormula("S", "E1"); err != nil || got != "SUM("+stored+")" {
				t.Errorf("E1: %q %v", got, err)
			}
			rules, err := x.GetDataValidations("S")
			if err != nil || len(rules) != 1 {
				t.Fatalf("rules: %v %v", rules, err)
			}
			if got := html.UnescapeString(rules[0].Formula1); got != stored {
				t.Errorf("rule: %q", got)
			}
		})
	}
}
