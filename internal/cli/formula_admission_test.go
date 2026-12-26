package cli

import (
	"fmt"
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
