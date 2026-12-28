package cli

import (
	"math"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestCompareAllDigits(t *testing.T) {
	a := grid.Cell{Kind: grid.Number, Num: 1861.24}
	b := grid.Cell{Kind: grid.Number, Num: math.Nextafter(a.Num, 2000)}
	if showBeside(a, b) == showBeside(b, a) {
		t.Fatalf("%s and %s shown alike", grid.WholeNumber(a.Num), grid.WholeNumber(b.Num))
	}
}

func TestWorkbookMessages(t *testing.T) {
	dir := t.TempDir()
	book := filepath.Join(dir, "data.xlsx")
	writeText(t, book, "\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1")
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		for _, args := range [][]string{{"info", book}, {"set", book, "A1", "test"}, {"style", book, "A1", "bold"}, {"do", book, "set A1 test"}} {
			if out, code := runCLI("", args...); code != 1 || !strings.Contains(out, "legacy .xls") {
				t.Errorf("%s %q: %d %s", mode, args, code, out)
			}
		}
	}
	f := filepath.Join(dir, "owner.xlsx")
	if out, code := runCLI("", "set", f, "A1", "1"); code != 0 {
		t.Fatal(out)
	}
	writeText(t, filepath.Join(dir, "~$owner.xlsx"), "")
	for _, args := range [][]string{{"set", f, "A1", "2"}, {"--json", "style", f, "A1", "bold"}, {"do", f, "set A1 3"}} {
		if out, code := runCLI("", args...); code != 0 || !strings.Contains(out, "Excel may have") {
			t.Errorf("%q: %d %s", args, code, out)
		}
	}
	if out, code := runCLI("", "convert", f, filepath.Join(dir, "data.xlsm")); code != 1 || !strings.Contains(out, "Save As") {
		t.Error(out)
	}
}
