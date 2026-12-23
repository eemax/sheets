package sheets

import (
	"os"
	"strings"
	"testing"
)

// A sheet of another workbook comes with the command, by the name it uses for
// that file, and never from the disk.
func TestBringSheet(t *testing.T) {
	other, err := os.ReadFile("internal/xlsx/testdata/bring/stock_xlsxwriter.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	t.Chdir(t.TempDir())
	if err := os.WriteFile("prices.xlsx", other, 0o600); err != nil {
		t.Fatal(err)
	}
	w := costs(t)
	copied := Cmd("sheet", "copy", "Stock", "--from", "prices.xlsx")
	if _, err := w.Run(copied); err == nil {
		t.Fatal("it read the disk")
	}
	copied.Files = map[string][]byte{"prices.xlsx": other}
	c, err := w.Run(copied, Cmd("set", "Stock!B4", "8"))
	if err != nil {
		t.Fatal(err)
	}
	if s := c.Said[0].Text; !strings.HasPrefix(s, "copied Stock from prices.xlsx\n") || strings.Contains(s, "held-") {
		t.Errorf("it says %s", s)
	}
	got := run(t, c.After, "read", "Stock!D4:D10").Said[0].Text
	if !strings.Contains(got, "4\t100") || !strings.Contains(got, "10\t687.5") {
		t.Errorf("it reads %s", got)
	}
	same := Cmd("sheet", "copy", "Costs", "Again", "--from", "Costs.xlsx")
	if _, err := w.Run(same); err == nil || !strings.Contains(err.Error(), "leave --from out") {
		t.Errorf("a copy from itself: %v", err)
	}
}
