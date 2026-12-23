package sheets

import (
	"encoding/json"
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

// A sheet brought into a workbook stays when a change before it is taken out, and
// comes back with the history after a restart.
func TestBroughtHistory(t *testing.T) {
	first := costs(t)
	h := NewHistory(first)
	for _, c := range []Command{
		Cmd("sheet", "rename", "Costs", "Stock"),
		{Words: []string{"sheet", "copy", "Stock", "Theirs", "--from", "stock.xlsx"}, Files: map[string][]byte{"stock.xlsx": stock()}},
		Cmd("set", "Theirs!B4", "8"),
	} {
		change, err := h.Now().Run(c)
		if err != nil {
			t.Fatal(err)
		}
		if h, err = h.Then(change); err != nil {
			t.Fatal(err)
		}
	}
	kept, err := json.Marshal(h)
	if err != nil {
		t.Fatal(err)
	}
	if h, err = OpenHistory(first, kept); err != nil {
		t.Fatal(err)
	}
	if h, err = h.Without(0); err != nil {
		t.Fatal(err)
	}
	if got := strings.Join(h.Now().Sheets(), ", "); got != "Costs, Sum, Theirs" {
		t.Errorf("its sheets: %s", got)
	}
	if got := run(t, h.Now(), "read", "Theirs!D4:D10").Said[0].Text; !strings.Contains(got, "4\t100") {
		t.Errorf("it reads %s", got)
	}
}
