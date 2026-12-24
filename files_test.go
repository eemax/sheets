package sheets

import (
	"bytes"
	"encoding/json"
	"fmt"
	"os"
	"strings"
	"testing"
)

func costs(t *testing.T) *Workbook {
	t.Helper()
	w, err := New("Costs.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(
		Command{Words: []string{"write", "Costs!A1"}, Input: "Item,Price,Pieces,Total\nCap,4,10,=B2*C2\nBag,9,3,=B3*C3\nMug,2,50,=B4*C4\n"},
		Cmd("sheet", "add", "Sum"),
		Cmd("set", "Sum!A1", "=SUM(Costs!D2:D4)", "Sum!A2", `=INDIRECT("Costs!B2")`),
	)
	if err != nil {
		t.Fatal(err)
	}
	return c.After
}

func run(t *testing.T, w *Workbook, words ...string) *Change {
	t.Helper()
	c, err := w.Run(Cmd(words...))
	if err != nil {
		t.Fatalf("%q: %v", words, err)
	}
	return c
}

// No command reaches the disk: what one reads comes with it, and what it writes
// comes back.
func TestFiles(t *testing.T) {
	t.Chdir(t.TempDir())
	if err := os.WriteFile("rows.csv", []byte("1,2\n"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile("other.xlsx", nil, 0o600); err != nil {
		t.Fatal(err)
	}
	w := costs(t)
	for _, words := range [][]string{
		{"write", "Costs!F1", "-i", "rows.csv"},
		{"do", "write Costs!F1 -i rows.csv"},
		{"do", "write Costs!F1 < rows.csv"},
		{"do", "-f", "rows.csv"},
		{"script", "rows.csv"},
		{"diff", "other.xlsx"},
		{"check", "--against", "other.xlsx"},
		{"undo"}, {"skill", "--install"}, {"diff"},
		{"diff", "other.xlsx", ".", ".", "other.xlsx", ".", "."},
		{"diff", "other.xlsx", ".", ".", "other.xlsx", ".", ".", "other.xlsx", "x"},
	} {
		if c, err := w.Run(Cmd(words...)); err == nil {
			t.Errorf("%q: not refused; it says %s", words, c.Said[0].Text)
		} else if strings.Contains(err.Error(), "held-") {
			t.Errorf("%q: %v", words, err)
		}
	}
	if _, err := Parse("write Costs!F1 < rows.csv"); err == nil {
		t.Error("a script read a file")
	}

	was, err := w.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	now := run(t, w, "set", "Costs!B2", "5").After
	c, err := now.Run(
		Command{Words: []string{"diff", "before.xlsx"}, Files: map[string][]byte{"before.xlsx": was}},
		Command{Words: []string{"check", "--against", "before.xlsx", "--receipt", "receipt.md"}, Files: map[string][]byte{"before.xlsx": was}},
		Cmd("render", "Costs", "-o", "costs.png"),
	)
	if err != nil {
		t.Fatal(err)
	}
	if c.Changed() || !strings.Contains(c.Said[0].Text, "B2") {
		t.Errorf("diff says %s", c.Said[0].Text)
	}
	if r := string(c.Said[1].Files["receipt.md"]); !strings.Contains(r, "Costs.xlsx") || strings.Contains(r, "held-") || len(c.Said[1].Files) < 3 {
		t.Errorf("the receipt, of %d files:\n%s", len(c.Said[1].Files), r)
	}
	if !bytes.HasPrefix(c.Said[2].Files["costs.png"], []byte("\x89PNG")) {
		t.Error("no drawing")
	}
	csv, said, err := now.As("Net.csv", "--sheet", "Costs")
	if err != nil {
		t.Fatal(err)
	}
	if b, _ := csv.Bytes(); string(b) != "Item,Price,Pieces,Total\nCap,5,10,50\nBag,9,3,27\nMug,2,50,100\n" {
		t.Errorf("as CSV: %s\n%s", b, said)
	}
	back, _, err := csv.As("Back.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	if got := back.Cell(Place{"Net", 2, 4}); got.Number != 50 {
		t.Errorf("back from CSV: %+v", got)
	}
	if left, _ := os.ReadDir("."); len(left) != 2 {
		t.Errorf("the folder has %v", left)
	}
}

// What a change stood on, and which cells it gave another look.
func TestTouched(t *testing.T) {
	w := costs(t)
	c := run(t, w, "set", "Costs!E2", "=D2+Sum!A1")
	if as, all := c.Reads(); fmt.Sprint(as, all) != "[Costs!D2 Sum!A1] true" {
		t.Errorf("it reads %v, all: %v", as, all)
	}
	if got := c.Restyled(); len(got) > 0 {
		t.Errorf("typed, and it looks otherwise at %v", got)
	}
	if _, all := run(t, w, "set", "Sum!A3", `=INDIRECT("Costs!B3")`).Reads(); all {
		t.Error("INDIRECT was believed")
	}
	sorted := run(t, w, "sort", "Costs!A1:D4", "Price")
	if got := sorted.Cells(); len(got) != 1 || got[0].Place != (Place{"Sum", 2, 1}) { // INDIRECT("Costs!B2")
		t.Errorf("sorted, and these are said to hold something else: %v", got)
	}
	if as, _ := run(t, w, "set", "Costs!E2:E4", "=B2*Sum!$A$1").Reads(); fmt.Sprint(as) != "[Costs!B2:B4 Sum!A1]" {
		t.Errorf("a column reads %v", as)
	}
	c, err := w.Run(Cmd("rows", "insert", "Costs!2"), Cmd("style", "Costs!A3:B4", "bold"), Cmd("set", "Costs!C5", "2026-01-31"))
	if err != nil {
		t.Fatal(err)
	}
	if got := fmt.Sprint(c.Restyled()); got != "[Costs!A3:B4 Costs!C5]" {
		t.Errorf("restyled: %s", got)
	}
	if got := c.Way.Formula("=B2*$C$3+SUM(D2:D4)", Place{Sheet: "Costs", Row: 2, Col: 5}); got != "=B3*$C$4+SUM(D3:D5)" {
		t.Errorf("led: %s", got)
	}
	if got := c.Way.Formula("Costs!B2:C3", Place{Sheet: "Sum"}); got != "Costs!B3:C4" {
		t.Errorf("a reference led: %s", got)
	}
}

// info says the size of the file as it is packed, where it is written, and else that it
// is not: it does not write it to tell.
func TestInfoSize(t *testing.T) {
	w := opened(t, "internal/xlsx/testdata/tables.xlsx")
	at := "'" + w.Sheets()[0] + "'"
	for _, words := range [][]string{{"set", at + "!A2", "7"}, {"style", at + "!A1:B2", "bold"}} {
		c, err := w.Run(Cmd(words...))
		if err != nil {
			t.Fatal(err)
		}
		tells := func(want string, size int) {
			t.Helper()
			written := c.After.state.Written()
			info, err := c.After.Run(Cmd("info"), Command{Words: []string{"info"}, JSON: true})
			if err != nil {
				t.Fatal(err)
			}
			if line, _, _ := strings.Cut(info.Said[0].Text, "\n"); !strings.Contains(line, want) {
				t.Errorf("%s: info says %q, want %s", words[0], line, want)
			}
			var of struct{ Bytes *int }
			if err := json.Unmarshal([]byte(info.Said[1].Text), &of); err != nil {
				t.Fatal(err)
			}
			if (size > 0) != (of.Bytes != nil) || size > 0 && *of.Bytes != size {
				t.Errorf("%s: info --json gives another size than %d: %s", words[0], size, info.Said[1].Text)
			}
			if c.After.state.Written() != written {
				t.Errorf("%s: info wrote the file", words[0])
			}
		}
		tells("· not written yet ·", 0)
		data, err := c.After.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		tells(fmt.Sprintf("· %d KB ·", (len(data)+512)>>10), len(data))
	}
}
