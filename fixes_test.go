package sheets

import (
	"strings"
	"testing"
)

// What an answer or a report suggests to do comes as commands that run as they
// are, on the workbook the change left, and see to it.
func TestFixes(t *testing.T) {
	w, err := New("Net prices.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(Command{Words: []string{"write", "Net prices!A1"}, Input: "Item,Price\nCap,4\nBag,9\nMug,2\n"},
		Cmd("fmt"), Cmd("cond", "Net prices!B2:B4", "> 3", "fill=yellow"))
	if err != nil {
		t.Fatal(err)
	}
	styled, err := c.After.Run(Cmd("style", "Net prices!B2:B3", "fill=red"))
	if err != nil {
		t.Fatal(err)
	}
	said := styled.Said[0]
	if len(said.Fixes) != 1 || !strings.Contains(said.Text, said.Fixes[0].What) {
		t.Fatalf("it says %q, and suggests %+v", said.Text, said.Fixes)
	}
	fixed, err := styled.After.Run(said.Fixes[0].Commands...)
	if err != nil {
		t.Fatal(err)
	}
	v, err := fixed.After.View("Net prices")
	if err != nil {
		t.Fatal(err)
	}
	for p, s := range v.Seen(Area{"Net prices", 2, 2, 3, 2}) {
		if s.Fill != "FF0000" && s.Fill != "#FF0000" {
			t.Errorf("%v is %s after it", p, s.Fill)
		}
	}
	// A row right below the header takes the header's look, as in Excel.
	row, err := c.After.Run(Cmd("rows", "insert", "Net prices!2"), Cmd("set", "Net prices!A2", "Pen"))
	if err != nil {
		t.Fatal(err)
	}
	left := row.ToFinish()
	if len(left) == 0 {
		t.Fatalf("nothing to finish, and the report says\n%s", row.Report())
	}
	now := row.After
	for _, f := range left {
		d, err := now.Run(f.Commands...)
		if err != nil {
			t.Fatalf("%s: %v", f.What, err)
		}
		now = d.After
	}
	v, _ = now.View("Net prices")
	var fills []string
	for _, s := range v.Seen(Area{"Net prices", 1, 1, 2, 1}) {
		fills = append(fills, s.Fill)
	}
	if len(fills) == 2 && fills[0] == fills[1] {
		t.Errorf("the new row still looks as the header: %v", fills)
	}
}
