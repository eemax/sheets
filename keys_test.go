package sheets_test

import (
	"strings"
	"testing"

	"github.com/eemax/sheets"
)

func ledHistory(t *testing.T, base string, lines ...string) *sheets.History {
	t.Helper()
	w, err := sheets.New("t.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	cs, err := sheets.Parse(base)
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(cs...)
	if err != nil {
		t.Fatal(err)
	}
	h := sheets.NewHistory(c.After)
	for _, line := range lines {
		cs, err := sheets.Parse(line)
		if err != nil {
			t.Fatal(err)
		}
		c, err := h.Now().Run(cs...)
		if err != nil {
			t.Fatalf("%s: %v", line, err)
		}
		if h, err = h.Then(c); err != nil {
			t.Fatal(err)
		}
	}
	return h
}

func columnOf(w *sheets.Workbook, sheet string, col, from, to int) string {
	var got []string
	for r := from; r <= to; r++ {
		got = append(got, w.Cell(sheets.Place{Sheet: sheet, Row: r, Col: col}).String())
	}
	return strings.Join(got, " ")
}

const sizes = "sheet add t\nset t!A1 sku t!B1 size t!C1 price t!D1 qty t!A2 p1 t!B2 S t!C2 4 t!D2 2 t!A3 p2 t!B3 D t!C3 5 t!D3 1 t!A4 p3 t!B4 L t!C4 3 t!D4 9"

// A size that is a column's letter too is no header: a key is the column that the
// command took it for.
func TestSortKeyLetterAmongValues(t *testing.T) {
	for _, key := range []string{"D", "d", "D:asc", "D:DESC"} {
		h := ledHistory(t, sizes, "cols insert t!A", "sort t "+key) // by price
		g, err := h.Without(0)
		if err != nil {
			t.Fatalf("%s: %v", key, err)
		}
		want := "p3 p1 p2"
		if strings.HasSuffix(key, "DESC") {
			want = "p2 p1 p3"
		}
		if s := columnOf(g.Now(), "t", 1, 2, 4); s != want {
			t.Errorf("%v gives %s, want %s (by price)", g.Changes()[1].Commands, s, want)
		}
	}
	// A chart's columns are named so too.
	h := ledHistory(t, sizes, "cols insert t!A", "chart add t!B1:E4 --x B --y E --at t!H2")
	g, err := h.Without(0)
	if err != nil {
		t.Fatal(err)
	}
	v, err := g.Now().View("t")
	if err != nil || len(v.Charts) != 1 || !strings.Contains(v.Charts[0].Series[0].Values, "$D$2") {
		t.Errorf("the chart is %+v %v", v.Charts, err)
	}
}

// A word that comes to another column than it did is refused, whichever way it was
// said, and where no cell moved.
func TestKeysDrift(t *testing.T) {
	for _, c := range []struct{ first, last string }{
		{"set t!C1 D", "sort t D"},                  // the header C has, and then the letter D
		{"set t!C1 qty t!D1 price", "sort t price"}, // the headers changed places
		{"set t!C1 qty t!D1 price", "chart add t!A1:D4 --y price --at t!H2"},
	} {
		h := ledHistory(t, sizes, c.first, c.last)
		if g, err := h.Without(0); err == nil {
			t.Errorf("%s, without %s: made again as %v", c.last, c.first, g.Changes()[1].Commands)
		} else if !strings.Contains(err.Error(), "another one") {
			t.Errorf("%s: %v", c.last, err)
		}
	}
}

// Words that name no sheet are about the one they were about, whichever is first.
func TestNoSheetNamed(t *testing.T) {
	const two = "sheet add one\nsheet add two\nset one!A1 5 one!A2 7 two!A1 6 two!A2 8"
	for _, first := range []string{"sheet move two --first", "sheet hide one", "sheet move one --last"} {
		for _, c := range []struct{ line, two string }{
			{"set A1 99", "99 8"}, {"set A1 =A2*2", "16 8"}, {"rows delete 1:1", "8 "}, {"rows insert 2", "6 "}, {"clear A1", " 8"},
			{"replace 6 1 A1:A2", "1 8"}, {"move A1 B1", " 8"}, {"set A1 3\nset A2 4", "3 4"},
		} {
			g, err := ledHistory(t, two, first, c.line).Without(0)
			if err != nil {
				t.Errorf("%s, without %s: %v", c.line, first, err)
				continue
			}
			if s := columnOf(g.Now(), "one", 1, 1, 2); s != "5 7" {
				t.Errorf("%s, without %s: one has %q", c.line, first, s)
			}
			if s := columnOf(g.Now(), "two", 1, 1, 2); s != c.two {
				t.Errorf("%s, without %s: two has %q, want %q", c.line, first, s, c.two)
			}
		}
	}
	// Conditions name columns that the first sheet there has not.
	const others = "sheet add one\nsheet add two\nset one!A1 cost one!A2 7 one!A3 8 two!A1 price two!A2 6 two!A3 9"
	for _, line := range []string{"filter 'price > 7'", "filter 'A > 7'", "filter two 'price > 7'\nfilter --clear price\nfilter 'price > 7'", "filter two!A1:A3 'price > 7'\nfilter --off\nfilter 'price > 7'"} {
		g, err := ledHistory(t, others, "sheet move two --first", line).Without(0)
		if err != nil {
			t.Errorf("%s: %v", line, err)
			continue
		}
		c, err := g.Now().Run(sheets.Cmd("filter", "two"), sheets.Cmd("filter", "one"))
		if err != nil {
			t.Fatal(err)
		}
		if a, b := c.Said[0].Text, c.Said[1].Text; !strings.Contains(a, "two!A1:A3: 1 of 2 rows shown") || !strings.Contains(b, "has no filter") {
			t.Errorf("%s: it is about another sheet:\n%s%s", line, a, b)
		}
	}
	// A sheet put before them all, and those that find their sheets by themselves.
	if g, err := ledHistory(t, two, "sheet add New --before one", "set A1 99").Without(0); err == nil {
		t.Errorf("a cell of a sheet that is not there: %v", g.Changes()[1].Commands)
	}
	h := ledHistory(t, two, "sheet move two --first")
	c, err := h.Now().Run(sheets.Command{Words: []string{"script"}, Input: `workbook.getWorksheets()[0].getRange("A1").setValue(1)`})
	if err != nil {
		t.Fatal(err)
	}
	if h, err = h.Then(c); err != nil {
		t.Fatal(err)
	}
	if _, err := h.Without(0); err == nil {
		t.Error("a script went on where the sheets stand otherwise")
	}
}
