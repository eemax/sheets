package sheets

import (
	"strings"
	"testing"
)

// A formula sorted with its row is led to what it reads there, also one that reads
// the rows below, of a column filled alike: by the sort, back over it, past rows put
// in, and from a history to the same without the sort or without what came before it.
func TestFormulaSortedWithItsRow(t *testing.T) {
	blank, err := New("book.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	w, err := blank.Run(Command{Words: []string{"write", "S!A1"}, Input: "name\tprice\tnext\tall\n" +
		"dun\t4\t=B2-B3\t=B2/SUM($B$2:$B$6)\nash\t1\t=B3-B4\t=B3/SUM($B$2:$B$6)\ncob\t3\t=B4-B5\t=B4/SUM($B$2:$B$6)\nelm\t5\t=B5-B6\t=B5/SUM($B$2:$B$6)\nbay\t2\t=B6-B7\t=B6/SUM($B$2:$B$6)\n"})
	if err != nil {
		t.Fatal(err)
	}
	h := NewHistory(w.After)
	for _, cmd := range []Command{Cmd("rows", "insert", "S!1", "-n", "2"), Cmd("sort", "S!A4:D8", "B"), Cmd("rows", "insert", "S!3")} {
		c, err := h.Now().Run(cmd)
		if err != nil {
			t.Fatal(err)
		}
		if h, err = h.Then(c); err != nil {
			t.Fatal(err)
		}
	}
	hold := func(what string, way Way, from, to *Workbook) {
		t.Helper()
		n, below := 0, 0
		for p, c := range from.Cells(from.Used("S")) {
			q, ok := way.To(p)
			if c.Formula == "" || !ok {
				continue
			}
			n++
			if !strings.Contains(c.Formula, "SUM") {
				below++
			}
			if got, want := way.Formula(c.Formula, p), to.Cell(q).Formula; got != want {
				t.Errorf("%s: %v %s is led to %v: %s, where %s stands", what, p, c.Formula, q, got, want)
			}
		}
		if n != 10 || below != 5 {
			t.Errorf("%s: %d formulas led, %d that read the row below", what, n, below)
		}
	}
	for i, c := range h.Changes() {
		what := strings.Join(c.Commands[0].Words, " ")
		hold(what, c.Way, c.Before, c.After)
		hold(what+", back", c.Way.Back(), c.After, c.Before)
		out, err := h.Without(i)
		if err != nil {
			t.Fatal(err)
		}
		hold("to without "+what, h.WayTo(out), h.Now(), out.Now())
		hold("from without "+what, out.WayTo(h), out.Now(), h.Now())
	}
}
