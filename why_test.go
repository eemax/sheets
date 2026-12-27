package sheets

import (
	"fmt"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/testwork"
)

// unknownRows is a workbook of so many rows, each with a formula nobody but Excel
// knows, others on it, and a total.
func unknownRows(t testing.TB, rows int) *Workbook {
	b, err := New("Large.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	var in strings.Builder
	in.WriteString("Nr\tTwice\tCube\tAll\n")
	for i := 2; i <= rows+1; i++ {
		fmt.Fprintf(&in, "%d\t=A%d*2\t=CUBEVALUE(\"x\",A%d)\t=C%d+B%d\n", i, i, i, i, i)
	}
	c, err := b.Run(Command{Words: []string{"write", "S!A1"}, Input: in.String()}, Cmd("set", "F1", "=SUM(D:D)", "F2", fmt.Sprintf("=SUM(D2:D%d)", rows/2), "F3", "=F2+F1", "F4", "=MAX(A:B)"))
	if err != nil {
		t.Fatal(err)
	}
	data, err := c.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	w, err := Open("Large.xlsx", data)
	if err != nil {
		t.Fatal(err)
	}
	return w
}

// Why is answered at once, of 100,000 rows too: whether the cell was asked for
// before or not.
func TestWhyAtOnce(t *testing.T) {
	rows, most := 100000, 5*time.Millisecond
	if raceSlow > 1 {
		rows, most = 2000, time.Second
	}
	w := unknownRows(t, rows)
	const says = "CUBEVALUE is not supported by the sheets calculator"
	ask := func(what, cell, comes string) {
		p, _ := At(cell)
		best := time.Hour
		for range 5 { // a busy machine may stop any one of them
			begun := testwork.CPU()
			why, from := w.Why(p)
			best = min(best, testwork.CPU()-begun)
			if why != says || from.String() != comes {
				t.Fatalf("%s, %s: %q, from %s", what, cell, why, from)
			}
		}
		t.Logf("%s, %s: %v", what, cell, best)
		if best > most {
			t.Errorf("%s, %s took %v", what, cell, best)
		}
	}
	middle := rows / 2
	each := func(what string) {
		ask(what, fmt.Sprintf("S!D%d", middle), fmt.Sprintf("S!C%d", middle))
		ask(what, fmt.Sprintf("S!C%d", middle), fmt.Sprintf("S!C%d", middle))
	}
	totals := func(what string) {
		ask(what, "S!F1", "S!C2")
		ask(what, "S!F2", "S!C2")
		ask(what, "S!F3", "S!C2")
	}
	each("asked first")
	if why, _ := w.Why(Place{"S", middle, 2}); why != "" {
		t.Errorf("a result that is known: %q", why)
	}
	w.Ready()
	each("once ready")
	totals("once ready") // no cell was asked for
	for _, cmd := range []Command{Cmd("set", "S!H1", "5"), Cmd("set", "S!A9", "=1+1"), Cmd("set", "S!H2", "=H1*2")} {
		c, err := w.Run(cmd)
		if err != nil {
			t.Fatal(err)
		}
		w = c.After
		each("after " + cmd.String())
		totals("after " + cmd.String())
	}
	if c := w.Cell(Place{"S", 1, 6}); !c.Unknown {
		t.Fatalf("F1 is %+v", c)
	}
	totals("after Cell")
	each("after Cell")
	if why, _ := w.Why(Place{"S", 4, 6}); why != "" {
		t.Errorf("a result that is known: %q", why)
	}
}
