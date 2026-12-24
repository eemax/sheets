package sheets

import (
	"fmt"
	"runtime"
	"strings"
	"sync"
	"testing"
)

// large is a workbook of 3,200 rows and some 45,000 formulas: 14 to a row, each
// reading the one before it, and a sheet that sums them up.
var large = sync.OnceValues(func() (*Workbook, error) {
	var in strings.Builder
	in.WriteString("Code\tGroup\tPrice")
	for i := range 14 {
		fmt.Fprintf(&in, "\tStep %d", i+1)
	}
	for row := 2; row <= 3201; row++ {
		fmt.Fprintf(&in, "\nP%05d\t%s\t%d.5", row*7919%100000, []string{"Caps", "Bags", "Mugs"}[row%3], row%90)
		for i := range 14 {
			fmt.Fprintf(&in, "\t=ROUND(%s%d*1.0%d,2)", string(rune('C'+i)), row, i%9+1)
		}
	}
	w, err := New("Large.xlsx")
	if err != nil {
		return nil, err
	}
	c, err := w.Run(
		Command{Words: []string{"write", "Prices!A1"}, Input: in.String()},
		Cmd("sheet", "add", "Sum"),
		Cmd("set", "Sum!A1", "Caps", "Sum!B1", `=SUMIF(Prices!B2:B3201,A1,Prices!Q2:Q3201)`, "Sum!A2", "Bags", "Sum!B2", `=SUMIF(Prices!B2:B3201,A2,Prices!Q2:Q3201)`),
	)
	if err != nil {
		return nil, err
	}
	data, err := c.After.Bytes()
	if err != nil {
		return nil, err
	}
	return Open("Large.xlsx", data)
})

func BenchmarkOpen(b *testing.B) {
	w, err := large()
	if err != nil {
		b.Fatal(err)
	}
	data, _ := w.Bytes()
	for b.Loop() {
		w, err := Open("Large.xlsx", data)
		if err != nil {
			b.Fatal(err)
		}
		w.Ready()
	}
}

// One cell typed, and all that moved with it said.
func BenchmarkType(b *testing.B) {
	w, err := large()
	if err != nil {
		b.Fatal(err)
	}
	w.Ready()
	b.ReportAllocs()
	n := 0
	for b.Loop() {
		n++
		c, err := w.Run(Cmd("set", "Prices!C10", []string{"12.5", "13"}[n%2]))
		if err != nil {
			b.Fatal(err)
		}
		if len(c.Cells()) < 15 {
			b.Fatalf("%d cells moved", len(c.Cells()))
		}
	}
}

func BenchmarkEdit(b *testing.B) {
	w, err := large()
	if err != nil {
		b.Fatal(err)
	}
	w.Ready()
	for _, c := range []Command{
		Cmd("sort", "Prices!A2:Q3201", "A"),
		Cmd("style", "Prices!C13", "bold"),
		Cmd("rows", "insert", "Prices!20:21"),
		Cmd("cols", "insert", "Prices!D:D"),
		Cmd("move", "Prices!C13", "Prices!T13"),
		Cmd("sheet", "add", "New"),
	} {
		b.Run(c.Words[0], func(b *testing.B) {
			b.ReportAllocs()
			for b.Loop() {
				if _, err := w.Run(c); err != nil {
					b.Fatal(err)
				}
			}
		})
	}
}

// A program keeps every version there was: one after a typed cell weighs little
// more than the cell.
func TestHistoryMemory(t *testing.T) {
	if testing.Short() {
		t.Skip("a large workbook")
	}
	if raceSlow > 1 {
		t.Skip("it measures memory, which the race detector takes for itself: the plain run does")
	}
	w, err := large()
	if err != nil {
		t.Fatal(err)
	}
	w.Ready()
	heap := func() float64 {
		runtime.GC()
		runtime.GC()
		var m runtime.MemStats
		runtime.ReadMemStats(&m)
		return float64(m.HeapAlloc) / 1e6
	}
	first := heap()
	versions := []*Workbook{w}
	for i := range 120 {
		c, err := w.Run(Cmd("set", Place{"Prices", 5 + i, 3}.String(), "2.5"))
		if err != nil {
			t.Fatal(err)
		}
		c.After.Cell(Place{"Sum", 1, 2})
		w = c.After
		versions = append(versions, w)
	}
	now := heap()
	t.Logf("%.0f MB, and %.0f with 120 versions more", first, now)
	if now-first > 80 {
		t.Errorf("120 typed cells take %.0f MB", now-first)
	}
	if got := versions[100].Cell(Place{"Prices", 104, 3}); got.Number != 2.5 {
		t.Errorf("version 100 has %v typed last", got)
	}
	if got, was := versions[100].Cell(Place{"Prices", 105, 3}), versions[0].Cell(Place{"Prices", 105, 3}); got != was {
		t.Errorf("version 100 has %v where nothing was typed yet, not %v", got, was)
	}
}
