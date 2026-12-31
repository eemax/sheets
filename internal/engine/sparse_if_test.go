package engine

import (
	"strconv"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestSparseConditional(t *testing.T) {
	b := &sparseBook{
		mapBook: newBook(map[string]any{
			"C1": 1e20, "D1": -1e20, "C2": 3, "D2": 7,
			"F10": true, "C11": "", "E90": "=1+1", "XFD1048576": 5,
		}),
		places: [][2]int{{1, 3}, {1, 4}, {2, 3}, {2, 4}, {10, 6}, {11, 3}, {90, 5}, {grid.MaxRows, grid.MaxCols}},
	}
	e := New(b)
	const size = (grid.MaxCols - 2) * grid.MaxRows
	for _, tc := range []struct{ f, want string }{
		{"COUNTIF(C:XFD,5)", "1"},
		{`COUNTIF(C:XFD,"")`, strconv.Itoa(size - 7)},
		{`COUNTIF(C:XFD,"=")`, strconv.Itoa(size - 8)},
		{`COUNTIF(C:XFD,"<>5")`, strconv.Itoa(size - 1)},
		{`COUNTIF(C:XFD,"<>")`, "8"},
		{`COUNTIF(C:XFD,"*")`, "1"},
		{"COUNTIF(C:XFD,2)", "1"},
		{`SUMIF(C:XFD,"<>0")`, "17"}, // row order matters
		{"SUMIF(C:XFD,3,D1)", "7"},   // stretch a one-cell target
		{"SUMIF(C:XFD,5,D1)", "0"},   // off the edge
		{`COUNTIFS(C:XFC,3,D:XFD,7)`, "1"},
		{"OR(C:XFD)", "TRUE"},
		{"OR(G:XFC)", ErrValue},
		{"AND(C:XFD)", "TRUE"},
		{"XOR(C:XFD)", "TRUE"},
	} {
		b.reads = 0
		before := e.Work()
		v := e.Eval("Sheet1", 2, 2, tc.f)
		if got := show(v); got != tc.want || e.Work()-before > 100 {
			t.Errorf("%s gave %s, want %s; work %d", tc.f, got, tc.want, e.Work()-before)
		}
	}
}

func TestSparseConditionalOrder(t *testing.T) {
	b := &sparseBook{
		mapBook: newBook(map[string]any{"C1": 5, "D1": "#N/A", "C2": "=C2", "XFD1048576": 1}),
		places:  [][2]int{{1, 3}, {1, 4}, {2, 3}, {grid.MaxRows, grid.MaxCols}},
	}
	e := New(b)
	for _, f := range []string{"SUMIF(C:XFD,5,D1)", "OR(C:XFD)"} {
		if v := e.Eval("Sheet1", 2, 2, f); show(v) != ErrNA || e.Cycle {
			t.Fatalf("%s read past the first error: %s, cycle %v", f, show(v), e.Cycle)
		}
	}
	b.cells["Sheet1!C1"] = Unknown("unread")
	for _, f := range []string{`COUNTIF(C:XFD,"")`, "SUMIF(C:XFD,1)", "OR(C:XFD)"} {
		e.Reset()
		if v := e.Eval("Sheet1", 2, 2, f); v.Why() != "unread" {
			t.Errorf("%s swallowed an unknown: %s", f, show(v))
		}
	}
}

func TestSparseConditionalAsPlain(t *testing.T) {
	b := &sparseBook{mapBook: newBook(nil)}
	for i := 1; i <= 16; i++ {
		b.cells["Sheet1!C"+strconv.Itoa(3*i)] = num(float64(i))
		b.places = append(b.places, [2]int{3 * i, 3})
	}
	b.cells["Sheet1!D49"] = num(9)
	b.places = append(b.places, [2]int{49, 4})
	quick, plain := New(b), New(b.mapBook)
	plain.Plain = true
	for _, f := range []string{
		`COUNTIF(C1:C40,"")`, `COUNTIF(C1:C80,"")`, `COUNTIF(C:C,"")`, `COUNTIF(C1:C35,"")`,
		`SUMIF(C1:C40,"<>0")`, `SUMIF(C:C,"<>0")`, "SUMIF(C1:C80,16,D2)",
		// A blank in C can match where D has something.
		`SUMIF(C:C,"",D:D)`, `COUNTIFS(C:C,"",D:D,9)`,
		// References whose blanks are significant alongside those
		// that can safely pass over them.
		"OR(C:C)", "LCM(C1:C40)", "CONCAT(C:C)", "SUM(FREQUENCY({2;4},C:C))",
		`TEXTJOIN("-",FALSE,C1:C40)`, `TEXTJOIN("-",TRUE,C1:C40)`,
		`TEXTJOIN(C1:C40,TRUE,"a","b","c")`, `TEXTAFTER("abc",C1:C40)`,
	} {
		b.reads = 0
		got, want := quick.Eval("Sheet1", 1, 1, f), plain.Eval("Sheet1", 1, 1, f)
		if !sameValue(got, want) {
			t.Errorf("%s: %s, plain %s", f, show(got), show(want))
		}
	}
}

func TestSparseEmptyWatch(t *testing.T) {
	b := &sparseBook{mapBook: newBook(nil)}
	for _, f := range []string{"COUNTIF(C1:XFC1000000,5)", "OR(C1:XFC1000000)"} {
		e := New(b)
		calls := 0
		e.Watch = func() bool {
			calls++
			return calls > 1
		}
		if v := e.Eval("Sheet1", 1, 1, f); v.Why() != OutOfTime || b.reads != 0 {
			t.Errorf("%s: %s after %d reads", f, show(v), b.reads)
		}
	}
}
