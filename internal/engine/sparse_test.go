package engine

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// A sheet with only these cells present, in reading order. End a dense
// walk early: the rectangle between its corners has 17 billion cells.
type sparseBook struct {
	*mapBook
	places [][2]int
	reads  int
}

func (b *sparseBook) Cell(sheet string, r, col int) (Value, string) {
	b.reads++
	if b.reads > 100 {
		panic("read the empty rectangle")
	}
	return b.mapBook.Cell(sheet, r, col)
}

func (b *sparseBook) EachPresent(sheet string, a Area, visit func(row, col int) bool) bool {
	for _, p := range b.places {
		r, col := p[0], p[1]
		if r >= a.R1 && r <= a.R2 && col >= a.C1 && col <= a.C2 && !visit(r, col) {
			break
		}
	}
	return true
}

func TestSparseAggregates(t *testing.T) {
	b := &sparseBook{
		mapBook: newBook(map[string]any{
			"A1": 1, "C1": 1e20, "D1": -1e20, "C2": 3,
			"F10": true, "C11": "text", "E90": "=A1+1", "XFD1048576": 5,
		}),
		places: [][2]int{{1, 1}, {1, 3}, {1, 4}, {2, 3}, {10, 6}, {11, 3}, {90, 5}, {grid.MaxRows, grid.MaxCols}},
	}
	e := New(b)
	for _, tc := range []struct{ f, want string }{
		{"SUM(C:XFD)", "10"}, // not column order, which loses the 3
		{"SUM(XFD:XFD)", "5"},
		{"SUM(C:XFC)", "5"},
		{"SUM(C:XFD,TRUE,A1)", "12"},
		{"SUM((C:D,E:XFD))", "10"},
		{"AVERAGE(C:XFD)", "2"},
		{"COUNT(C:XFD)", "5"},
		{"COUNTA(C:XFD)", "7"},
		{"MAX(C:XFD)", "1E+20"},
	} {
		b.reads = 0
		before := e.Work()
		v := e.Eval("Sheet1", 2, 2, tc.f)
		if got := show(v); got != tc.want || e.Work()-before > 100 {
			t.Errorf("%s gave %s, want %s; work %d", tc.f, got, tc.want, e.Work()-before)
		}
	}
}

func TestSparseReadOrder(t *testing.T) {
	b := &sparseBook{
		mapBook: newBook(map[string]any{"D1": "#N/A", "C2": "=C2", "XFD1048576": 5}),
		places:  [][2]int{{1, 4}, {2, 3}, {grid.MaxRows, grid.MaxCols}},
	}
	e := New(b)
	for _, f := range []string{"SUM(C:XFD)", "SUM((C:D,XFD:XFD),1)"} {
		if v := e.Eval("Sheet1", 2, 2, f); show(v) != ErrNA || e.Cycle {
			t.Errorf("%s gave %s, cycle %v; want the first error alone", f, show(v), e.Cycle)
		}
	}
	e.Reset()
	b.cells["Sheet1!D1"] = Unknown("unread")
	if v := e.Eval("Sheet1", 2, 2, "IFERROR(SUM(C:XFD),0)"); !unknownValue(v) || v.Why() != "unread" {
		t.Errorf("unknown swallowed: %s", show(v))
	}
}

func TestSparseAsPlain(t *testing.T) {
	b := &sparseBook{
		mapBook: newBook(map[string]any{"A1": 1, "B2": true, "C5": "", "B8": "=SEQUENCE(3)", "D42": -5, "B70": 0.1}),
		places:  [][2]int{{1, 1}, {2, 2}, {5, 3}, {8, 2}, {9, 2}, {10, 2}, {42, 4}, {70, 2}},
	}
	b.arrays["Sheet1!B8"] = Area{8, 2, 10, 2}
	quick, plain := New(b), New(b.mapBook)
	plain.Plain = true
	for _, f := range []string{
		"SUM(A1:D40)", "SUM(A:D)", "SUM((B:B,B:D),TRUE,9)", "AVERAGE(A:D)", "MAX(A:D)", "MIN(A:D)",
		"COUNT(A:D)", "COUNTA(A:D)", "COUNTBLANK(A:D)", "MEDIAN(A:D)", "SUMSQ(A:D)",
		"SUM(B:B)", "SUM(B1:B50)", "SUM(B:B)", "SUM(A:D,0.2,-0.3)",
	} {
		b.reads = 0
		got, want := quick.Eval("Sheet1", 2, 6, f), plain.Eval("Sheet1", 2, 6, f)
		if !sameValue(got, want) {
			t.Errorf("%s: %s, plain %s", f, show(got), show(want))
		}
	}
}
