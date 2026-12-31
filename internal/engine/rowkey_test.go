package engine

import (
	"math"
	"testing"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

func TestUniqueRowKey(t *testing.T) {
	// A NUL followed by the old type tag of a text must not be
	// mistaken for the end of a field. Try columns as well as rows.
	b := newBook(map[string]any{
		"A1": "x\x00\x02y", "B1": "z",
		"A2": "x", "B2": "y\x00\x02z",
		"A3": "X", "B3": "Y\x00\x02Z",
		"C1": .3, "C2": math.Nextafter(.3, 1), "C3": .3,
		"D1": 1, "D2": "1", "D3": true, "D4": 0, "D5": false, "D6": "",
		"D7": "#N/A", "D8": "#DIV/0!", "D9": "#N/A",
		"E1": "ß", "E2": "ss", "E3": "SS",
	})
	b.arrays["Sheet1!Z1"] = Area{1, 26, 1, 26}
	e := New(b)
	for expr, want := range map[string]string{
		"ROWS(UNIQUE(A1:B3))":                    "2",
		"ROWS(UNIQUE(A1:B3,,TRUE))":              "1",
		"COLUMNS(UNIQUE(TRANSPOSE(A1:B3),TRUE))": "2",
		"ROWS(UNIQUE(C1:C3))":                    "2",
		"ROWS(GROUPBY(C1:C3,{1;2;3},SUM,0,0))":   "2",
		"ROWS(UNIQUE(D1:D10))":                   "9",
		"ROWS(UNIQUE(E1:E3))":                    "1",
		"ROWS(GROUPBY(E1:E3,{1;2;3},SUM,0,0))":   "1",
	} {
		if got := show(e.Eval("Sheet1", 1, 26, formula.FromFile(formula.ToFile(expr)))); got != want {
			t.Errorf("%s = %s; want %s", expr, got, want)
		}
	}
}

func TestCellKeys(t *testing.T) {
	text := func(s string) *grid.Cell { return &grid.Cell{Kind: grid.Text, Text: s} }
	number := func(x float64) *grid.Cell { return &grid.Cell{Kind: grid.Number, Num: x} }
	for _, c := range []struct {
		a, b  *grid.Cell
		equal bool
	}{
		{nil, &grid.Cell{}, true},
		{nil, text(""), false},
		{text("#N/A"), &grid.Cell{Kind: grid.Error, Text: "#N/A"}, false},
		{text("²"), text("2\x01"), false},
		{text("A"), text("Ａ"), false}, // system-dependent, so don't delete
		{text("É"), text("e\u0301"), true},
		{text("straße"), text("STRASSE"), true},
		{number(math.Copysign(0, -1)), number(0), true},
		{number(.3), number(math.Nextafter(.3, 1)), false},
	} {
		if (CellKey(c.a) == CellKey(c.b)) != c.equal {
			t.Errorf("%+v, %+v: want equal %v", c.a, c.b, c.equal)
		}
	}
}
