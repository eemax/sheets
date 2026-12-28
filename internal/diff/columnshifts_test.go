package diff

import (
	"reflect"
	"testing"
)

// A column inserted between the columns a formula column reads: Excel
// rewrites =B2*C2 to =B2*D2, so the formulas' relative reads change. The column
// is known by its heading, with the option or without.
func TestColumnShifts(t *testing.T) {
	before := [][]any{
		{"Region", "Units", "Price", "Revenue"},
		{"North", 5, 30, "=B2*C2"},
		{"South", 7, 20, "=B3*C3"},
		{"East", 3, 50, "=B4*C4"},
		{"Total", "", "", "=SUM(D2:D4)"},
	}
	after := [][]any{
		{"Region", "Units", "Discount", "Price", "Revenue"},
		{"North", 5, 0, 30, "=B2*D2"},
		{"South", 7, 0, 20, "=B3*D3"},
		{"East", 3, 0, 50, "=B4*D4"},
		{"Total", "", "", "", "=SUM(E2:E4)"},
	}
	pairs := func(opts Options) []Pair {
		return Align(book("Data", before), book("Data", after), opts).Sheets[0].Cols
	}
	want := []Pair{{1, 1}, {2, 2}, {0, 3}, {3, 4}, {4, 5}}
	if got := pairs(Options{}); !reflect.DeepEqual(got, want) {
		t.Errorf("without the option: %v", got)
	}
	if got := pairs(Options{ColumnShifts: true}); !reflect.DeepEqual(got, want) {
		t.Errorf("columns %v, want %v", got, want)
	}
	// Its rows still pair in place.
	al := Align(book("Data", before), book("Data", after), Options{ColumnShifts: true})
	for _, p := range al.Sheets[0].Rows {
		if p.Old != p.New {
			t.Errorf("rows %v", al.Sheets[0].Rows)
			break
		}
	}
	// A column whose formulas do another thing (+ for *) is the old one still,
	// its formulas changed; under another heading it is not.
	changed := [][]any{
		after[0],
		{"North", 5, 0, 30, "=B2+D2"},
		{"South", 7, 0, 20, "=B3+D3"},
		{"East", 3, 0, 50, "=B4+D4"},
		after[4],
	}
	if got := Align(book("Data", before), book("Data", changed), Options{ColumnShifts: true}).Sheets[0].Cols; !reflect.DeepEqual(got, want) {
		t.Errorf("a column with its formulas changed: %v, want %v", got, want)
	}
	changed[0] = []any{"Region", "Units", "Discount", "Price", "Sum"}
	if got := Align(book("Data", before), book("Data", changed), Options{ColumnShifts: true}).Sheets[0].Cols; reflect.DeepEqual(got, want) {
		t.Errorf("a column of another formula and heading paired as the same: %v", got)
	}
}

// A relative pattern that stayed the same can be an edit: copying E3
// one column left is not how Excel rewrites it for the deletion of C.
// A formula left of the deletion and one on an earlier sheet follow it too.
func TestDiffColumnReferences(t *testing.T) {
	before := book("First", [][]any{{"Cost", "=Data!$D$2"}},
		"Data", [][]any{
			{"Code", "Units", "Fee", "Price", "Product", "Label"},
			{"=D2", 4, 2, 6, "=B2*D2", `="D2"&D2`},
			{6, 6, 3, 8, "=B3*D3", `="D3"&D3`},
		})
	after := book("First", [][]any{{"Cost", "=Data!$C$2"}},
		"Data", [][]any{
			{"Code", "Units", "Price", "Product", "Label"},
			{"=C2", 4, 6, "=B2*C2", `="D2"&C2`},
			{6, 6, 8, "=A3*C3", `="C3"&C3`},
		})
	opts := Options{Moves: true, ColumnShifts: true, LostRefs: true}
	check := func(got Result, want ...Change) {
		t.Helper()
		if len(got.Sheets) != 1 || got.Sheets[0].Name != "Data" || !reflect.DeepEqual(got.Sheets[0].Cells, want) {
			t.Errorf("%+v, want %v", got.Sheets, want)
		}
	}
	check(Workbooks(before, after, opts),
		Change{Cell: "D3", OldCell: "E3", Old: "=B3*D3", New: "=A3*C3"},
		Change{Cell: "E3", OldCell: "F3", Old: `="D3"&D3`, New: `="C3"&C3`})
	check(Workbooks(after, before, opts),
		Change{Cell: "E3", OldCell: "D3", Old: "=A3*C3", New: "=B3*D3"},
		Change{Cell: "F3", OldCell: "E3", Old: `="C3"&C3`, New: `="D3"&D3`})
}
