package engine

import (
	"reflect"
	"testing"
)

type oneSheet struct {
	t       *testing.T
	formula string // of B1
}

func (b oneSheet) Cell(sheet string, row, col int) (Value, string) {
	if row == 1 && col == 2 {
		return Value{}, b.formula
	}
	return Value{Kind: Number, Num: float64(row)}, ""
}

func (b oneSheet) Extent(sheet string) (int, int, bool) {
	b.t.Errorf("the extent of %s was asked for", sheet)
	return 0, 0, false
}

func (oneSheet) HasSheet(sheet string) bool         { return sheet == "Data" }
func (oneSheet) Name(string, string) (string, bool) { return "", false }

// A reference with a sheet's name asks whether there is such a sheet, not how far its cells
// reach: that goes through all of them, and there may be such a reference in every row.
func TestSheetWithoutItsExtent(t *testing.T) {
	for f, want := range map[string]Value{
		"Data!A3+1": {Kind: Number, Num: 4},
		"None!A3+1": errv(ErrRef),
	} {
		if v := New(oneSheet{t, f}).Compute("Data", 1, 2); !reflect.DeepEqual(v, want) {
			t.Errorf("=%s: %+v, not %+v", f, v, want)
		}
	}
}
