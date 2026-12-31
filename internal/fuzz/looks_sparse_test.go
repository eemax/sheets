package fuzz

import (
	"github.com/eemax/sheets/internal/grid"
	"testing"
)

func TestDifferentLookAtTheCorner(t *testing.T) {
	a, b := newSheetLook(), newSheetLook()
	n := lookOf{look: look{num: "0.0"}}
	a.cols[grid.MaxCols], b.cols[grid.MaxCols] = n, n
	a.put(grid.MaxRows, grid.MaxCols, n)
	if r, c := differentLook(a, b); r != 0 || c != 0 {
		t.Fatalf("same default at corner: %d %d", r, c)
	}
	b.put(grid.MaxRows, grid.MaxCols, lookOf{})
	a.put(10, 7, n)
	b.put(10, 3, n)
	if r, c := differentLook(a, b); r != 10 || c != 3 {
		t.Fatalf("first difference at %d %d", r, c)
	}
}
