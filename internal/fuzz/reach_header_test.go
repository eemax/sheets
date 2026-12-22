package fuzz

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// A header that gives its name to one left of it takes the first number
// free, as Excel has it, and nothing else.
func TestNumberedHeader(t *testing.T) {
	text := func(s string) grid.Cell { return grid.Cell{Kind: grid.Text, Text: s} }
	for _, c := range []struct {
		heads []string
		col   int // the header looked at, from 1
		was   string
		want  bool
	}{
		{[]string{"Item", "Price", "Price2"}, 3, "Price", true},
		{[]string{"Item", "price", "Price2"}, 3, "Price", true},
		{[]string{"Price2", "Price", "Price3"}, 3, "Price", true},
		{[]string{"Item", "Price", "Price3"}, 3, "Price", false},  // 2 is free
		{[]string{"Item", "Price", "Column3"}, 3, "Price", false}, // what sheets did
		{[]string{"Price2", "Item", "Price"}, 1, "Price", false},  // the left one keeps it
		{[]string{"Item", "Cost", "Price2"}, 3, "Price", false},   // nothing took the name
	} {
		s := grid.NewSheet("Data")
		for i, h := range c.heads {
			s.Set(1, i+1, text(h))
		}
		s.Tables = []grid.NamedTable{{Name: "T", Range: grid.Range{R1: 1, C1: 1, R2: 3, C2: 3}, Columns: c.heads}}
		if got := numberedHeader(s, [2]int{1, c.col}, text(c.was), text(c.heads[c.col-1])); got != c.want {
			t.Errorf("%v, column %d was %q: %v", c.heads, c.col, c.was, got)
		}
	}
}
