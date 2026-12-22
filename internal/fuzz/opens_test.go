package fuzz

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// TestCheckSpills: a #SPILL! with nothing seen in its way is a finding, an
// empty text there being one; one with a value, a formula or a merge is not.
func TestCheckSpills(t *testing.T) {
	for name, c := range map[string]struct {
		in    *grid.Cell
		merge bool
		found bool
	}{
		"nothing":       {nil, false, true},
		"an empty text": {&grid.Cell{Kind: grid.Text}, false, true},
		"a value":       {&grid.Cell{Kind: grid.Number, Num: 1}, false, false},
		"a formula":     {&grid.Cell{Kind: grid.Text, Formula: `""`}, false, false},
		"a merge":       {nil, true, false},
	} {
		s := &grid.Sheet{Name: "S", Spills: []grid.Range{{R1: 1, C1: 1, R2: 1, C2: 1}}}
		s.Set(1, 1, grid.Cell{Kind: grid.Error, Text: "#SPILL!", Formula: "SEQUENCE(3)"})
		if c.in != nil {
			s.Set(3, 1, *c.in)
		}
		if c.merge {
			s.Merges = []grid.Range{{R1: 2, C1: 1, R2: 2, C2: 2}}
		}
		n, vs := checkSpills(&grid.Workbook{Sheets: []*grid.Sheet{s}})
		if n != 1 || (len(vs) > 0) != c.found {
			t.Errorf("%s: %d judged, found %v", name, n, vs)
		}
		if c.found && len(vs) > 0 && !strings.Contains(vs[0].detail, "over A1:A3") {
			t.Errorf("%s: %s", name, vs[0].detail)
		}
	}
}

// TestCheckSpillsPassedOn: a #SPILL! read from another array's anchor is
// that array's, and only the one blocked is judged.
func TestCheckSpillsPassedOn(t *testing.T) {
	s := &grid.Sheet{Name: "S", Spills: []grid.Range{{R1: 1, C1: 1, R2: 1, C2: 1}, {R1: 1, C1: 3, R2: 1, C2: 3}}}
	s.Set(1, 1, grid.Cell{Kind: grid.Error, Text: "#SPILL!", Formula: "SEQUENCE(3)"})
	s.Set(2, 1, grid.Cell{Kind: grid.Number, Num: 1})
	s.Set(1, 3, grid.Cell{Kind: grid.Error, Text: "#SPILL!", Formula: "SUM(IF(A1:A2>0,A1:A2))"})
	if n, vs := checkSpills(&grid.Workbook{Sheets: []*grid.Sheet{s}}); n != 1 || len(vs) != 0 {
		t.Errorf("%d judged, found %v; want 1 and none", n, vs)
	}
}
