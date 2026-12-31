package input

import (
	"encoding/json"
	"math"
	"strconv"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// Keep every bit while reading a CSV. Only on entry into a workbook is a
// number too small for Excel, however it reached the editor.
func TestTinyInBook(t *testing.T) {
	for _, x := range []struct{ n, want float64 }{
		{math.SmallestNonzeroFloat64, 0},
		{-1e-308, 0},
		{0x1p-1022, 0}, // cut to 15 digits, this too falls below 2^-1022
		{2.22507385850721e-308, 2.22507385850721e-308},
		{-2.2251e-308, -2.2251e-308},
	} {
		n, want := x.n, x.want
		s := strconv.FormatFloat(n, 'g', -1, 64)
		for _, v := range []Value{Parse(s, false), FromJSON(json.Number(s), false), FromJSON(n, false)} {
			if got := v.InBook(); v.Kind != grid.Number || v.Num != n || got.Kind != grid.Number || got.Num != want {
				t.Errorf("%s: parsed %+v, in book %+v; want %g", s, v, got, want)
			}
		}
		if v := Parse(s, true).InBook(); v.Kind != grid.Text || v.Text != s {
			t.Errorf("raw %s became %+v", s, v)
		}
	}
}
