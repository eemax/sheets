package render

import (
	"math"
	"testing"
)

// Where desktop Excel starts and ends a stacked axis by itself: it looks at where each part
// ends, and at zero only where a part ends near it.
func TestStackedReach(t *testing.T) {
	nan := math.NaN()
	near, small, less := []float64{144, 150, 160}, []float64{3, 4, 2}, []float64{-3, -4, -2}
	below := []float64{-144, -150, -160}
	for _, tt := range []struct {
		name   string
		parts  [][]float64
		lo, hi float64
	}{
		{"large first", [][]float64{near, small}, 135, 165}, {"small first", [][]float64{small, near}, 0, 180},
		{"a loss", [][]float64{near, less}, -20, 180}, {"all below", [][]float64{below, less}, -165, -135}, {"nothing", [][]float64{near, {0, 0, 0}}, 135, 165},
	} {
		g := &plotGroup{kind: "bar", stacked: true}
		for _, p := range tt.parts {
			s := &plotSeries{}
			for _, v := range p {
				s.vals = append(s.vals, datum{num: v})
			}
			g.series = append(g.series, s)
		}
		var r reach
		for i := range near {
			g.stack(i, &r)
		}
		if lo, hi, _ := autoScale(r, nan, nan, 0, 10, false); lo != tt.lo || hi != tt.hi {
			t.Errorf("%s: %v to %v, want %v to %v", tt.name, lo, hi, tt.lo, tt.hi)
		}
	}
}
