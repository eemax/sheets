package cli

import (
	"slices"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/query"
	"github.com/eemax/sheets/internal/xlsx"
)

// Only other chart additions share this editor. The data and tables stay
// put, but the next line needs to see where every earlier chart went.
// Keep that beside the workbook: its sheets can be shared by other readers.
type chartRun struct {
	added  xlsx.ChartRun
	tables []*query.Table
	ranges map[string]*query.Table
	sheets map[string]*chartPlaces
}

func (r *editRun) AddChart(spec book.ChartSpec) error {
	if err := r.charts.added.Add(r.Editor, spec); err != nil {
		return err
	}
	if r.left > 1 {
		s := r.Workbook().Sheet(spec.Sheet)
		row, col, _ := grid.ParseCell(spec.Anchor)
		on := r.Spans(s.Name, row, col, int(spec.Width), int(spec.Height))
		r.charts.places(s).add(spec.Anchor, on)
	}
	return nil
}

func (a *app) places(s *grid.Sheet) *chartPlaces {
	if a.runEd == nil {
		return nil
	}
	return a.runEd.charts.places(s)
}

func (r *chartRun) places(s *grid.Sheet) *chartPlaces {
	if r.sheets == nil {
		r.sheets = make(map[string]*chartPlaces)
	}
	p := r.sheets[s.Name]
	if p == nil {
		p = &chartPlaces{bands: make(map[int][]int)}
		// New one-cell anchors stand after the earlier ones, but before
		// two-cell anchors. Only when the order is append-only can the
		// same search safely skip to the last place it found.
		if !slices.ContainsFunc(s.Charts, func(c grid.Chart) bool { return c.To != "" }) {
			p.last = make(map[chartSlot]chartStart)
		}
		r.sheets[s.Name] = p
	}
	return p
}

type chartSlot struct {
	table         grid.Range
	width, height int
}
type chartStart struct {
	row, col int
	under    bool
}
type placedChart struct {
	anchor string
	on     grid.Range
}
type chartPlaces struct {
	last   map[chartSlot]chartStart
	charts []placedChart
	bands  map[int][]int
}

const chartBand = 64 // rows

func (p *chartPlaces) add(anchor string, on grid.Range) {
	i := len(p.charts)
	p.charts = append(p.charts, placedChart{anchor, on})
	for b := on.R1 / chartBand; b <= on.R2/chartBand; b++ {
		p.bands[b] = append(p.bands[b], i)
	}
}

// over is chartOver including the charts not saved yet. The first in
// drawing order wins, not necessarily the one in the first band.
func (p *chartPlaces) over(s *grid.Sheet, on grid.Range, spans spanner) (grid.Chart, int, bool) {
	c, end, over := chartOver(s, on, spans)
	if p == nil || over && c.To == "" {
		return c, end, over
	}
	best := len(p.charts)
	for b := on.R1 / chartBand; b <= on.R2/chartBand; b++ {
		for _, i := range p.bands[b] {
			if i >= best {
				break
			}
			if !p.charts[i].on.Intersect(on).Empty() {
				best = i
				break
			}
		}
	}
	if best == len(p.charts) {
		return c, end, over
	}
	found := p.charts[best]
	return grid.Chart{Anchor: found.anchor}, found.on.R2, true
}
