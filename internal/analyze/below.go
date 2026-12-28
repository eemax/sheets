package analyze

import "github.com/eemax/sheets/internal/grid"

// Extent is the part of a sheet taken as a table, totals included.
// A rectangular edit or reference takes one block. A reader that can
// take sections separately can also take the blocks under the same header.
type Extent struct {
	grid.Range
	Sections []Region
}

// Extent takes the block alone with nil, or includes its sections among
// the remaining Regions. In either case Below starts after the last taken.
func (r Region) Extent(later []Region) Extent {
	e := Extent{Range: r.Range}
	for _, c := range later {
		if c.Continues != 0 && c.Continues == r.HeaderRow && c.Range.C1 == r.Range.C1 {
			e.Sections = append(e.Sections, c)
			e.Range = e.Range.Union(c.Range)
		}
	}
	return e
}

// Below finds the occupied rows in the same columns after a block ends.
// A blank gap cannot tell us whether they belong to the same table. Give
// the span and count, leaving the decision to the person naming the block.
func (block Extent) Below(s *grid.Sheet) (span grid.Range, count int) {
	span.C1, span.C2 = block.C1, block.C2
	tail := grid.Range{R1: block.R2 + 1, R2: s.Rows(), C1: block.C1, C2: block.C2}
	s.Each(tail, func(row, col int, c *grid.Cell) {
		if span.R2 == row {
			return
		}
		if count == 0 {
			span.R1 = row
		}
		span.R2 = row
		count++
	})
	return
}
