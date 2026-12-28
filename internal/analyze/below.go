package analyze

import "github.com/eemax/sheets/internal/grid"

// Below finds the occupied rows in the same columns after a block ends.
// A blank gap cannot tell us whether they belong to the same table. Give
// the span and count, leaving the decision to the person naming the block.
func Below(s *grid.Sheet, block grid.Range) (span grid.Range, count int) {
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
