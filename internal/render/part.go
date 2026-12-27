package render

import (
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// partFrom is the size of a file from which only the rows a picture needs are
// opened for it.
const partFrom = 256 << 10

// opening says how much of a file to open, whatever its size.
type opening uint8

const (
	openBySize opening = iota
	openAll
	openPart
)

func addDrawn(rows xlsx.SheetRows, gs *grid.Sheet, drawn grid.Range) {
	rows.Add(gs.Name, max(drawn.R1-2, 1), drawn.R2+2)
}
