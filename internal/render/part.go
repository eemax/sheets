package render

import (
	"github.com/eemax/sheets/internal/formula"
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

// maxReads is how many cells the formulas of a picture may read before all of
// the workbook is opened to compute them.
const maxReads = 20000

// rowsRead lists the rows that computing the formulas drawn without a result
// reads, and what those read in turn, with the rows drawn. ok is false where
// that cannot be told from the formulas, or is much.
func rowsRead(wb *grid.Workbook, gs *grid.Sheet, drawn grid.Range) (rows xlsx.SheetRows, ok bool) {
	rows = xlsx.SheetRows{}
	addDrawn(rows, gs, drawn)
	type at struct {
		sheet    *grid.Sheet
		row, col int
	}
	var todo []at
	gs.Each(drawn, func(r, c int, cell *grid.Cell) {
		if computes(cell) {
			todo = append(todo, at{gs, r, c})
		}
	})
	if len(todo) == 0 {
		return rows, true
	}
	for _, s := range wb.Sheets {
		if len(s.Arrays) > 0 || len(s.WhatIf) > 0 {
			return nil, false // cells filled by a formula that stands elsewhere
		}
	}
	seen, reads := map[at]bool{}, 0
	for len(todo) > 0 {
		a := todo[len(todo)-1]
		todo = todo[:len(todo)-1]
		cell := a.sheet.At(a.row, a.col)
		if seen[a] || cell == nil || cell.Formula == "" {
			continue
		}
		seen[a] = true
		if cell.Shared {
			return nil, false // its text stands with another cell
		}
		d := formula.DepsOf(cell.Formula)
		if d.Volatile || d.External || d.Multi || d.Between || len(d.Names)+len(d.Scoped)+len(d.Tables)+len(d.Spans)+len(d.Stretches)+len(d.Joins) > 0 {
			return nil, false
		}
		for _, ref := range d.Refs {
			s, r := a.sheet, ref.Range
			if ref.Sheet != "" {
				if s = wb.Sheet(ref.Sheet); s == nil {
					return nil, false
				}
			}
			if reads += r.Rows() * r.Cols(); reads > maxReads {
				return nil, false
			}
			rows.Add(s.Name, r.R1, r.R2)
			s.Each(r, func(row, col int, c *grid.Cell) {
				if c.Formula != "" {
					todo = append(todo, at{s, row, col})
				}
			})
		}
	}
	return rows, true
}

// addDrawn adds the rows drawn, and two on either side for the borders cells
// share.
func addDrawn(rows xlsx.SheetRows, gs *grid.Sheet, drawn grid.Range) {
	rows.Add(gs.Name, max(drawn.R1-2, 1), drawn.R2+2)
}

// computes tells a formula whose result the picture has to work out: the
// file has none, or an old one.
func computes(c *grid.Cell) bool {
	return c.Formula != "" && (c.Pending || c.Kind == grid.Empty || c.Kind == grid.Text && c.Text == "")
}
