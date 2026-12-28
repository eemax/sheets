package xlsx

import (
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// ReportReads tracks the cells a batch has promised to report as they were
// on an earlier line. A later value edit can share the calculation only if
// it leaves those cells and their inputs alone.
type ReportReads struct {
	rs    *resolver
	cells map[cellKey]bool
	any   bool
}

func (r *ReportReads) Pending() bool { return r.rs != nil }

// Reaches reports whether a write could change an earlier answer.
func (r *ReportReads) Reaches(sheet string, area grid.Range) bool {
	if r.any || r.cells == nil {
		return r.any
	}
	key := strings.ToLower(sheet)
	for row := area.R1; row <= area.R2; row++ {
		for col := area.C1; col <= area.C2; col++ {
			if r.cells[cellKey{key, row, col}] {
				return true
			}
		}
	}
	return false
}

// Watch records a formula that will be reported after saving. Follow
// names and existing formulas with the recalculation resolver. If the
// references are uncertain or too large, return false: don't follow an
// earlier formula with this one (it may spill onto an input), or this one
// with another value edit.
func (r *ReportReads) Watch(wb *grid.Workbook, sheet string, at grid.Range, f string) bool {
	if r.rs == nil {
		r.rs = wbResolver(wb)
		// Even a short formula may refer to the last row of a sheet.
		r.cells = make(map[cellKey]bool)
	}
	if r.any {
		return false
	}
	// Bound the work per formula, not the height of the column.
	// A short formula can still read a whole sheet, or a long chain.
	placeholder := formula.HasRowPlaceholder(f)
	for row := at.R1; row <= at.R2; row++ {
		for col := at.C1; col <= at.C2; col++ {
			if (row+col)%256 == 0 {
				work.Poll()
			}
			left := 1024
			text := f
			if placeholder {
				text = formula.FillRow(f, row)
			} else if row != at.R1 || col != at.C1 {
				text = formula.Shift(f, row-at.R1, col-at.C1)
			}
			if row == at.R1 && col == at.C1 {
				// A name may stand for an array even where the text
				// alone suggests a scalar. INDIRECT and OFFSET get a
				// single-cell proof at every position below.
				dynamic, known := engine.StoredDynamic(formula.TableShapes(formula.ToFile(text)), wb.Defined(sheet))
				if !known || dynamic && volatileFollowed(text) {
					r.any = true
					return false
				}
			}
			r.cells[keyOf(sheet, row, col)] = true
			if !r.inputs(wb, sheet, row, col, text, &left) {
				r.any = true
				return false
			}
		}
	}
	return true
}

func (r *ReportReads) inputs(wb *grid.Workbook, sheet string, row, col int, f string, left *int) bool {
	d := formula.DepsOf(f)
	if d.External || d.Multi || d.Between || r.rs.readsSpill(f) {
		return false
	}
	if d.Volatile {
		// A volatile value is not necessarily a moving reference. Ask
		// only for proof that a later edit cannot change its inputs.
		if !volatileFollowed(f) {
			targets, ok := engine.FixedTargets(f, row, col)
			if !ok {
				return false
			}
			for _, t := range targets {
				d.Refs = append(d.Refs, formula.Ref{Sheet: t.Sheet, Range: grid.Range(t.Area)})
			}
		}
		d.Volatile = false
	}
	refs, ok := r.rs.ranges(sheet, row, col, d, 0)
	if !ok {
		return false
	}
	for _, ref := range refs {
		src := wb.Sheet(ref.Sheet)
		area := ref.Range
		*left -= area.Rows() * area.Cols()
		if src == nil || *left < 0 || len(src.Arrays)+len(src.WhatIf) != 0 {
			return false
		}
		for i := area.R1; i <= area.R2; i++ {
			for j := area.C1; j <= area.C2; j++ {
				k := keyOf(src.Name, i, j)
				if r.cells[k] {
					continue
				}
				r.cells[k] = true
				c := src.Get(i, j)
				if c.Formula != "" {
					if !r.inputs(wb, src.Name, i, j, c.Formula, left) {
						return false
					}
				} else if c.Pending {
					return false
				}
			}
		}
	}
	return true
}
