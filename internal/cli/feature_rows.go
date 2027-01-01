package cli

import (
	"github.com/eemax/sheets/internal/formula"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// A sort changes where a record is. It does not rewrite a reference to
// the old address. Keep this separate from shiftRef, used for formulas
// inside the very same features.
func recordCell(f xlsx.Feature) (int, int, bool) {
	if f.Fixed && f.Where == "" {
		return 0, 0, false
	}
	switch f.Kind {
	case xlsx.FeatureNote, xlsx.FeatureLink, xlsx.FeatureCellPicture, xlsx.FeatureControl, xlsx.FeaturePicture, xlsx.FeatureShape, xlsx.FeatureSparkline:
		return grid.ParseCell(f.Where)
	}
	return 0, 0, false
}

// Use the permutations actually applied by the editors, composing a
// batch in order. A line edit can change which record a later sort sees.
func (s *session) sortedFeatures(fs []xlsx.Feature) {
	hasSort := false
	for _, step := range s.went {
		if step.Sorted {
			hasSort = true
			break
		}
	}
	if !hasSort {
		return
	}
	for i, f := range fs {
		r, c, ok := recordCell(f)
		if !ok {
			continue
		}
		sheet := f.Sheet
		p := cellPos{strings.ToLower(sheet), r, c}
		sorted := false
		dr := 0
		for _, step := range s.went {
			if step.Sorted {
				if strings.EqualFold(step.Sheet, sheet) && step.Src.Contains(p.row, p.col) {
					off := p.row - step.Src.R1
					if off < len(step.Rows) && step.Rows[off] != off {
						dr += step.Rows[off] - off
						p.row = step.Src.R1 + step.Rows[off]
						sorted = true
					}
				}
			} else if step.New == "" && !step.Put {
				p, sheet, ok = opMove(step.LineOp, p, sheet)
				if !ok {
					break
				}
			}
		}
		if sorted && ok {
			sortedSeries(&fs[i], dr)
			fs[i].SortedTo = grid.CellName(p.row, p.col)
		}
	}
}

// A saved file has no edit history. Follow the same row alignment as
// the comparison of inputs, only where it found a permutation.
func (r *report) sortedFeatures() {
	for i, f := range r.fa {
		row, col, ok := recordCell(f)
		m := r.lines[strings.ToLower(f.Sheet)]
		if !ok || m == nil || !m.movedAt(row, col) {
			continue
		}
		// A permutation inferred from values cannot tell us that a
		// floating object beside the data was included in the sort.
		if sh := r.A.wb.Sheet(f.Sheet); sh == nil || !r.usedOf(sh).Contains(row, col) {
			continue
		}
		if next := m.rowOf(row, col); next > 0 {
			if c := m.col[col]; c > 0 {
				col = c
			}
			sortedSeries(&r.fa[i], next-row)
			r.fa[i].SortedTo = grid.CellName(next, col)
		}
	}
}

// A sparkline carries a relative data range on sort, like a formula copied
// down. Only the permutation contributes here. Line edits use shiftRef.
func sortedSeries(f *xlsx.Feature, dr int) {
	if f.Kind != xlsx.FeatureSparkline || dr == 0 {
		return
	}
	f.Series = slices.Clone(f.Series)
	for i, ref := range f.Series {
		f.Series[i] = formula.Shift(ref, dr, 0)
	}
}
