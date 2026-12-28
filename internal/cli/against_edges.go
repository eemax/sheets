package cli

import (
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// featureShift replays the alignment on things carried by cells. The
// alignment only sees values: the last rows or columns going blank look
// like lines removed, and blank columns filled by a paste can look like
// columns removed and added again. Neither alone is reason to disregard
// a feature that disappeared or to move a drawing beyond the data.
func (r *report) featureShift() shiftFunc {
	if !r.anyLines {
		return r.shiftRef
	}
	// Only sheets that carried something that can go with its cells.
	was := map[string]string{}
	for _, f := range r.fa {
		if f.WithCells() {
			was[r.renamed[strings.ToLower(f.Sheet)]] = f.Sheet
		}
	}
	replay := *r
	replay.edits = slices.Clone(r.edits)
	var anchors map[string][2]bool
	changed := false
	for i := range replay.edits {
		e := &replay.edits[i]
		name := was[e.sheet]
		if name == "" || len(e.rowsRemoved)+len(e.colsRemoved) == 0 {
			continue
		}
		old, now := r.usedOf(r.A.wb.Sheet(name)), r.usedOf(r.B.wb.Sheet(e.sheet))
		a, b := r.A.dims[name], r.B.dims[e.sheet]
		// Moving the last cells inward can look like both rows
		// and columns removed from the middle. An empty sheet's
		// A1 alone is also what deleting every line leaves.
		empty := now.Empty() && b.R2 == 1 && b.C2 == 1
		if empty || (a == b || b == old) && now.R2 < old.R2 && now.C2 < old.C2 &&
			len(e.colsAdded)+len(e.rowsAdded)+len(e.colsMoved) == 0 {
			if anchors == nil {
				anchors = r.axesKept()
			}
			kept := anchors[e.sheet]
			if kept[0] {
				e.rowsRemoved = nil
			}
			if kept[1] {
				e.colsRemoved = nil
			}
			changed = changed || kept[0] || kept[1]
			if empty {
				continue
			}
		}
		if len(e.rowsAdded) == 0 {
			e.rowsRemoved = atEdge(e.rowsRemoved, old.R2, now.R2, b.R2, a == b)
		}
		changed = changed || !slices.Equal(r.edits[i].rowsRemoved, e.rowsRemoved)
		if len(e.colsMoved) != 0 {
			continue
		}
		if len(e.colsAdded) == 0 {
			e.colsRemoved = atEdge(e.colsRemoved, old.C2, now.C2, b.C2, a == b)
		} else if len(e.colsRemoved) > 0 {
			// The same columns filled in place, perhaps reaching
			// further right. Nothing between them moved.
			added := e.colsAdded
			if last := added[len(added)-1]; last[0] == old.C2+1 {
				added = added[:len(added)-1]
			}
			if slices.Equal(e.colsRemoved, added) {
				e.colsAdded, e.colsRemoved = nil, nil
			}
		}
		changed = changed || !slices.Equal(r.edits[i].colsRemoved, e.colsRemoved)
	}
	if !changed {
		return r.shiftRef
	}
	return r.edgeMoves(replay.shiftRef)
}

// A drawing beyond the data may show whether rows, columns,
// or neither went. Its anchor stayed put on each
// axis that was merely cleared.
func (r *report) axesKept() map[string][2]bool {
	type key struct{ sheet, kind, what, series string }
	id := func(sheet string, f xlsx.Feature) key {
		return key{sheet, f.Kind, f.What, strings.Join(f.Series, "\x00")}
	}
	now := map[key]string{}
	for _, g := range r.fb {
		if drawn(g) && !g.Fixed {
			k := id(g.Sheet, g)
			if _, seen := now[k]; seen {
				now[k] = "" // cannot tell which
			} else {
				now[k] = g.Where
			}
		}
	}
	kept := map[string][2]bool{}
	for _, f := range r.fa {
		if !drawn(f) || f.Fixed {
			continue
		}
		home := r.renamed[strings.ToLower(f.Sheet)]
		if home == "" {
			continue
		}
		row, col, ok := grid.ParseCell(now[id(home, f)])
		a, b, was := grid.ParseCell(f.Where)
		if ok && was {
			old := r.usedOf(r.A.wb.Sheet(f.Sheet))
			k := kept[home]
			kept[home] = [2]bool{k[0] || a > old.R2 && row == a, k[1] || b > old.C2 && col == b}
		}
	}
	return kept
}

// A note or link missing from a cleared edge can have gone to another
// sheet with its cell. Follow it only when its text and the cell together
// identify a single place in each version.
func (r *report) edgeMoves(shift shiftFunc) shiftFunc {
	type item struct{ kind, what, value string }
	type place struct{ sheet, cell string }
	unique := func(fs []xlsx.Feature, wb *grid.Workbook) map[item]place {
		where := map[item]place{}
		for _, f := range fs {
			if f.Kind != xlsx.FeatureNote && f.Kind != xlsx.FeatureLink {
				continue
			}
			row, col, ok := grid.ParseCell(f.Where)
			s := wb.Sheet(f.Sheet)
			if !ok || s == nil {
				continue
			}
			k := item{f.Kind, f.What, alikeKey(wb, s, row, col)}
			if _, seen := where[k]; seen {
				where[k] = place{}
			} else {
				where[k] = place{f.Sheet, f.Where}
			}
		}
		return where
	}
	to := unique(r.fb, r.B.wb)
	moved := map[place]string{}
	for k, p := range unique(r.fa, r.A.wb) {
		q := to[k]
		p.sheet = r.renamed[strings.ToLower(p.sheet)]
		if k.value != "" && p.sheet != "" && q.sheet != "" && p.sheet != q.sheet &&
			r.shiftRef(p.sheet, p.cell) == "" && shift(p.sheet, p.cell) != "" {
			at := grid.QuoteSheet(q.sheet) + "!" + q.cell
			if other, ok := moved[p]; ok && other != at {
				at = "" // link and note went to different places
			}
			moved[p] = at
		}
	}
	if len(moved) == 0 {
		return shift
	}
	return func(home, ref string) string {
		if s := moved[place{home, ref}]; s != "" {
			return s
		}
		return shift(home, ref)
	}
}

// atEdge distinguishes a cleared tail from a deleted one. Clearing keeps
// the sheet's declared extent (even a producer's placeholder A1); deleting
// shortens it. Deleting the last column can also empty several rows and
// vice versa, so judge each axis independently. Never infer the size of
// the data from the declaration.
func atEdge(removed [][2]int, old, now, after int, same bool) [][2]int {
	if len(removed) != 1 || removed[0] != [2]int{now + 1, old} || after == 0 {
		return removed
	}
	if same || after == old {
		return nil
	}
	if now < after && after < old {
		return [][2]int{{after + 1, old}}
	}
	return removed
}
