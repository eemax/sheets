package cli

import (
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
)

// staleFilters says where an edit left rows that no longer stand as their
// filter would have them: Excel, too, judges rows only when someone applies the
// filter again. What stood so before the edit is not the edit's.
func (s *session) staleFilters(r *changeReport, before, after *grid.Workbook) {
	if before == nil || after == nil || s.uncounted {
		return
	}
	stale := func(wb *grid.Workbook, sh *grid.Sheet) map[string][2][]int {
		out := map[string][2][]int{}
		for _, on := range filter.InUse(wb, sh) {
			if show, hide, ok := on.Stale(); ok && len(show)+len(hide) > 0 {
				out[on.Table] = [2][]int{show, hide}
			}
		}
		return out
	}
	for _, sh := range after.Sheets {
		now := stale(after, sh)
		if len(now) == 0 {
			continue
		}
		was := map[int]bool{} // rows of the file before
		if old := before.Sheet(s.wasNamed(sh.Name)); old != nil {
			for _, rows := range stale(before, old) {
				for _, n := range append(rows[0], rows[1]...) {
					was[n] = true
				}
			}
		}
		for _, on := range filter.InUse(after, sh) {
			rows := now[on.Table]
			for i, list := range rows {
				var left []int
				for _, n := range list {
					if _, old, _, ok := s.wasAt(sh.Name, n, on.Ref.C1); !ok || !was[old] {
						left = append(left, n)
					}
				}
				rows[i] = left
			}
			if len(rows[0])+len(rows[1]) == 0 {
				continue
			}
			ref := grid.FormatRef(sh.Name, on.Ref)
			if on.Table != "" {
				ref = "table " + on.Table
			}
			r.ToFinish = append(r.ToFinish, toFinish{"filter on " + ref + " (" + on.Words() + "): " + filter.StaleWords(rows[0], rows[1]),
				words.Join([]string{"sheets", "filter", s.path}) + " " + on.Target() + " --reapply"})
		}
	}
}
