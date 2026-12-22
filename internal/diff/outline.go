package diff

import (
	"github.com/eemax/sheets/internal/grid"
)

// outlineChanges tells how the groups of rows or columns changed: which lines
// went into one, out of one, and were folded away or shown again. steps pairs
// the lines; those past both used ranges pair in order.
func outlineChanges(sa, sb *grid.Sheet, steps []step, cols bool) []string {
	oa, ob := sa.Outline.Rows, sb.Outline.Rows
	if cols {
		oa, ob = sa.Outline.Cols, sb.Outline.Cols
	}
	if len(oa)+len(ob) == 0 {
		return nil
	}
	const in, out, fold, show = 0, 1, 2, 3
	var runs [4][]grid.Run
	hidden := func(s *grid.Sheet, n int) bool {
		if cols {
			return s.ColHidden(n)
		}
		return s.RowHidden(n)
	}
	pair := func(a, b int) {
		la, lb := sa.Outline.LevelOf(cols, a), sb.Outline.LevelOf(cols, b)
		if la+lb == 0 {
			return
		}
		if la < lb {
			runs[in] = grid.AddRun(runs[in], b, b)
		} else if la > lb {
			runs[out] = grid.AddRun(runs[out], b, b)
		}
		ha, hb := hidden(sa, a), hidden(sb, b)
		if hb && !ha {
			runs[fold] = grid.AddRun(runs[fold], b, b)
		} else if ha && !hb {
			runs[show] = grid.AddRun(runs[show], b, b)
		}
	}
	a, b := 0, 0
	for _, st := range steps {
		if st.a >= 0 {
			a = st.a + 1
		}
		if st.b >= 0 {
			b = st.b + 1
		}
		if st.a >= 0 && st.b >= 0 {
			pair(a, b)
		}
	}
	last := 0
	if n := len(oa); n > 0 {
		last = oa[n-1].To - a
	}
	if n := len(ob); n > 0 {
		last = max(last, ob[n-1].To-b)
	}
	for k := 1; k <= last; k++ {
		pair(a+k, b+k)
	}
	word := "rows "
	if cols {
		word = "columns "
	}
	var say []string
	if before := [2]bool{sa.Outline.Above, sb.Outline.Above}; !cols && before[0] != before[1] {
		say = append(say, "groups of rows summed up "+map[bool]string{true: "above", false: "below"}[before[1]]+" now")
	}
	if before := [2]bool{sa.Outline.Left, sb.Outline.Left}; cols && before[0] != before[1] {
		say = append(say, "groups of columns summed up "+map[bool]string{true: "left", false: "right"}[before[1]]+" now")
	}
	for i, verb := range []string{"grouped ", "ungrouped ", "folded ", "unfolded "} {
		for _, r := range runs[i] {
			say = append(say, verb+word+grid.LineText(cols, r.From, r.To))
		}
	}
	return say
}
