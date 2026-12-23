package diff

import (
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
)

// filterChanges tells how the filters in use differ: what is chosen, and so
// which rows show. rows are the rows as the two sheets pair them.
func filterChanges(a *grid.Workbook, sa *grid.Sheet, b *grid.Workbook, sb *grid.Sheet, rows []Pair) []string {
	was, now := filter.InUse(a, sa), filter.InUse(b, sb)
	find := func(list []filter.On, o filter.On) (filter.On, bool) {
		for i, x := range list {
			// An Excel table may have been renamed, or its filter's place moved.
			if strings.EqualFold(x.Table, o.Table) || x.Table != "" && o.Table != "" && x.Ref.R1 == o.Ref.R1 && x.Ref.C1 == o.Ref.C1 {
				return list[i], true
			}
		}
		return filter.On{}, false
	}
	// moved says which rows under a filter show now and did not, or no longer.
	moved := func(old, o filter.On) string {
		r0, r1 := old.Rows(), o.Rows()
		var both [][2]int
		for _, p := range rows {
			if p.Old >= max(r0.R1, 1) && p.Old <= r0.R2 && p.New >= max(r1.R1, 1) && p.New <= r1.R2 {
				both = append(both, [2]int{p.Old, p.New})
			}
		}
		slices.SortFunc(both, func(x, y [2]int) int { return x[1] - y[1] })
		return filter.PairedWords(both, sa.RowHidden, sb.RowHidden)
	}
	var out []string
	for _, o := range now {
		old, had := find(was, o)
		switch {
		case !had:
			out = append(out, o.Name()+" filtered: "+o.Says())
		case old.Words() != o.Words():
			out = append(out, o.Name()+" filtered: "+old.Words()+" → "+o.Says())
		default:
			rows0, shown0 := old.Counts()
			rows, shown := o.Counts()
			says := moved(old, o)
			if says == "" && rows0-shown0 != rows-shown {
				says = "other rows show"
			}
			if says != "" {
				out = append(out, o.Name()+" filtered as before ("+o.Words()+"): "+says+" · "+strings.TrimPrefix(o.Says(), o.Words()+" · "))
			}
		}
	}
	for _, o := range was {
		if _, has := find(now, o); !has {
			out = append(out, o.Name()+" no longer filtered (it was: "+o.Words()+")")
		}
	}
	return out
}
