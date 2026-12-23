package diff

import (
	"strings"

	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
)

// filterChanges tells how the filters in use differ: what is chosen, and so
// which rows show.
func filterChanges(a *grid.Workbook, sa *grid.Sheet, b *grid.Workbook, sb *grid.Sheet) []string {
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
	on := func(o filter.On) string {
		if o.Table != "" {
			return "table " + o.Table
		}
		return o.Ref.String()
	}
	var out []string
	for _, o := range now {
		old, had := find(was, o)
		switch {
		case !had:
			out = append(out, on(o)+" filtered: "+o.Says())
		case old.Words() != o.Words():
			out = append(out, on(o)+" filtered: "+old.Words()+" → "+o.Says())
		default:
			rows0, shown0 := old.Counts()
			if rows, shown := o.Counts(); rows0-shown0 != rows-shown {
				out = append(out, on(o)+" filtered as before ("+o.Words()+"), its rows judged again: "+strings.TrimPrefix(o.Says(), o.Words()+" · "))
			}
		}
	}
	for _, o := range was {
		if _, has := find(now, o); !has {
			out = append(out, on(o)+" no longer filtered (it was: "+o.Words()+")")
		}
	}
	return out
}
