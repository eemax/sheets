package diff

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// lineMap gives where an old sheet's lines are in the new one: 0 for one that
// went. Lines past both used ranges pair in order.
func lineMap(steps []step) func(int) int {
	at := map[int]int{}
	a, b := 0, 0
	for _, st := range steps {
		if st.a >= 0 {
			a = max(a, st.a+1)
			at[st.a+1] = st.b + 1
		}
		if st.b >= 0 {
			b = max(b, st.b+1)
		}
	}
	return func(n int) int {
		if n > a {
			return n - a + b
		}
		return at[n]
	}
}

// follow is an old range where the new sheet has it: from the first of its
// lines still there to the last; ok is false when none is.
func follow(r grid.Range, row, col func(int) int) (grid.Range, bool) {
	ends := func(lo, hi int, at func(int) int) (int, int) {
		for lo <= hi && at(lo) == 0 {
			lo++
		}
		for hi >= lo && at(hi) == 0 {
			hi--
		}
		if lo > hi {
			return 0, 0
		}
		return at(lo), at(hi)
	}
	out := r
	out.R1, out.R2 = ends(r.R1, r.R2, row)
	out.C1, out.C2 = ends(r.C1, r.C2, col)
	return out, out.R1 > 0 && out.C1 > 0
}

// tableChanges tells how the Excel tables of a sheet changed.
func tableChanges(sa, sb *grid.Sheet, rows, cols []step) []string {
	if len(sa.Tables)+len(sb.Tables) == 0 {
		return nil
	}
	row, col := lineMap(rows), lineMap(cols)
	taken := make([]bool, len(sb.Tables))
	pair := make([]int, len(sa.Tables))
	for i, t := range sa.Tables {
		pair[i] = slices.IndexFunc(sb.Tables, func(o grid.NamedTable) bool { return strings.EqualFold(o.Name, t.Name) })
		if pair[i] >= 0 {
			taken[pair[i]] = true
		}
	}
	var say []string
	for i, t := range sa.Tables {
		was, there := follow(t.Range, row, col)
		if pair[i] < 0 && there {
			for k, o := range sb.Tables {
				if !taken[k] && o.Range.R1 == was.R1 && !o.Range.Intersect(was).Empty() {
					pair[i], taken[k] = k, true
					break
				}
			}
		}
		if pair[i] < 0 {
			say = append(say, fmt.Sprintf("Excel table %s (%s) gone", t.Name, t.Range))
			continue
		}
		o := sb.Tables[pair[i]]
		var how []string
		if o.Name != t.Name {
			how = append(how, "renamed "+o.Name)
		}
		if o.Range != was {
			how = append(how, fmt.Sprintf("now %s, was %s", o.Range, t.Range))
		}
		if (o.Totals > 0) != (t.Totals > 0) {
			how = append(how, map[bool]string{true: "with a total row", false: "without its total row"}[o.Totals > 0])
		}
		if o.Style != t.Style {
			how = append(how, "in style "+styleName(o.Style)+", was "+styleName(t.Style))
		}
		if len(how) > 0 {
			say = append(say, "Excel table "+t.Name+" "+strings.Join(how, ", "))
		}
	}
	for k, o := range sb.Tables {
		if !taken[k] {
			say = append(say, fmt.Sprintf("Excel table %s made of %s", o.Name, o.Range))
		}
	}
	return say
}

func styleName(s string) string {
	if s == "" {
		return "none"
	}
	return strings.TrimPrefix(s, "TableStyle")
}

// mergeChanges tells which cells were merged and unmerged.
func mergeChanges(sa, sb *grid.Sheet, rows, cols []step) []string {
	if len(sa.Merges)+len(sb.Merges) == 0 {
		return nil
	}
	row, col := lineMap(rows), lineMap(cols)
	now := map[grid.Range]bool{}
	for _, m := range sb.Merges {
		now[m] = true
	}
	was := map[grid.Range]bool{}
	var say, gone, made []string
	for _, m := range sa.Merges {
		at, ok := follow(m, row, col)
		if !ok {
			continue // went with its cells
		}
		was[at] = true
		if !now[at] && (at.Rows() > 1 || at.Cols() > 1) {
			gone = append(gone, m.String())
		}
	}
	for _, m := range sb.Merges {
		if !was[m] {
			made = append(made, m.String())
		}
	}
	list := func(what string, rs []string) {
		if n := len(rs); n > 10 {
			rs = append(rs[:10:10], fmt.Sprintf("and %d more", n-10))
		}
		if len(rs) > 0 {
			say = append(say, what+" "+strings.Join(rs, ", "))
		}
	}
	list("unmerged", gone)
	list("merged", made)
	return say
}
