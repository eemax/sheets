package xlsx

import (
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// beyond lists what a formula reads that is not written in it as such: the
// cells on each sheet of a reference across several (Jan:Mar!B2), those of a
// range with an end worked out (A1:INDEX(C:C,9)), and those a range given too short stretches to (SUMIF(A1:A9,1,B1) adds up B1:B9).
// loose is true when that is more than it can read: where the range that
// stretches is worked out (INDEX, IF), it starts somewhere in the cells named, and
// a range with an end worked out ends there.
func (rs *resolver) beyond(sheet string, row, col int, d formula.Deps, depth int) (out []formula.Ref, loose, ok bool) {
	for _, sp := range d.Spans {
		first, last := rs.sheetAt(sp.First), rs.sheetAt(sp.Last)
		if first < 0 || last < 0 || rs.moved {
			return nil, false, false
		}
		for i := min(first, last); i <= max(first, last); i++ {
			out = append(out, formula.Ref{Sheet: rs.sheets[i], Range: sp.Range})
		}
	}
	arg := func(a formula.Arg) ([]formula.Ref, bool) {
		return rs.ranges(sheet, row, col, formula.Deps{Refs: a.Refs, Names: a.Names, Scoped: a.Scoped}, depth+1)
	}
	for _, j := range d.Joins {
		// A1:INDEX(C:C,9) lies within what holds all its ends may refer to.
		refs, ok := arg(j.Arg)
		if !ok {
			return nil, false, false
		}
		loose = loose || !j.Exact
		boxes := map[string]int{} // by lower-cased sheet: the place in out
		for _, r := range refs {
			k := strings.ToLower(r.Sheet)
			if i, ok := boxes[k]; ok {
				out[i].Range = out[i].Range.Union(r.Range)
				continue
			}
			boxes[k] = len(out)
			out = append(out, r)
		}
	}
	for _, s := range d.Stretches {
		like, ok1 := arg(s.Like)
		read, ok2 := arg(s.Read)
		if !ok1 || !ok2 {
			return nil, false, false
		}
		// How far it may go: the bounds of what is tested on a sheet, or as
		// many cells as the values looked through may be.
		rows, cols, cells := 1, 1, s.Extra
		bounds := map[string]grid.Range{}
		for _, r := range like {
			k := strings.ToLower(r.Sheet)
			b, seen := bounds[k]
			if b = b.Union(r.Range); !seen {
				b = r.Range
			}
			bounds[k] = b
			rows, cols = max(rows, b.Rows()), max(cols, b.Cols())
			cells = min(cells+r.Range.Rows()*r.Range.Cols(), grid.MaxRows)
		}
		alone := s.Like.Alone && s.Read.Alone && len(like) == 1 && len(read) == 1
		for _, r := range read {
			to := r.Range
			switch {
			case s.Line && to.Rows()*to.Cols() == 1 && s.Read.Alone:
				continue // not followed past one cell
			case s.Line && s.Unsized:
				return nil, false, false
			case s.Line:
				if !s.Read.Alone {
					to.R2, to.C2 = to.R2+cells, to.C2+cells
				} else if to.C1 == to.C2 {
					to.R2 = to.R1 + max(cells, to.Rows()) - 1
				} else if to.R1 == to.R2 {
					to.C2 = to.C1 + max(cells, to.Cols()) - 1
				}
			case alone:
				to.R2, to.C2 = to.R1+rows-1, to.C1+cols-1
			default:
				to.R2, to.C2 = to.R2+rows-1, to.C2+cols-1
			}
			to.R2, to.C2 = min(to.R2, grid.MaxRows), min(to.C2, grid.MaxCols)
			if to.Intersect(r.Range) == to {
				continue
			}
			loose = loose || !alone
			out = append(out, formula.Ref{Sheet: r.Sheet, Range: to})
		}
	}
	return out, loose, true
}

func (rs *resolver) sheetAt(name string) int {
	for i, s := range rs.sheets {
		if strings.EqualFold(s, name) {
			return i
		}
	}
	return -1
}
