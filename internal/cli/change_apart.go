package cli

import (
	"fmt"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// unlikeExcel are cells that depart from Excel in one way.
type unlikeExcel struct {
	Ranges []string `json:"ranges"` // up to five
	More   int      `json:"more_ranges,omitempty"`
	What   string   `json:"what"`
}

// apartSays is what each departure is, after "unlike Excel, " and the cells.
var apartSays = map[xlsx.ApartKind]string{
	xlsx.ApartBorders: "took all the borders of the rows above",
	xlsx.ApartFew:     "took the look of the rows above, too few for Excel to follow",
	xlsx.ApartCode:    "took the number format of the rows above, whose looks differ",
	xlsx.ApartFormula: "took the whole look of the formulas above, not a number format alone",
	xlsx.ApartReads:   "took the column's number format, not %s, that of the cell read",
	xlsx.ApartEmpty:   "left empty, where typing fills down %s",
}

// groupApart gathers the cells by what differs, in blocks.
func groupApart(cells map[cellPos]xlsx.Apart, order map[string]int) []unlikeExcel {
	type kind struct {
		kind xlsx.ApartKind
		note string
	}
	by := map[kind]map[string]map[int][]int{} // sheet → column → rows
	for _, a := range cells {
		k := kind{a.Kind, a.Note}
		if by[k] == nil {
			by[k] = map[string]map[int][]int{}
		}
		if by[k][a.Sheet] == nil {
			by[k][a.Sheet] = map[int][]int{}
		}
		by[k][a.Sheet][a.Col] = append(by[k][a.Sheet][a.Col], a.Row)
	}
	var kinds []kind
	for k := range by {
		kinds = append(kinds, k)
	}
	rank := []xlsx.ApartKind{xlsx.ApartEmpty, xlsx.ApartFew, xlsx.ApartCode, xlsx.ApartBorders, xlsx.ApartFormula, xlsx.ApartReads}
	sort.Slice(kinds, func(i, j int) bool {
		if a, b := slices.Index(rank, kinds[i].kind), slices.Index(rank, kinds[j].kind); a != b {
			return a < b
		}
		return kinds[i].note < kinds[j].note
	})
	var out []unlikeExcel
	for _, k := range kinds {
		u := unlikeExcel{What: apartSays[k.kind]}
		if k.note != "" {
			u.What = fmt.Sprintf(u.What, k.note)
		}
		var sheets []string
		for s := range by[k] {
			sheets = append(sheets, s)
		}
		sort.Slice(sheets, func(i, j int) bool { return order[strings.ToLower(sheets[i])] < order[strings.ToLower(sheets[j])] })
		for _, s := range sheets {
			for _, r := range blocks(by[k][s]) {
				if len(u.Ranges) == changeListed {
					u.More++
					continue
				}
				u.Ranges = append(u.Ranges, grid.FormatRef(s, r))
			}
		}
		out = append(out, u)
	}
	return out
}

// blocks joins the rows of columns into ranges: runs of rows, then columns
// next to each other with the same run.
func blocks(cols map[int][]int) []grid.Range {
	var out []grid.Range
	for col, rows := range cols {
		sort.Ints(rows)
		for i, r := range rows {
			if n := len(out) - 1; i > 0 && r == rows[i-1]+1 {
				out[n].R2 = r
			} else {
				out = append(out, grid.Range{R1: r, C1: col, R2: r, C2: col})
			}
		}
	}
	sort.Slice(out, func(i, j int) bool {
		a, b := out[i], out[j]
		if a.R1 != b.R1 {
			return a.R1 < b.R1
		}
		if a.R2 != b.R2 {
			return a.R2 < b.R2
		}
		return a.C1 < b.C1
	})
	joined := out[:0]
	for _, r := range out {
		if n := len(joined) - 1; n >= 0 && joined[n].R1 == r.R1 && joined[n].R2 == r.R2 && joined[n].C2 == r.C1-1 {
			joined[n].C2 = r.C2
			continue
		}
		joined = append(joined, r)
	}
	return joined
}

// printUnlike prints them on one line.
func (a *app) printUnlike(us []unlikeExcel) {
	if len(us) == 0 {
		return
	}
	var parts []string
	for _, u := range us[:min(len(us), changeListed)] {
		cells := strings.Join(u.Ranges, ", ")
		if u.More > 0 {
			cells += fmt.Sprintf(" and %d more", u.More)
		}
		parts = append(parts, cells+" "+u.What)
	}
	if n := len(us) - len(parts); n > 0 {
		parts = append(parts, fmt.Sprintf("%d more like these", n))
	}
	a.printf("unlike Excel: %s\n", strings.Join(parts, "; "))
}
