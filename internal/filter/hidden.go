package filter

import (
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Hiding tells who hides a sheet's rows. Everything that speaks of hidden rows
// reads it here, so that all of it says the same.
type Hiding struct {
	// ByHand are the rows no filter in use is over: hidden by hand, or folded.
	ByHand []grid.Run
	// By are the filters in use, and the rows each hides: every hidden row once,
	// of one filter, though a table's filter hides whole rows of the sheet.
	By []Hides
}

// Hides is a filter in use and the rows it hides.
type Hides struct {
	On
	Hidden []grid.Run
}

// HidingOf works out who hides the rows of a sheet.
func HidingOf(wb *grid.Workbook, s *grid.Sheet) Hiding {
	var out Hiding
	for _, o := range InUse(wb, s) {
		out.By = append(out.By, Hides{On: o})
	}
	if len(out.By) == 0 {
		out.ByHand = s.HiddenRows
		return out
	}
	shows := map[int][]bool{} // by filter, where two are over a row
	lets := func(i, row int) bool {
		in, ok := shows[i]
		if !ok {
			in, _ = out.By[i].Judge(nil)
			shows[i] = in
		}
		at := row - out.By[i].Rows().R1
		return at < len(in) && in[at]
	}
	for _, h := range s.HiddenRows {
		for row := h.From; row <= h.To; {
			var over []int
			end := h.To // as far as the same filters are over the rows
			for i := range out.By {
				switch r := out.By[i].Rows(); {
				case row < r.R1:
					end = min(end, r.R1-1)
				case row <= r.R2:
					over, end = append(over, i), min(end, r.R2)
				}
			}
			if len(over) > 1 {
				end = row
				if i := slices.IndexFunc(over, func(i int) bool { return !lets(i, row) }); i > 0 {
					over[0] = over[i]
				}
			}
			if len(over) == 0 {
				out.ByHand = grid.AddRun(out.ByHand, row, end)
			} else {
				by := &out.By[over[0]]
				by.Hidden = grid.AddRun(by.Hidden, row, end)
			}
			row = end + 1
		}
	}
	return out
}

// Within is the hiding of rows r1 to r2 alone.
func (h Hiding) Within(r1, r2 int) Hiding {
	out := Hiding{ByHand: within(h.ByHand, r1, r2)}
	for _, b := range h.By {
		b.Hidden = within(b.Hidden, r1, r2)
		out.By = append(out.By, b)
	}
	return out
}

func within(runs []grid.Run, r1, r2 int) (out []grid.Run) {
	for _, r := range runs {
		if from, to := max(r.From, r1), min(r.To, r2); from <= to {
			out = append(out, grid.Run{From: from, To: to})
		}
	}
	return out
}

// CountRuns counts the lines of runs.
func CountRuns(runs []grid.Run) (n int) {
	for _, r := range runs {
		n += r.To - r.From + 1
	}
	return n
}

// Name is what people call a filter: "table Sales", or the range of the sheet's.
func (o On) Name() string {
	if o.Table != "" {
		return "table " + o.Table
	}
	return o.Ref.String()
}

// HiddenBy says who hides rows of a filter that lets all through: "by hand",
// "by the filter on table Big".
func (o On) HiddenBy() string {
	r := o.Rows()
	h := HidingOf(o.wb, o.sheet).Within(r.R1, r.R2)
	var by []string
	if len(h.ByHand) > 0 {
		by = append(by, "by hand")
	}
	for _, b := range h.By {
		if len(b.Hidden) > 0 {
			by = append(by, "by the filter on "+b.Name())
		}
	}
	return strings.Join(by, " and ")
}
