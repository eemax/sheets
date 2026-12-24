package xlsx

import (
	"math"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Given are cells an edit gave something that is not a value: a look, a rule, a
// note, what a copy brought. With Effects.Written they are all it changed, which is
// asked of rows and columns out of sight.
type Given struct {
	Sheet string
	Range grid.Range
	// Copied: read, not changed: the source of a copy.
	Copied bool
}

func (e *Editor) give(sheet string, rs ...grid.Range) {
	for _, r := range rs {
		if n := len(e.given); n > 0 && e.given[n-1] == (Given{Sheet: sheet, Range: r}) {
			continue
		}
		if !r.Empty() {
			e.given = append(e.given, Given{Sheet: sheet, Range: r})
		}
	}
}

// giveCells is give for single cells: each run of them in a row, with the same run of
// the rows below.
func (e *Editor) giveCells(sheet string, cells *CellSet) {
	var row, below []grid.Range // the runs of the row looked at; those still going down
	at := 0
	flush := func() {
		same := len(row) == len(below) && len(row) > 0 && below[0].R2 == at-1
		for i := range row {
			same = same && row[i].C1 == below[i].C1 && row[i].C2 == below[i].C2
		}
		if same {
			for i := range below {
				below[i].R2 = at
			}
		} else {
			for _, r := range below {
				e.give(sheet, r)
			}
			below = append(below[:0], row...)
		}
		row = row[:0]
	}
	for r, c := range cells.All() {
		if r != at {
			flush()
			at = r
		}
		if n := len(row); n > 0 && row[n-1].C2 == c-1 {
			row[n-1].C2 = c
		} else {
			row = append(row, grid.Range{R1: r, C1: c, R2: r, C2: c})
		}
	}
	flush()
	at++
	flush()
}

// partsOver are the ranges as far as they are in r: whole for none.
func partsOver(rs []grid.Range, r *grid.Range) (out []grid.Range) {
	for _, x := range rs {
		if r != nil {
			x = x.Intersect(*r)
		}
		if !x.Empty() {
			out = append(out, x)
		}
	}
	return out
}

// MoveGiven is where a change of lines or sheets puts them, less what it took.
func (op LineOp) MoveGiven(gs []Given) []Given {
	if len(gs) == 0 {
		return nil
	}
	var out []Given
	for _, g := range gs {
		add := func(sheet string, rs ...grid.Range) {
			for _, r := range rs {
				if !r.Empty() {
					out = append(out, Given{sheet, r, g.Copied})
				}
			}
		}
		from, r := strings.EqualFold(g.Sheet, op.Sheet), g.Range
		if op.Move {
			rest := []grid.Range{r}
			if from {
				in := r.Intersect(op.Src)
				rest = subtract(r, op.Src)
				if !in.Empty() {
					add(op.To, shifted(in, op.DR, op.DC))
				}
			}
			if strings.EqualFold(g.Sheet, op.To) {
				to := shifted(op.Src, op.DR, op.DC)
				var kept []grid.Range
				for _, x := range rest {
					kept = append(kept, subtract(x, to)...)
				}
				rest = kept
			}
			add(g.Sheet, rest...)
			continue
		}
		switch {
		case !from:
			add(g.Sheet, r)
			continue
		case op.Gone:
			continue
		case op.Rename != "":
			add(op.Rename, r)
			continue
		}
		in := grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols} // the cells that move at all
		if op.R2 > 0 {
			in.R1, in.R2 = op.R1, op.R2
		}
		if op.C2 > 0 {
			in.C1, in.C2 = op.C1, op.C2
		}
		add(g.Sheet, subtract(r, in)...)
		x := r.Intersect(in)
		if x.Empty() {
			continue
		}
		before, after := x, x
		if op.Cols {
			before.C2, after.C1 = min(x.C2, op.At-1), max(x.C1, op.At+max(0, -op.N))
			after.C1, after.C2 = after.C1+op.N, after.C2+op.N
		} else {
			before.R2, after.R1 = min(x.R2, op.At-1), max(x.R1, op.At+max(0, -op.N))
			after.R1, after.R2 = after.R1+op.N, after.R2+op.N
		}
		add(g.Sheet, before, after)
	}
	return out
}

func shifted(r grid.Range, dr, dc int) grid.Range {
	return grid.Range{R1: r.R1 + dr, C1: r.C1 + dc, R2: r.R2 + dr, C2: r.C2 + dc}
}

// ReadSheets reads the sheets that are wanted, the others by name alone.
func ReadSheets(data []byte, want func(sheet string) bool) (*grid.Workbook, error) {
	wb, _, _, err := parseSheets(data, false, func(sheet string) int {
		if want(strings.ToLower(sheet)) {
			return math.MaxInt
		}
		return 0
	})
	return wb, err
}
