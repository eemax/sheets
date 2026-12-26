package formula

import (
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// CellRange is a range of cells a formula reads, as MapRanges gives it.
type CellRange struct {
	Sheet string // the sheet it is on
	grid.Range
	// FixedRow and FixedCol: its last row, or column, has a $.
	FixedRow, FixedCol bool
}

// RangesIn are the ranges MapRanges asks about, as they stand.
func RangesIn(f, home string) []CellRange {
	var out []CellRange
	MapRanges(f, home, func(r CellRange) grid.Range {
		out = append(out, r)
		return r.Range
	})
	return out
}

// MapRanges gives the ranges of cells in a formula (B2:C9, not B:C or 2:9,
// nor one written backwards) the cells fn answers, each $ staying. home is
// the sheet holding the formula.
func MapRanges(f, home string, fn func(CellRange) grid.Range) (gives string) {
	defer asGiven(f, &gives)
	if !strings.Contains(f, ":") {
		return f
	}
	ps := tokenize(f)
	changed := false
	for i := 0; i+2 < len(ps); i++ {
		a, sep, b := &ps[i], ps[i+1], &ps[i+2]
		if !a.isRef || sep.isRef || sep.text != ":" || !b.isRef || a.kind != cellRef || b.kind != cellRef || external(ps, i) {
			continue
		}
		i += 2
		sheet := home
		if a.qualified {
			sheet = a.sheet
		}
		if a.row > b.row || a.col > b.col || b.qualified && !strings.EqualFold(b.sheet, sheet) {
			continue
		}
		was := grid.Range{R1: a.row, C1: a.col, R2: b.row, C2: b.col}
		if now := fn(CellRange{sheet, was, b.rowAbs, b.colAbs}); now != was {
			a.row, a.col, b.row, b.col = now.R1, now.C1, now.R2, now.C2
			changed = true
		}
	}
	if !changed {
		return f
	}
	var out strings.Builder
	for _, p := range ps {
		if p.isRef {
			out.WriteString(p.render())
		} else {
			out.WriteString(p.text)
		}
	}
	return out.String()
}
