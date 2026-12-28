package xlsx

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// A what-if data table has just one <f>, without formula text. The other
// cells of its ref look like inputs, but every one is a result. Neither
// those results nor those of Excel's special calculation modes can be
// reproduced by ordinary formula evaluation.
const (
	whatIfNote    = "only Excel can calculate this what-if data table"
	precisionNote = "this workbook uses precision as displayed, which sheets cannot calculate"
	iterateNote   = "this circular reference uses iterative calculation, which sheets cannot perform"
)

type excelModes struct {
	precision, iterate bool
	tablesOf           map[string][]grid.Range // by lower-cased sheet
}

func modesOf(wb *grid.Workbook) excelModes {
	m := excelModes{precision: wb.PrecisionAsDisplayed, iterate: wb.Iterate}
	for _, s := range wb.Sheets {
		for _, r := range s.WhatIf {
			m.addWhatIf(s.Name, r)
		}
	}
	return m
}

func (m *excelModes) addWhatIf(sheet string, r grid.Range) {
	if m.tablesOf == nil {
		m.tablesOf = map[string][]grid.Range{}
	}
	k := strings.ToLower(sheet)
	m.tablesOf[k] = append(m.tablesOf[k], r)
}

func (m excelModes) readsWhatIf(refs []formula.Ref) string {
	for _, ref := range refs {
		for _, rg := range m.tablesOf[strings.ToLower(ref.Sheet)] {
			if in := rg.Intersect(ref.Range); !in.Empty() {
				return tableRead(ref.Sheet, in.R1, in.C1)
			}
		}
	}
	return ""
}

func tableRead(sheet string, row, col int) string {
	at := grid.Range{R1: row, C1: col, R2: row, C2: col}
	return "it reads " + grid.FormatRef(sheet, at) + ", whose result is unknown here (" + whatIfNote + ")"
}

// clearWhatIf removes the old result at each anchor. The same pass
// that clears the rest of an array clears the table (storeResult).
func (out *calcResult) clearWhatIf(rs *resolver) {
	var where []string
	for _, sheet := range rs.sheets {
		for _, rg := range rs.tablesOf[strings.ToLower(sheet)] {
			out.store(&formulaAt{sheet: sheet, row: rg.R1, col: rg.C1}, grid.Cell{})
			out.dropped[keyOf(sheet, rg.R1, rg.C1)] = whatIfNote
			where = append(where, grid.FormatRef(sheet, rg))
		}
	}
	out.warnings = append(out.warnings, "what-if data table results may have changed; cleared any stored results in "+listOf(where, 5)+". Recalculate in Excel")
}

// doubtExcel is taken even of a file with a matching stamp. An earlier
// writer may have taken a data table for constants or added at full
// precision. Keep the stored results for the editor, not for calculation.
func doubtExcel(wb *grid.Workbook, shared bool) (bool, error) {
	m := modesOf(wb)
	if !m.precision && !m.iterate && len(m.tablesOf) == 0 {
		return false, nil
	}
	pending := false
	for _, s := range wb.Sheets {
		if shared {
			if len(s.WhatIf)+len(s.Arrays) > 0 {
				*s = *s.Clone() // the results without a formula can change too
			} else {
				s.Unshare()
			}
		}
		if m.precision && s.Doubt(func(int, int) bool { return true }) {
			pending = true
		}
	}
	if !m.precision {
		// Reject an outsize array before the dependency graph maps
		// every one of its cells to the anchor.
		for _, s := range wb.Sheets {
			for _, rg := range s.Arrays {
				if rg.Rows()*rg.Cols() > 2*grid.MaxRows {
					return false, fmt.Errorf("the array in %s is too large to check its dependencies safely; recalculate in Excel first", grid.FormatRef(s.Name, rg))
				}
			}
		}
		// A formula whose reads cannot be found from its text has to be
		// tried too: INDIRECT may read a table, or close a loop.
		fs := (&StreamEditor{wb: wb}).formulasRead()
		rs := wbResolver(wb)
		setCalc(fs, rs)
		reads := readFor(fs, rs, false)
		doubt := map[*formulaAt]bool{}
		for i, f := range fs {
			refs, whole := reads.values(i, f)
			if !whole || m.readsWhatIf(refs) != "" {
				doubt[f] = true
			}
		}
		g := newCycleGraph(fs, reads.values, (&gridBook{wb: wb}).arraysIn)
		reached, _ := g.reaches(doubt, m.iterate)
		for f := range reached {
			wb.Sheet(f.sheet).At(f.row, f.col).Pending = true
			pending = true
		}
	}
	// Never expand a sparse or corrupt ref into an unbounded grid.
	// Count the space for missing cells, including the columns before
	// each result, not the cells the sheet already holds.
	left := grid.MaxRows * 2
	for _, s := range wb.Sheets {
		out := slices.Clone(s.WhatIf)
		for _, a := range s.Arrays {
			if c := s.At(a.R1, a.C1); c != nil && c.Pending && a.Rows()*a.Cols() > 1 {
				out = append(out, a)
			}
		}
		for _, rg := range out {
			for r := rg.R1; r <= rg.R2; r++ {
				work.Poll()
				if left -= max(0, rg.C2-s.RowLen(r)); left < 0 {
					return false, fmt.Errorf("the result in %s would add too many empty cells to read safely; recalculate and save in Excel first", grid.FormatRef(s.Name, rg))
				}
				if rg.C2 > s.RowLen(r) {
					s.Set(r, rg.C2, grid.Cell{})
				}
				for c := rg.C1; c <= rg.C2; c++ {
					if x := s.At(r, c); x.Formula == "" {
						*x = grid.Cell{Pending: true, Fmt: x.Fmt}
						pending = true
					}
				}
			}
		}
	}
	return pending, nil
}
