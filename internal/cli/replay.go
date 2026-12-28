package cli

import (
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// movedMark stands for the sheet of a column on its way elsewhere.
const movedMark = "SHEETSMOVEDMARK"

// moveColumn rewrites a formula for a column of a sheet taken out and put in
// elsewhere, the others closing up: what reads it follows it.
func moveColumn(f, home, sheet string, from, to int) string {
	col := grid.Range{R1: 1, C1: from, R2: grid.MaxRows, C2: from}
	f = formula.MoveRefs(f, home, home, formula.Move{From: sheet, Src: col, To: movedMark})
	f = formula.InsertLines(formula.DeleteLines(f, home, sheet, true, from, from), home, sheet, true, to, 1)
	f = formula.MoveRefs(f, home, home, formula.Move{From: movedMark, Src: col, To: movedMark, DC: to - from})
	back := ""
	if !strings.EqualFold(home, sheet) {
		back = grid.QuoteSheet(sheet) + "!"
	}
	return strings.ReplaceAll(f, movedMark+"!", back)
}

// outside keeps the runs that do not meet a span (zero for none).
func outside(runs [][2]int, span [2]int) [][2]int {
	if span[0] == 0 {
		return runs
	}
	var out [][2]int
	for _, run := range runs {
		if !within(run, span) {
			out = append(out, run)
		}
	}
	return out
}
