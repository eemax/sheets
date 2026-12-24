package xlsx

import (
	"regexp"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
)

// arrayBook has the one formula worked out over it be an array formula.
type arrayBook struct{ gridBook }

func (b *arrayBook) ArrayAt(_ string, row, col int) (int, int, engine.Area, bool) {
	return row, col, engine.Area{R1: row, C1: col, R2: row + mostNamed - 1, C2: col}, row == 1 && col == grid.MaxCols
}

// lastArea is the cells a hidden name of a chart gives where its condition does not
// hold: IF(…,…,Data!$B$2:$B$9).
var lastArea = regexp.MustCompile(`^IF\(.*,((?:'(?:[^']|'')+'|[^',()!]+)!\$[A-Z]+\$\d+(?::\$[A-Z]+\$\d+)?)\)$`)

// mostNamed is the most points a hidden name is worked out for: what is read of a
// chart is not to take longer than drawing it.
const mostNamed = 2000

// ChartName works out what a hidden name of a chart holds (focusFormulas), as Excel
// does for the chart: values, or an area to be read as any other is. ok is false
// where that is not known.
func ChartName(wb *grid.Workbook, sheet, formula string) (values []float64, area string, ok bool) {
	e := engine.New(&arrayBook{gridBook{wb: wb}})
	e.Date1904 = wb.Date1904
	if g := lastArea.FindStringSubmatch(formula); g != nil {
		if is := e.Eval(sheet, 1, grid.MaxCols, "ISREF("+formula+")"); is.Kind == engine.Bool && is.Bool {
			return nil, g[1], true
		}
	}
	v := e.Eval(sheet, 1, grid.MaxCols, formula)
	a, ok := e.ArrayOf(sheet, 1, grid.MaxCols)
	if !ok || v.Kind != engine.Number || a.Full != 0 || len(a.V) > mostNamed {
		return nil, "", false
	}
	for _, v := range a.V {
		if v.Kind != engine.Number {
			return nil, "", false
		}
		values = append(values, v.Num)
	}
	return values, "", true
}
