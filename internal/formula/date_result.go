package formula

import (
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// DateResult tells whether the whole expression is a date-producing call
// or a single cell whose number format can say so. A date used inside an
// expression (YEAR(TODAY()), A1-B1) says nothing about its result.
func DateResult(f string) (grid.FormatKind, Ref) {
	buf := tokens.get()
	all := lexInto(*buf, f)
	defer tokens.put(buf, all)
	ts := trim(all)
	if len(ts) > 0 && ts[0].text == "@" {
		ts = trim(ts[1:])
	}
	for len(ts) >= 3 && ts[0].text == "(" && operandEnd(ts, 0) == len(ts) {
		ts = trim(ts[1 : len(ts)-1])
	}
	if len(ts) >= 3 && ts[0].call && operandEnd(ts, 0) == len(ts) {
		switch strings.ToUpper(ts[0].text) {
		case "DATE", "TODAY":
			return grid.Date, Ref{}
		case "NOW":
			return grid.DateTime, Ref{}
		}
	}
	var ref Ref
	if len(ts) == 3 {
		if sheet, ok := sheetPrefix(ts, 0); ok && !strings.ContainsAny(sheet, "[]:") {
			ref.Sheet, ts = sheet, ts[2:]
		}
	}
	if len(ts) == 1 && ts[0].word {
		if p, ok := parseRef(ts[0].text); ok && p.kind == cellRef {
			ref.Range = grid.Range{R1: p.row, C1: p.col, R2: p.row, C2: p.col}
			return grid.General, ref
		}
	}
	return grid.General, Ref{}
}
