package xlsx

import (
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
)

// A formula may name a sheet the workbook does not have: its result is an error, until a
// sheet of that name is added, copied, brought or renamed to. It reads that one from then on.

// waiting lists the formulas, as they stand now, that name a sheet of this name or use a
// name that does.
func (e *Editor) waiting(name string) (out []cellKey) {
	k := strings.ToLower(name)
	names := func(f string) bool {
		return strings.Contains(f, "!") && strings.Contains(strings.ToLower(strings.ReplaceAll(f, "''", "'")), k) &&
			slices.ContainsFunc(formula.SheetsNamed(f), func(n string) bool { return strings.ToLower(n) == k })
	}
	through := map[string]bool{} // defined names that lead there, lower-cased
	for more := true; more; {
		more = false
		for _, n := range e.wb.Names {
			if at := strings.ToLower(n.Name); !through[at] && (names(n.Ref) || uses(n.Ref, through)) {
				through[at], more = true, true
			}
		}
	}
	look := func(sheet string, row, col int, f string) {
		// What the session wrote is worked out as it is.
		if at := keyOf(sheet, row, col); (names(f) || uses(f, through)) && !e.changed.has(at) {
			out = append(out, at)
		}
	}
	if e.lines != nil { // rows or columns have moved
		for _, l := range e.lines {
			look(l.sheet, l.row, l.col, l.text)
		}
		return out
	}
	for _, s := range e.wb.Sheets {
		for _, at := range s.Formulas(lots) {
			look(s.Name, at[0], at[1], s.At(at[0], at[1]).Formula)
		}
	}
	return out
}

// uses tells whether a formula uses one of these names, lower-cased.
func uses(f string, names map[string]bool) bool {
	return len(names) > 0 && slices.ContainsFunc(formula.DepsOf(f).Names, func(n string) bool { return names[strings.ToLower(n)] })
}

// arrived has the formulas that waited for a sheet worked out again, now that it is there.
func (e *Editor) arrived(waited []cellKey) {
	if len(waited) == 0 {
		return
	}
	if e.recompute == nil {
		e.recompute = map[cellKey]bool{}
	}
	for _, k := range waited {
		e.recompute[k] = true
	}
	e.edits++
}
