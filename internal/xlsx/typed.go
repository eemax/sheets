package xlsx

import (
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
)

// definedAs gives what a workbook name stands for as seen from a sheet.
type definedAs func(name, sheet string) (string, bool)

// dynamicFormula tells whether Excel 365 stores a formula typed into a cell
// of sheet as a dynamic array: one whose result can be several values, or
// that has several where one is wanted (=SUM(IF(A2:A9>5,B2:B9))). Stored as
// a plain formula it would be computed as older Excel does, over one cell of
// the range.
func dynamicFormula(stored, sheet string, names definedAs) bool {
	dynamic, ok := engine.StoredDynamic(formula.TableShapes(stored), func(name string) (string, bool) { return names(name, sheet) })
	if !ok {
		return formula.Spills(stored) || formula.LambdaFamily(stored) != ""
	}
	return dynamic
}

// definedAs reads the names as they are now.
func (e *Editor) definedAs(name, sheet string) (string, bool) {
	text, found := "", false
	for _, n := range e.f.GetDefinedName() {
		if !strings.EqualFold(n.Name, name) {
			continue
		}
		own := strings.EqualFold(n.Scope, sheet)
		if own || !found && (n.Scope == "" || strings.EqualFold(n.Scope, "Workbook")) {
			text, found = strings.TrimPrefix(n.RefersTo, "="), true
		}
		if own {
			break
		}
	}
	return text, found
}

func (s *StreamEditor) definedAs(name, sheet string) (string, bool) {
	text, found := "", false
	for _, n := range s.wb.Names {
		if !strings.EqualFold(n.Name, name) {
			continue
		}
		own := strings.EqualFold(n.Scope, sheet)
		if own || !found && n.Scope == "" {
			text, found = strings.TrimPrefix(n.Ref, "="), true
		}
		if own {
			break
		}
	}
	return text, found
}
