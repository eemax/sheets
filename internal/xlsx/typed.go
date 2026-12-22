package xlsx

import (
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/xuri/excelize/v2"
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
	if i := strings.LastIndex(name, "!"); i >= 0 {
		sheet, name = name[:i], name[i+1:] // Rates!Tax
	}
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
	return s.wb.Defined(sheet)(name)
}

// withoutAt takes the @ a person typed off a plain formula, but where it
// changes what the formula reads: =SUM(@A2:A9).
func withoutAt(stored string) string {
	if !strings.Contains(stored, "SINGLE") {
		return stored
	}
	return formula.WithoutSingle(stored, engine.NeededSingles(formula.TableShapes(stored)))
}

// arrayOver makes a formula an array formula over ref. The two are given
// apart: together, excelize works out what each cell of ref would compute,
// which sheets has no use for, and fails where the formula is a name that
// stands for no range (=Twice, for Data!A1:A8*2).
func arrayOver(ref string) []excelize.FormulaOpts {
	t := excelize.STCellFormulaTypeArray
	return []excelize.FormulaOpts{{Type: &t}, {Ref: &ref}}
}

// asPlain is the text that, typed, stores a formula as the plain one it is
// elsewhere: with the @ Excel shows.
func (e *Editor) asPlain(text, sheet string) string {
	return engine.WithAt(text, func(name string) (string, bool) { return e.definedAs(name, sheet) })
}
