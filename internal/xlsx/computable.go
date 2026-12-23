package xlsx

import (
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
)

// computable tells whether the engine can compute a formula at all; if
// not, why. (Whether it then does, and agrees with Excel, is the judge's
// to find out.)
func computable(text string, rs *resolver, sheet string) (bool, string) {
	return computableWith(text, rs, sheet, map[*nameDef]bool{})
}

// computableWith is computable with the names looked into already: a LAMBDA may
// call itself.
func computableWith(text string, rs *resolver, sheet string, seen map[*nameDef]bool) (bool, string) {
	d := formula.DepsOf(text)
	switch {
	case d.Multi:
		return false, "it reads several sheets at once, which the sheets calculator cannot"
	case len(d.Tables) > 0:
		// Those translated into cells do not get here (see calcText).
		name := d.Tables[0]
		if name == "" {
			name = "a table"
		}
		return false, "it uses a reference into " + name + " that the sheets calculator cannot place (outside the table's rows, or to a column it does not have)"
	}
	for _, fn := range formula.CalledFunctions(text) {
		if formula.IsFunction(fn) && !engine.Has(fn) {
			return false, fn + " is not supported by the sheets calculator"
		}
	}
	for _, n := range d.Names {
		if def := rs.lookup(n, sheet); def != nil && !seen[def] {
			seen[def] = true
			if ok, why := computableWith(def.text, rs, sheet, seen); !ok {
				return false, "it uses the name " + n + ": " + why
			}
		}
	}
	return true, ""
}

// lookup finds the definition of a workbook name as seen from sheet.
func (rs *resolver) lookup(name, sheet string) *nameDef {
	defs := rs.names[strings.ToLower(name)]
	var def *nameDef
	for i := range defs {
		if defs[i].scope == strings.ToLower(sheet) || defs[i].scope == "" && def == nil {
			def = &defs[i]
		}
	}
	return def
}
