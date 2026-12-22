package formula_test

import (
	"testing"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// TestLoadableInFiles holds the rule to the formulas both Excels were given
// in a file: what opens is never refused, and what does not is.
func TestLoadableInFiles(t *testing.T) {
	for _, r := range excel.Refusals {
		if r.Formula == "" {
			continue
		}
		err := formula.Loadable(r.Formula)
		if !r.Refused && err != nil {
			t.Errorf("Excel opens =%s, and it is refused: %v", r.Formula, err)
		}
		if r.Refused && err == nil && formula.Check(r.Formula) == nil {
			t.Errorf("Excel does not open =%s, and it passes", r.Formula)
		}
	}
}
