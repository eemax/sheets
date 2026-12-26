package engine

import (
	"github.com/eemax/sheets/internal/formula"
	"testing"
)

func TestRecordedFormulasLoad(t *testing.T) {
	_, all := readExcel(t)
	for _, a := range all {
		for _, c := range a.Cases {
			if err := formula.Loadable(formula.ToFile(c.Formula)); err != nil {
				t.Errorf("%s: %v", c.Formula, err)
			}
		}
	}
}
