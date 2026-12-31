package engine

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
)

func TestPrefixedCalls(t *testing.T) {
	e := New(newBook(nil))
	for _, name := range []string{"_xlfn.BRANDNEW", "_xlfn._xlws.New.Call", "_xll.MYADDIN", "_xll.SUM"} {
		text := "IFERROR(" + name + "(1),42)"
		if v := e.Eval("Sheet1", 1, 1, text); v.Str != ErrUnsupported || !strings.Contains(v.Why(), strings.ToUpper(name)) {
			t.Errorf("%s = %+v (%s)", text, v, v.Why())
		}
	}
	if v := e.Eval("Sheet1", 1, 1, "IFERROR(BRANDNEW(1),42)"); v != num(42) {
		t.Errorf("misspelling = %+v", v)
	}
}

func TestImportCallsSpill(t *testing.T) {
	for _, call := range []string{"IMPORTCSV(A1)", "IMPORTTEXT(A1)"} {
		stored := formula.ToFile(call)
		if dynamic, ok := StoredDynamic(stored, nil); !ok || !dynamic || !formula.Spills(stored) {
			t.Errorf("%s should be stored as a dynamic array", stored)
		}
	}
}
