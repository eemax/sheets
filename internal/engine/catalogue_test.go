package engine

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
)

// Every built-in outside the engine must stay unknown even to IFERROR.
// A misspelling, in contrast, really is #NAME? and can be caught.
func TestUnsupportedCatalogue(t *testing.T) {
	e := New(newBook(nil))
	for _, name := range formula.Functions() {
		if Has(name) {
			continue
		}
		text := formula.ToFile("IFERROR(" + name + "(1),42)")
		if v := e.Eval("Sheet1", 1, 1, text); v.Str != ErrUnsupported || !strings.Contains(v.Why(), name) {
			t.Errorf("%s = %+v (%s)", text, v, v.Why())
		}
	}
	if v := e.Eval("Sheet1", 1, 1, "IFERROR(ENCODEUR(1),42)"); v != num(42) {
		t.Errorf("misspelling = %+v", v)
	}
}
