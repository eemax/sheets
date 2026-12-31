package engine

import (
	"strings"
	"testing"
)

func TestRepeatedLetName(t *testing.T) {
	e := New(newBook(nil))
	for _, f := range []string{
		"LET(x,2,x,5,x)",
		"IFERROR(_xlfn.LET(_xlpm.x,2,_xlpm.X,5,_xlpm.x),0)",
	} {
		if v := e.Eval("S", 1, 1, f); v.Str != ErrUnsupported || !strings.Contains(v.Why(), "twice") {
			t.Errorf("=%s gave %+v, want unknown with a repeated name", f, v)
		}
	}
	if v := e.Eval("S", 1, 1, "LET(x,2,LET(X,x+1,X)+x)"); v.Kind != Number || v.Num != 5 {
		t.Errorf("an inner LET may reuse x: %+v", v)
	}
}
