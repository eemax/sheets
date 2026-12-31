package formula

import (
	"strings"
	"testing"
)

func TestLetEntry(t *testing.T) {
	for _, f := range []string{
		"LET(x,2,x,5,x)",
		"IF(TRUE,let( År ,SUM(1,2),y,{2,3}, år,3,y),0)",
		"LET(x,2,LET(a,3,A,4,a))",
		"LET(_xlpm.k2,3,K2,4,k2)",
	} {
		if err := Check(f); err == nil || !strings.Contains(err.Error(), "twice") {
			t.Errorf("=%s: want a repeated name, got %v", f, err)
		}
	}
	for _, f := range []string{
		`LET("x",5,x)`, "LET(,5,1)", "LET([x],5,x)", "LET(x+1,5,1)", "LET(x,1,A1:B1,2,x)",
		"LET(€x,1,2)", "LET(" + strings.Repeat("a", 256) + ",1,2)",
	} {
		if Check(f) == nil {
			t.Errorf("=%s has no name in a name's place", f)
		}
	}
	for _, f := range []string{
		"LET(x,1,LET(X,x+1,X))+LET(x,3,x)", "LET(x,1,y,x,x+y)",
		`LET(x,"LET(x,2,x,3,x)",x)`, "LET(x,1,y,{1,2;3,4},SUM(x,y))",
		"LET(A1,55,A1)", "LET(c,5,c+2)", "LET(r1c1,2,r1c1)",
		`LET(\x,5,\x+1)`, "LET(x?,5,x?+1)", "LET(år,5,år+1)",
		"_xlfn.LET(_xlpm.r2,5,_xlpm.r2)", "LET(_xlpm.x.y,5,_xlpm.x.y)",
	} {
		if err := Check(f); err != nil {
			t.Errorf("=%s: %v", f, err)
		}
	}
}
