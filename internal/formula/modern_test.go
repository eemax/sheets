package formula

import "testing"

// What desktop Excel stored for each formula typed (docs/excel-oracle.md, try).
func TestModernForms(t *testing.T) {
	for _, x := range [][2]string{
		{"BYROW(D!A1:C3,SUM)", "_xlfn.BYROW(D!A1:C3,_xleta.SUM)"},
		{"LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(2)", "_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(2)"},
		{"LET(f,SUM,f(1,2))", "_xlfn.LET(_xlpm.f,_xleta.SUM,_xlpm.f(1,2))"},
		{"GROUPBY(S!A2:A13,S!C2:C13,HSTACK(SUM,COUNT))", "_xlfn.GROUPBY(S!A2:A13,S!C2:C13,_xlfn.HSTACK(_xleta.SUM,_xleta.COUNT))"},
		{"SUM(V!A1:.G12)", "SUM(_xlfn._TRO_TRAILING(V!A1:G12))"},
		{"SUM(V!A1.:G12)", "SUM(_xlfn._TRO_LEADING(V!A1:G12))"},
		{"ROWS(V!A.:.G)", "ROWS(_xlfn._TRO_ALL(V!A:G))"},
		{"SUM('My V'!4:.8)", "SUM(_xlfn._TRO_TRAILING('My V'!4:8))"},
		{"SUM(D!$A$1:.$A$20)", "SUM(_xlfn._TRO_TRAILING(D!$A$1:$A$20))"},
		{"SWITCH(\"b\",\"a\",SUM,\"b\",MAX)(1,2,3)", "_xlfn.SWITCH(\"b\",\"a\",_xleta.SUM,\"b\",_xleta.MAX)(1,2,3)"},
		{"LAMBDA(f,f(D!A1:A8))(MAX)", "_xlfn.LAMBDA(_xlpm.f,_xlpm.f(D!A1:A8))(_xleta.MAX)"},
		{"LET(f,LAMBDA(g,x,g(x)),f(ABS,-2))", "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.g,_xlpm.x,_xlpm.g(_xlpm.x)),_xlpm.f(_xleta.ABS,-2))"},
		{"LET(f,LAMBDA(n,IF(n<2,1,n*f(n-1))),f(5))", "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n<2,1,_xlpm.n*f(_xlpm.n-1))),_xlpm.f(5))"},
		{"MAP(D!F1:F3,LAMBDA(d,YEAR(d)))", "_xlfn.MAP(D!F1:F3,_xlfn.LAMBDA(_xlpm.d,YEAR(_xlpm.d)))"},
		{"IF(TRUE,LAMBDA(x,x+1),SUM)(5)", "IF(TRUE,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xleta.SUM)(5)"},
		// A function goes before a name of LET when called, unless a file marks it.
		{"LET(sum,5,SUM(1,sum))", "_xlfn.LET(_xlpm.sum,5,SUM(1,_xlpm.sum))"},
		{"LET(rate,LAMBDA(x,x*2),_xlpm.rate(5))", "_xlfn.LET(_xlpm.rate,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2),_xlpm.rate(5))"},
		// A name of the workbook stays one, though a function is called so.
		{"SUM(Price)", "SUM(Price)"},
		{"LET(p,Price,p*2)", "_xlfn.LET(_xlpm.p,Price,_xlpm.p*2)"},
		{"IF(A1,Rate,2)", "IF(A1,Rate,2)"},
		{"A1:B2*.5", "A1:B2*.5"},
	} {
		if got := ToFile(x[0]); got != x[1] {
			t.Errorf("%s is stored as %s, want %s", x[0], got, x[1])
		}
		held := FromFile(x[1])
		if got := ToFile(held); got != x[1] {
			t.Errorf("%s, read and stored again, is %s", x[1], got)
		}
		if got := ShowAt(held); got != x[0] {
			t.Errorf("%s is shown as %s, want %s", x[1], got, x[0])
		}
	}
}
