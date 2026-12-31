package engine

import "testing"

// Leave room for one call and what the caller holds, but not for every
// temporary array ever made. Use evalOnce so the budget can start nearly
// full without making millions of values in each test.
func TestLambdaSpace(t *testing.T) {
	for _, tc := range []struct {
		f            string
		values, text int
		want         string
	}{
		{"SUM(MAP(SEQUENCE(20),LAMBDA(x,SUM((SEQUENCE(20)<=x)*SEQUENCE(20)))))", 125, 0, "1540"},
		{"SUM(BYROW(SEQUENCE(10,2),LAMBDA(x,SUM(x))))", 32, 0, "210"},
		{"SUM(BYCOL(SEQUENCE(2,10),LAMBDA(x,SUM(x))))", 32, 0, "210"},
		{"SUM(MAKEARRAY(10,2,LAMBDA(i,j,SUM(SEQUENCE(5)))))", 25, 0, "300"},
		{`SUM(MAP(SEQUENCE(20),LAMBDA(x,LEN(REPT("X",10)))))`, 41, 10, "200"},
		{`LEN(REDUCE("",SEQUENCE(20),LAMBDA(a,x,a&"X")))`, 21, 39, "20"},
		// The old accumulator and the new one have to fit at once,
		// along with the source and the single value stacked on it.
		{`ROWS(REDUCE("",SEQUENCE(20),LAMBDA(a,x,VSTACK(a,x))))`, 62, 0, "21"},
		{`ROWS(REDUCE("",SEQUENCE(20),LAMBDA(a,x,VSTACK(a,x))))`, 61, 0, spaceWhy},
		{`LET(held,SEQUENCE(10),ROWS(REDUCE("",SEQUENCE(20),LAMBDA(a,x,VSTACK(a,x)))))`, 71, 0, spaceWhy},
		// SCAN retains the earlier texts too, and a LAMBDA can
		// keep the argument of an earlier call alive.
		{`ROWS(SCAN("",SEQUENCE(20),LAMBDA(a,x,a&"X")))`, 41, 39, spaceWhy},
		{`ROWS(MAP(SEQUENCE(20),LAMBDA(x,REPT("X",10))))`, 41, 199, spaceWhy},
		{`LET(fn,LAMBDA(x,LAMBDA(y,SUM(x)+y))(SEQUENCE(10)),fn(SUM(SEQUENCE(10))))`, 19, 0, spaceWhy},
	} {
		e := New(newBook(nil))
		e.space = formulaSpace{values: formulaValues - tc.values, text: formulaText - tc.text}
		n, err := Parse(tc.f)
		if err != nil {
			t.Fatal(err)
		}
		run := func() (got string) {
			defer func() {
				if p := recover(); p != nil {
					if _, ok := p.(outOfSpace); !ok {
						panic(p)
					}
					got = spaceWhy
				}
			}()
			v, _ := e.evalOnce("Sheet1", 1, 1, n, true, Area{1, 1, 1, 1})
			return show(v)
		}
		if got := run(); got != tc.want {
			t.Errorf("%s: %s, want %s", tc.f, got, tc.want)
		}
	}
}

func TestLambdaWatchWithoutCells(t *testing.T) {
	e := New(newBook(nil))
	e.Watch = func() bool { return e.Work() > 1 }
	if v := e.Eval("Sheet1", 1, 1, "SUM(MAKEARRAY(10000,1,LAMBDA(i,j,1)))"); v.Why() != OutOfTime || e.Work() > 3000 {
		t.Fatalf("%s after %d steps", show(v), e.Work())
	}
	e.Watch = nil
	e.Resume()
	if v := e.Eval("Sheet1", 1, 1, "SUM(MAKEARRAY(10,1,LAMBDA(i,j,1)))"); show(v) != "10" {
		t.Fatalf("after resuming: %s", show(v))
	}
}
