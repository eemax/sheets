package engine

import (
	"math"
	"testing"
)

// Rules of the math, date and finance functions beside the recorded cases:
// what Excel gave when asked, and what stays unknown on purpose ("?").
func TestMathRules(t *testing.T) {
	e := New(newBook(nil))
	for f, want := range map[string]Value{
		`MOD(0.5,0.0000000001)`:            num(9.99999817839013e-11),
		`MOD(-1E-16,3)`:                    num(0),
		`MOD(3E+15,2E+15)`:                 num(1e15),
		`(-1)^(1/2147483645)`:              num(-1),
		`(-1)^(1/2147483647)`:              errv(ErrNum),
		`(-1)^-4294967295`:                 errv(ErrNum),
		`MROUND(6.35,0.1)`:                 num(6.3),
		`MROUND(0.7,0.2)`:                  num(0.8),
		`ROUND(1.5,400)`:                   num(1.5),
		`ROUND(1.5,1E+10)`:                 errv("?"),
		`2.225E-308`:                       num(0),
		`DATE(10000,-1,1)`:                 num(2958405),
		`DATE(1900,1,60)`:                  num(60),
		`TIME(1,-40000,0)`:                 errv("?"),
		`SECOND(20001.5/86400)`:            num(21),
		`SECOND(20003.5/86400)`:            num(23),
		`HOUR(43199.5/86400)`:              num(12),
		`IRR({-100,39,59,55,20})`:          num(0.280948421159961),
		`IRR({-100,300,-250})`:             errv(ErrNum),
		`RATE(12,-100,1200)`:               num(0),
		`RATE(12,-100,1200,,,0.01)`:        errv("?"),
		`XIRR({-100,110},{1,366},-0.1)`:    errv("?"),
		`XIRR({0,-100,110},{1,1,366},0.3)`: num(4.4703483581543e-9),
		`ROWS(SEQUENCE(1048576,1024))`:     errv("?"),
	} {
		got := e.Eval("S", 1, 1, f)
		if got.Kind == Error && got.Str == ErrUnsupported {
			got = errv("?")
		}
		same := got.Kind == want.Kind && got.Str == want.Str
		if want.Kind == Number {
			same = same && math.Abs(got.Num-want.Num) <= 1e-12*math.Abs(want.Num)
		}
		if !same {
			t.Errorf("%s: got %+v, want %+v", f, got, want)
		}
	}
}
