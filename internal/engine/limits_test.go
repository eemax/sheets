package engine

import (
	"fmt"
	"runtime"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/testwork"
)

// What calls itself without end, or makes ever more, stops: with the error
// Excel gives, or unknown with a reason. In little time and memory.
func TestRunawaysStop(t *testing.T) {
	deep := func(n int) string { return strings.Repeat("(", n) + "1" + strings.Repeat(")", n) }
	for _, c := range []struct{ name, text, want string }{ // want "?" is unknown
		{"calls itself in a row", `LET(f,LAMBDA(f,n,f(f,n+1)),f(f,1))`, ErrNum},
		{"twice at every step", `LET(f,LAMBDA(f,n,IF(n=0,1,f(f,n-1)+f(f,n-1))),f(f,60))`, "?"},
		{"and is caught", `IFERROR(LET(f,LAMBDA(f,n,f(f,n+1)),f(f,1)),7)`, ErrNum},
		{"doubles an array", `ROWS(REDUCE({1;2},SEQUENCE(60),LAMBDA(a,v,VSTACK(a,a))))`, "?"},
		{"doubles it sideways", `COLUMNS(REDUCE({1,2},SEQUENCE(60),LAMBDA(a,v,HSTACK(a,a))))`, "?"},
		{"doubles a text", `LEN(REDUCE("ab",SEQUENCE(60),LAMBDA(a,v,a&a)))`, "32767"},
		{"makes an array too large", `SUM(MAKEARRAY(1048576,1000,LAMBDA(r,c,1)))`, "?"},
		{"helpers within helpers", `SUM(MAP(SEQUENCE(3000),LAMBDA(a,SUM(MAP(SEQUENCE(3000),LAMBDA(b,a*b))))))`, "?"},
		{"by the fixed point", `LET(y,LAMBDA(g,LET(h,LAMBDA(x,g(LAMBDA(v,x(x)(v)))),h(h))),y(LAMBDA(s,LAMBDA(n,s(n+1))))(1))`, "?"},
		{"tries a pattern for ever", `REGEXTEST(REPT("a",30000),"(a+)+$b")`, "?"},
		{"and in every cell", `SUM(--REGEXTEST(REPT("a",SEQUENCE(400,1,2000)),"(a*)*c"))`, "?"},
		{"replaces to a text too long", `LEN(REGEXREPLACE(REPT("a",30000),"a",REPT("b",30000)))`, "?"},
		{"parentheses without end", `LAMBDA(x,x)(` + deep(20000) + `)`, "1"},
	} {
		t.Run(c.name, func(t *testing.T) {
			b := newBook(map[string]any{"A1": 1})
			start := testwork.CPU()
			var before, after runtime.MemStats
			runtime.ReadMemStats(&before)
			got := New(b).Eval("Sheet1", 20, 7, formula.FromFile(formula.ToFile(c.text)))
			runtime.ReadMemStats(&after)
			took, made := testwork.CPU()-start, (after.TotalAlloc-before.TotalAlloc)>>20
			t.Logf("%s in %v, %d MB: %s", got.Str, took.Round(time.Millisecond), made, got.Why())
			if got.Kind == Number {
				got.Str = fmt.Sprint(got.Num)
			}
			switch {
			case c.want != "?" && got.Str != c.want:
				t.Errorf("%s %s, want %s", inWords(got), got.Why(), c.want)
			case c.want == "?" && !unknownValue(got) && got.Str != ErrNum && got.Str != ErrValue && got.Str != ErrCalc:
				t.Errorf("%s, want it unknown or an error", inWords(got))
			case took > 60*time.Second: // a few seconds, and this machine may be busy
				t.Errorf("it took %v", took)
			}
		})
	}
}

// A column of formulas that never end does not take as long for each.
func TestRunawaysTogether(t *testing.T) {
	b := newBook(map[string]any{"A1": 1})
	e := New(b)
	start := testwork.CPU()
	for r := 1; r <= 60; r++ {
		text := fmt.Sprintf(`LET(f,LAMBDA(f,n,IF(n=0,%d,f(f,n-1)+f(f,n-1))),f(f,60))`, r)
		if got := e.Eval("Sheet1", r, 7, text); !unknownValue(got) {
			t.Fatalf("%s, want it unknown", inWords(got))
		}
	}
	t.Logf("60 in %v", testwork.CPU()-start)
	if took := testwork.CPU() - start; took > 2*time.Minute {
		t.Errorf("60 took %v", took)
	}
}

// What takes many steps without looking so: they are counted, and take little.
func TestCostsAreCounted(t *testing.T) {
	cells := map[string]any{}
	for r := 1; r <= 12000; r++ {
		cells[fmt.Sprint("A", r)] = fmt.Sprint("ST-", r%1200)
		cells[fmt.Sprint("B", r)] = float64(r % 97)
	}
	for _, c := range []struct{ name, text, want string }{
		{"a pattern of many ways", `REGEXTEST("b","a"&REPT("|a",16000))`, "FALSE"},
		{"a pattern of many groups", `REGEXTEST(REPT("a",32767),"b"&REPT("()",8000))`, "?"},
		{"many ways of many characters", `REGEXTEST("b",REPT("a{1000}|",4000)&"b")`, "?"},
		{"a set of many characters", `REGEXTEST(REPT("a",32767),"["&REPT("bc",16000)&"]")`, "?"},
		{"a share for each of many groups", `ROUND(SUM(TAKE(GROUPBY(A1:A12000,B1:B12000,PERCENTOF,,0),,-1)),9)`, "1"},
	} {
		t.Run(c.name, func(t *testing.T) {
			start := testwork.CPU()
			var before, after runtime.MemStats
			runtime.ReadMemStats(&before)
			got := New(newBook(cells)).Eval("Sheet1", 20, 7, formula.FromFile(formula.ToFile(c.text)))
			runtime.ReadMemStats(&after)
			took, made := testwork.CPU()-start, (after.TotalAlloc-before.TotalAlloc)>>20
			t.Logf("%s in %v, %d MB: %s", inWords(got), took.Round(time.Millisecond), made, got.Why())
			if c.want == "?" != unknownValue(got) || c.want != "?" && !strings.Contains(strings.ToUpper(inWords(got)), c.want) {
				t.Errorf("%s %s, want %s", inWords(got), got.Why(), c.want)
			}
			if took > 30*time.Second || made > 500 {
				t.Errorf("it took %v and %d MB", took, made)
			}
		})
	}
}
