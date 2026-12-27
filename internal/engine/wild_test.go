package engine

import (
	"math/rand"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/testwork"
)

// slowMatch is what the wildcards mean, tried every way.
func slowMatch(p, t []rune) bool {
	switch {
	case len(p) == 0:
		return len(t) == 0
	case p[0] == '*':
		return slowMatch(p[1:], t) || len(t) > 0 && slowMatch(p, t[1:])
	case p[0] == '?':
		return len(t) > 0 && slowMatch(p[1:], t[1:])
	case p[0] == '~' && len(p) > 1 && strings.ContainsRune("*?~", p[1]):
		return len(t) > 0 && t[0] == p[1] && slowMatch(p[2:], t[1:])
	}
	return len(t) > 0 && t[0] == p[0] && slowMatch(p[1:], t[1:])
}

func TestWildcards(t *testing.T) {
	r := rand.New(rand.NewSource(1))
	word := func(of string, n int) string {
		b := make([]byte, r.Intn(n))
		for i := range b {
			b[i] = of[r.Intn(len(of))]
		}
		return string(b)
	}
	for i := 0; i < 200000; i++ {
		p, s := word("ab*?~*", 8), word("aab*~?", 9)
		if got, want := wildMatch(p, s), slowMatch([]rune(p), []rune(s)); got != want {
			t.Fatalf("%q on %q: %v, want %v", p, s, got, want)
		}
		want := -1
		for k := 0; k <= len(s) && want < 0; k++ {
			if slowMatch([]rune(p+"*"), []rune(s[k:])) {
				want = k
			}
		}
		if strings.HasSuffix(p, "~") {
			continue // the * added above would be escaped
		}
		if got := wildOf(p).find([]rune(s)); got != want {
			t.Fatalf("%q in %q: %d, want %d", p, s, got, want)
		}
	}
}

// Long texts and results far past a cell's length take no time and no
// gigabytes.
func TestLongTexts(t *testing.T) {
	for f, want := range map[string]string{
		`SEARCH("*z",REPT("a",32767))`:                             ErrValue,
		`SEARCH("a*b*z",REPT("ab",16000))`:                         ErrValue,
		`SEARCH("*b",REPT("a",32766)&"b")`:                         "1",
		`COUNTIF(A1:A9,"*a*b*c*d*")`:                               "0",
		`SUM(--ISNUMBER(MATCH("*a*a*a*a*a*z",REPT("a",32767),0)))`: "0",
		`LEN(SUBSTITUTE(REPT("a",32767),"a",REPT("b",32767)))`:     ErrValue,
		`LEN(SUBSTITUTE(REPT("a",32767),"a",""))`:                  "0",
		`LEN(SUBSTITUTE(REPT("a",10),"a",REPT("b",3276)))`:         "32760",
		`LEN(TEXTJOIN(REPT("-",32767),TRUE,SEQUENCE(20000)))`:      ErrCalc,
		`LEN(CONCAT(IF(SEQUENCE(20000),REPT("a",32767))))`:         ErrCalc,
	} {
		began := testwork.CPU()
		got := New(&mapBook{}).Eval("S", 1, 1, f)
		if s := show(got); s != want {
			t.Errorf("=%s: %s, want %s", f, s, want)
		}
		if d := testwork.CPU() - began; d > 2*time.Second {
			t.Errorf("=%s took %v", f, d)
		}
	}
}
