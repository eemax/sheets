package engine

import (
	"fmt"
	stdslices "slices"
	"strconv"
	"strings"
	"testing"
)

// Text order: what both Excels gave, and what stays unknown because they
// differ. A hyphen alone must not: only where the answer hangs on it.
func TestCompareText(t *testing.T) {
	for _, c := range []struct {
		a, b string
		r    int
		sure certainty
	}{
		{"é", "f", -1, certain}, {"e", "é", -1, certain}, {"éa", "eb", -1, certain},
		{"ß", "SS", 0, certain}, {"_", "1", -1, certain}, {"1", "a", -1, certain},
		{"x-1", "x-2", -1, certain}, {"e-mail", "f", -1, certain}, {"e-mail", "apple", 1, certain},
		{"co-op", "co-op", 0, certain}, {"CO-OP", "co-op", 0, certain},
		{"co-op", "coop", -1, differing}, {"e-mail", "else", -1, differing}, {"don't", "dont", -1, differing},
		{"a—b", "ab", -1, differing}, {"å", "ä", 0, differing},
		{"æ", "ae", 0, uncertain}, {"þ", "th", 0, uncertain}, {"þ", "s", 1, certain}, {"x²", "x2", 0, uncertain},
		{"İ", "i", 1, certain}, {"a\u00a0b", "a b", 0, uncertain},
	} {
		r, sure := (*textOrder)(nil).compareText(c.a, c.b)
		if sure != c.sure || sure == certain && r != c.r {
			t.Errorf("%q, %q: got %d (certainty %d), want %d (%d)", c.a, c.b, r, sure, c.r, c.sure)
		}
		if back, s := (*textOrder)(nil).compareText(c.b, c.a); s != sure || sure == certain && back != -r {
			t.Errorf("%q, %q: %d one way and %d the other (certainty %d, %d)", c.a, c.b, r, back, sure, s)
		}
	}
}

// Hyphenated words leave a sort, a lookup or a count known where their
// place against the others does not depend on the hyphen.
func TestHyphensStayKnown(t *testing.T) {
	e := New(newBook(nil))
	for f, want := range map[string]Value{
		`TEXTJOIN(",",TRUE,SORT({"x-ray";"e-mail";"apple";"t-shirt";"zebra"}))`: str("apple,e-mail,t-shirt,x-ray,zebra"),
		`TEXTJOIN(",",TRUE,SORT({"AB-3";"AB-1";"AB-2"}))`:                       str("AB-1,AB-2,AB-3"),
		`XLOOKUP("e-mail",{"email","e-mail","fax"},{1,2,3})`:                    num(2),
		`XLOOKUP("coop",{"co-op","coop"},{1,2})`:                                num(2),
		`SUM(COUNTIF(A1,"co-op"))`:                                              num(0),
		`XMATCH("m",{"e-mail","fax","zebra"},-1)`:                               num(2),
		`XMATCH("e",{"apple","e-mail","zebra"},-1)`:                             num(1),
		`ROWS(UNIQUE({"co-op";"coop";"CO-OP"}))`:                                num(2),
	} {
		if got := e.Eval("Sheet1", 1, 1, f); got.Kind != want.Kind || got.Str != want.Str || got.Num != want.Num {
			t.Errorf("%s: got %+v, want %+v", f, got, want)
		}
	}
	for _, f := range []string{`TEXTJOIN(",",TRUE,SORT({"coop";"co-op"}))`, `XMATCH("coop",{"co-op","zebra"},-1)`, `"co-op"<"coop"`} {
		if got := e.Eval("Sheet1", 1, 1, f); got.Str != ErrUnsupported {
			t.Errorf("%s: got %+v, want unknown", f, got)
		}
	}
}

// The last step's bar is in binary exponents: 50 below the larger term.
func TestNearZero(t *testing.T) {
	for _, c := range []struct{ p, q, want float64 }{
		{1, -(1 - 0x1p-50), 0}, {1, -(1 - 0x1p-49), 0x1p-49},
		{1000, -(1000 - 0x1p-41), 0}, {1000, -(1000 - 0x1p-40), 0x1p-40},
		{3, 4, 7}, {0, 0, 0}, {0.1 + 0.2, -0.3, 0},
	} {
		if got := nearZero(c.p, c.q); got != c.want {
			t.Errorf("%g%+g: got %g, want %g", c.p, c.q, got, c.want)
		}
	}
	e := New(newBook(nil))
	for f, zero := range map[string]bool{
		"0.1+0.2-0.3": true, "(0.1+0.2-0.3)": false, "0.1+0.2-0.3=0": false, "ABS(0.1+0.2-0.3)": false, "0.1+0.2-0.3+0": false,
	} {
		got := e.Eval("Sheet1", 1, 1, f)
		if got.Kind == Number && (got.Num == 0) != zero || got.Kind == Bool && got.Bool != zero {
			t.Errorf("%s: got %+v; nothing left over: %v", f, got, zero)
		}
	}
}

// TestHyphenLists: over every short list of words with and without hyphens,
// a lookup and a sort answer where Excel's two systems agree on the result,
// and only there. What each system gives is worked out here one by one, with
// the order of two texts alone taken from the engine.
func TestHyphenLists(t *testing.T) {
	words := []string{"co-op", "coop", "co-ops", "m", "e-mail", "else"}
	order := func(s textSystem) func(a, b string) int {
		o := &textOrder{system: s}
		return func(a, b string) int { r, _ := o.compareText(a, b); return r }
	}
	cmps := []func(a, b string) int{order(macSystem), order(windowsSystem)}
	// next is XMATCH with -1 or 1: the first equal one, or the first of the
	// nearest on that side; 0 for none.
	next := func(cmp func(a, b string) int, list []string, x string, side int) int {
		best := 0
		for i, w := range list {
			if w == x {
				return i + 1
			}
			if cmp(w, x)*side > 0 && (best == 0 || cmp(w, list[best-1])*side < 0) {
				best = i + 1
			}
		}
		return best
	}
	e := New(newBook(nil))
	answered, unknown := 0, 0
	check := func(f string, one, other Value) {
		t.Helper()
		got := e.Eval("Sheet1", 1, 1, f)
		same := sameValue(one, other)
		switch {
		case same && !sameValue(got, one):
			t.Errorf("%s: got %+v, both systems give %+v", f, got, one)
		case !same && got.Str != ErrUnsupported:
			t.Errorf("%s: got %+v, the systems give %+v and %+v", f, got, one, other)
		}
		if same {
			answered++
		} else {
			unknown++
		}
	}
	n := len(words)
	for k := 0; k < n*n*n; k++ {
		list := []string{words[k/n/n], words[k/n%n], words[k%n]}
		text := `{"` + strings.Join(list, `";"`) + `"}`
		var sorted [2]Value
		for i, cmp := range cmps {
			s := stdslices.Clone(list)
			stdslices.SortStableFunc(s, cmp)
			sorted[i] = str(strings.Join(s, ","))
		}
		check(`TEXTJOIN(",",TRUE,SORT(`+text+`))`, sorted[0], sorted[1])
		for _, x := range []string{"coop", "fax", "co-op"} {
			for _, side := range []int{-1, 1} {
				var at [2]Value
				for i, cmp := range cmps {
					at[i] = num(float64(next(cmp, list, x, side)))
				}
				check(fmt.Sprintf(`IFNA(XMATCH("%s",%s,%d),0)`, x, text, side), at[0], at[1])
			}
		}
	}
	if answered == 0 || unknown == 0 {
		t.Errorf("%d answered and %d unknown: the lists test one side alone", answered, unknown)
	}
}

// TestSearchPastBlanks: MATCH's binary search in ranges with blanks, asked of
// both Excels on data of its own (300 formulas, all as approxIndex has it).
// These are the ones that tell the rule from its neighbours.
func TestSearchPastBlanks(t *testing.T) {
	for _, c := range []struct {
		x    float64
		list string
		at   int
	}{
		{4, `5 8 . . . 3 7 . 2 T a . . . 5 3 6 5 T 2`, 6},
		{2, `. 6 1 a a 8 . . . . . 4 2 T 3`, 3},
		{3, `1 . 2 1 7 1 5 . 1 . . 9 5 T 8 . a . . 9 2`, 9},
		{2, `. . 4 1 4 5 7 7 . a 5 8 4 3 8 . 8 4`, 0},
		{1, `3 1 . 4 .`, 2},
		{3, `. . 3 7 . 2 T a . . . 5 3 6 5 T 2 T`, 6},
		{3, `3 10 1 . a 45322 10`, 3},
		{2, `4 1 7 1 m 5 1 # 4 z`, 0},
		{4, `1 3 2 2 2 4 3 T m 1 2 4 1 4 2 4 4 # 3 1 T 4`, 17},
	} {
		var vals []Value
		for _, w := range strings.Fields(c.list) {
			switch n, err := strconv.ParseFloat(w, 64); {
			case err == nil:
				vals = append(vals, num(n))
			case w == ".":
				vals = append(vals, Value{})
			case w == "T":
				vals = append(vals, boolean(true))
			case w == "#":
				vals = append(vals, errv(ErrNA))
			default:
				vals = append(vals, str(w))
			}
		}
		e := New(newBook(nil))
		if got := (&ctx{e: e}).approxIndex(vals, 1, len(vals), num(c.x), false) + 1; got != c.at {
			t.Errorf("MATCH(%v,{%s}): got %d, want %d", c.x, c.list, got, c.at)
		}
	}
}

// TestUnusedFallback: a fallback the calculator cannot work out leaves the
// formula unknown only where an element takes it.
func TestUnusedFallback(t *testing.T) {
	e := New(newBook(map[string]any{"A2": "5", "A3": "6", "A4": "7"}))
	for f, known := range map[string]bool{
		`SUMPRODUCT(IFERROR({1;2;3}*1,TEXT(1,"[$-41D]mmmm")))`:           true,
		`SUMPRODUCT(IFERROR({1;#N/A;3}*1,TEXT(1,"[$-41D]mmmm")))`:        false,
		`SUMPRODUCT(IFNA(MATCH({5;6},{5;6;7},0),TEXT(1,"[$-41D]mmmm")))`: true,
		`SUMPRODUCT(IFNA(MATCH({5;9},{5;6;7},0),TEXT(1,"[$-41D]mmmm")))`: false,
	} {
		if got := e.Eval("Sheet1", 1, 1, f); (got.Str != ErrUnsupported) != known {
			t.Errorf("%s: got %+v, want known: %v", f, got, known)
		}
	}
}
