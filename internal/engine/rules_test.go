package engine

import "testing"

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
		r, sure := compareText(c.a, c.b)
		if sure != c.sure || sure == certain && r != c.r {
			t.Errorf("%q, %q: got %d (certainty %d), want %d (%d)", c.a, c.b, r, sure, c.r, c.sure)
		}
		if back, s := compareText(c.b, c.a); s != sure || sure == certain && back != -r {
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
