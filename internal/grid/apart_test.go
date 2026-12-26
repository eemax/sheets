package grid

import (
	"strings"
	"testing"
)

func TestNumbersApart(t *testing.T) {
	x, y := 0.1, 0.2
	for _, c := range []struct {
		a, b   float64
		f      Format
		wa, wb string
	}{
		{45352, 45352.5, Format{Kind: Date}, "2024-03-01", "2024-03-01 12:00"},
		{0.12, 0.121, Format{Kind: Percent}, "12%", "12.1%"},
		{0.12, 0.12000000000000001, Format{Kind: Percent}, "12%", "12.000000000000001%"},
		{x + y, 0.3, Format{}, "0.30000000000000004", "0.3"},
		{45352.5, 45352.50000000001, Format{Kind: DateTime}, "45352.5", "45352.50000000001"},
		{5, 6, Format{}, "5", "6"},
	} {
		a, b := NumbersApart(c.a, c.f, false, c.b, c.f, false)
		if a != c.wa || b != c.wb {
			t.Errorf("%v and %v: %q and %q, want %q and %q", c.a, c.b, a, b, c.wa, c.wb)
		}
		if a == b && c.a != c.b {
			t.Errorf("%v and %v read alike: %q", c.a, c.b, a)
		}
	}
}

func TestCutApart(t *testing.T) {
	long := strings.Repeat("é mot ", 60)
	for _, c := range [][2]string{{long + "yes", long + "no"}, {long, long + "and more"}, {"a", "b"}, {"SUM(" + long + ", A1)", "SUM(" + long + ", A2)"}} {
		a, b := CutApart(c[0], c[1], 40)
		if a == b || len([]rune(a)) > 40 || len([]rune(b)) > 40 || strings.ContainsRune(a+b, '\uFFFD') {
			t.Errorf("%q and %q", a, b)
		}
	}
	if a, b := CutApart(long, long, 40); a != b || a != Truncate(long, 40) {
		t.Errorf("the same: %q and %q", a, b)
	}
}
