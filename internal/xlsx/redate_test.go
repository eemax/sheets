package xlsx

import (
	"testing"
	"time"
)

func TestRedateText(t *testing.T) {
	d := func(y, m, day int) time.Time { return time.Date(y, time.Month(m), day, 0, 0, 0, 0, time.UTC) }
	for _, c := range []struct {
		text   string
		days   []time.Time
		months int
		want   string
	}{
		{"A day in June", []time.Time{d(2026, 6, 1), d(2026, 6, 30)}, 1, "A day in July"},
		{"Q4: October to December 2026", []time.Time{d(2026, 10, 1), d(2026, 12, 31)}, 3, "Q1: January to March 2027"},
		{"2026-02-01 to 2026-02-28", []time.Time{d(2026, 2, 1), d(2026, 2, 28)}, 1, "2026-03-01 to 2026-03-31"},
		// A quarter only of a rule that spans one, and other months' names stay.
		{"Q2, reported in June", []time.Time{d(2026, 4, 1), d(2026, 4, 30)}, 1, "Q2, reported in June"},
		{"You may enter Mayor or Q22", []time.Time{d(2026, 5, 1), d(2026, 5, 31)}, 1, "You may enter Mayor or Q22"},
	} {
		if got := redateText(c.text, c.days, func(x time.Time) time.Time { return addMonths(x, c.months) }); got != c.want {
			t.Errorf("%q: %q, want %q", c.text, got, c.want)
		}
	}
}
