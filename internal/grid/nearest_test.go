package grid

import "testing"

func TestNearest(t *testing.T) {
	names := []string{"Sales", "Översikt", "Q1 2026", "January", "Q2", "Data"}
	for _, x := range [][2]string{{"Sale", "Sales"}, {"sales ", "Sales"}, {"Oversikt", "Översikt"}, {"Q1_2026", "Q1 2026"}, {"Jnauary", "January"},
		{"Date", "Data"}, {"Q3", "Q2"}, {"Budget", ""}, {"X", ""}, {"", ""}, {"売上", ""}} {
		if got := Nearest(x[0], names); got != x[1] {
			t.Errorf("Nearest(%q) = %q, not %q", x[0], got, x[1])
		}
	}
}
