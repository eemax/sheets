package grid

import "testing"

func TestNearest(t *testing.T) {
	names := []string{"Sales", "Översikt", "Q1 2026", "January", "Q2", "Data"}
	for _, x := range [][2]string{{"Sale", "Sales"}, {"sales ", "Sales"}, {"Oversikt", "Översikt"}, {"Q1_2026", "Q1 2026"}, {"Jnauary", "January"},
		{"Date", ""}, {"Data ", "Data"}, {"Q3", ""}, {"Q-2", "Q2"}, {"Budget", ""}, {"X", ""}, {"", ""}, {"売上", ""}} {
		if got := Nearest(x[0], names); got != x[1] {
			t.Errorf("Nearest(%q) = %q, not %q", x[0], got, x[1])
		}
	}
}

func TestNearestSeries(t *testing.T) {
	for _, pair := range [][2]string{
		{"Q1", "Q2"}, {"2027", "2028"}, {"FY24", "FY25"}, {"Week 1", "Week 2"},
		{"Sales", "Sales2"}, {"Week 9 totals", "Week 10 totals"}, {"Region A", "Region B"},
		{"Region-Å", "Region-Ö"}, {"Jan", "Jun"}, {"September", "November"}, {"Jan 2027", "JUN 2027"},
		{"Tax", "Fax"}, {"East", "Eats"},
	} {
		if Nearest(pair[0], []string{pair[1]}) != "" || Nearest(pair[1], []string{pair[0]}) != "" {
			t.Errorf("%q and %q should not be mistaken for each other", pair[0], pair[1])
		}
	}
	for _, pair := range [][2]string{
		{"Salex", "Sales"}, {"Slaes2", "Sales2"}, {"Reigon A", "Region A"}, {"Jna 2027", "Jan 2027"},
	} {
		if got := Nearest(pair[0], []string{pair[1]}); got != pair[1] {
			t.Errorf("Nearest(%q) = %q, not %q", pair[0], got, pair[1])
		}
	}
}
