package series

import (
	"fmt"
	"strings"
	"testing"
)

// What desktop Excel gave, as recorded in internal/cli/testdata/excel-edits
// (series-type-*, series-steps, series-more-weekdays): from 31 January 2026, a
// Friday, 29 February 2024, 28 February 2025.
func TestStepsAsExcel(t *testing.T) {
	for _, c := range []struct {
		step string
		from float64
		want string
	}{
		{"day", 46053, "46053 46054 46055 46056 46057 46058 46059 46060 46061 46062 46063"},
		{"weekday", 46053, "46053 46055 46056 46057 46058 46059 46062 46063 46064 46065 46066"},
		{"weekday", 46024, "46024 46027 46028 46029 46030 46031 46034 46035 46036 46037 46038"},
		{"month", 46053, "46053 46081 46112 46142 46173 46203 46234 46265 46295 46326 46356"},
		{"month", 46024, "46024 46055 46083 46114 46144 46175 46205 46236 46267 46297 46328"},
		// The Series dialog keeps the day (series-more-weekdays); the menu's Fill
		// Months would go on by month ends from the last day of a short month.
		{"month", 45716, "45716 45744 45775 45805 45836 45866"},
		{"year", 46053, "46053 46418 46783 47149 47514 47879 48244 48610 48975 49340 49705"},
		{"year", 45351, "45351 45716 46081 46446 46812 47177 47542 47907 48273 48638 49003"},
	} {
		step, err := ParseStep(c.step)
		if err != nil {
			t.Fatal(err)
		}
		s, err := New([]Seed{{Kind: Date, Num: c.from}}, nil, step, false)
		if err != nil {
			t.Fatal(err)
		}
		got := []string{fmt.Sprint(c.from)}
		for i := 1; i < len(strings.Fields(c.want)); i++ {
			v, err := s.At(i)
			if err != nil {
				t.Fatal(err)
			}
			got = append(got, fmt.Sprint(v.Num))
		}
		if g := strings.Join(got, " "); g != c.want {
			t.Errorf("%s from %v:\n%s, Excel\n%s", c.step, c.from, g, c.want)
		}
	}
}

func TestParseStep(t *testing.T) {
	for in, want := range map[string]Step{"5": {5, ""}, "-0.5": {-0.5, ""}, "week": {7, "day"}, "3 months": {3, "month"}, "quarter": {3, "month"}, "2 years": {2, "year"}, "-1 day": {-1, "day"}} {
		if got, err := ParseStep(in); err != nil || got != want {
			t.Errorf("%q: %v %v, want %v", in, got, err, want)
		}
	}
	for _, in := range []string{"", "fortnight", "0", "1.5 months", "NaN", "Inf"} {
		if got, err := ParseStep(in); err == nil {
			t.Errorf("%q is taken: %v", in, got)
		}
	}
}

// A series that leaves the dates Excel has says so.
func TestPastExcelsDates(t *testing.T) {
	s, err := New([]Seed{{Kind: Date, Num: 2958465}}, nil, Step{1, "month"}, false)
	if err != nil {
		t.Fatal(err)
	}
	if v, err := s.At(1); err == nil {
		t.Errorf("a month after 9999-12-31 is %v", v)
	}
}
