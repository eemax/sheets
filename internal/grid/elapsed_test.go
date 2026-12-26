package grid

import "testing"

// Time that counts on is shown in the unit of its format, as Excel shows it, and given to a
// reader as hours, minutes and seconds.
func TestElapsedUnits(t *testing.T) {
	for _, c := range []struct {
		code         string
		days         float64
		shown, exact string
	}{
		{"[h]:mm", 1.5, "36:00", "36:00"},
		{"[h]:mm:ss", 90.0 / 86400, "0:01:30", "0:01:30"},
		{"[m]:ss", 0.0625, "90:00", "1:30:00"},
		{"[mm]:ss", 90.0 / 86400, "1:30", "0:01:30"},
		{"[M]:ss", -90.0 / 86400, "-1:30", "-0:01:30"},
		{"[m]:ss", 0, "0:00", "0:00:00"},
		{"[m]", 0.0625, "90", "1:30:00"},
		{"[m]", 90.0 / 86400, "1:30", "0:01:30"},
		{"[s]", 0.0625, "5400", "1:30:00"},
		{"[ss]", 90.25 / 86400, "90", "0:01:30.25"},
	} {
		f := ClassifyFormat(c.code)
		if got := FormatTemporal(c.days, f, false); got != c.shown {
			t.Errorf("%v as %s: %s, not %s", c.days, c.code, got, c.shown)
		}
		if got := ExactTemporal(c.days, f, false); got != c.exact {
			t.Errorf("%v as %s, exactly: %s, not %s", c.days, c.code, got, c.exact)
		}
		if again := ClassifyFormat(f.Elapsed.Code(true)); again.Elapsed != f.Elapsed || f.Elapsed == NotElapsed {
			t.Errorf("%s: %s counts in %s", c.code, f.Elapsed.Code(true), again.Elapsed)
		}
	}
}
