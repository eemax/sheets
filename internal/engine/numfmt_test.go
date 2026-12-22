package engine

import "testing"

// How a cell shows a number, and where that differs from TEXT.
func TestFormatNumber(t *testing.T) {
	for _, c := range []struct {
		v    float64
		code string
		cell string
		text string // TEXT's answer: an error's code, "?" for unknown, "" as the cell
	}{
		{1.0 / 3, "General", "0.333333333", ""},
		{-1.0 / 3, "General", "-0.333333333", ""},
		{0.0000999999999, "General", "1E-04", ""},
		{99999999999.5, "General", "1E+11", ""},
		{-1, "yyyy-mm-dd", "########", ErrValue},
		{2958466, "yyyy-mm-dd", "########", ErrValue},
		{2, "[>3]0;[<1]0.0", "########", ErrValue},
		{45322, "d mmm", "31 Jan", "?"},
		{45322, "[$-409]d mmm", "31 Jan", ""},
		{45322, "[$-41D]yyyy", "2024", "?"},
		{1234.5, "[$€-407]#,##0.00", "€1,234.50", ""},
		{59.9995 / 86400, "[m]:ss.000", "1:00.000", ""},
		{-1234.5, "_-* #,##0.00_-;-* #,##0.00_-;_-* \"-\"??_-;_-@_-", "-1,234.50 ", ""},
	} {
		if got := FormatNumber(c.v, c.code, false); got != c.cell {
			t.Errorf("a cell of %v as %s: %q, want %q", c.v, c.code, got, c.cell)
		}
		want := c.text
		if want == "" {
			want = c.cell
		}
		got := textOfNumber(c.v, c.code, false)
		if got.Kind == Error && got.Str == ErrUnsupported {
			got.Str = "?"
		}
		if got.Str != want {
			t.Errorf("TEXT(%v,%q): %q, want %q", c.v, c.code, got.Str, want)
		}
	}
	if got := FormatNumber(1.5, "", false); got != "1.5" {
		t.Errorf("a cell without a format: %q", got)
	}
}

// Elapsed time in the 1904 system counts from the serial as it is, and a
// date moves by the system's four years.
func TestFormatNumber1904(t *testing.T) {
	for code, want := range map[string]string{"[h]:mm": "36:00", "yyyy-mm-dd": "1904-01-02", "[h]": "36"} {
		if got := FormatNumber(1.5, code, true); got != want {
			t.Errorf("%s: %q, want %q", code, got, want)
		}
	}
}

// Text that would hold half a character of two units is unknown, a cut
// beside one is not.
func TestHalfPairs(t *testing.T) {
	for n, whole := range map[int]bool{0: true, 1: true, 2: false, 3: true, 4: true, 9: true} {
		if _, ok := at16("a😀b", n); ok != whole {
			t.Errorf("unit %d of a😀b: whole %v", n, ok)
		}
	}
	if n := len16("a😀éb"); n != 5 {
		t.Errorf("a😀éb has %d units, want 5", n)
	}
}
