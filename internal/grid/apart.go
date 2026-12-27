package grid

import (
	"math"
	"strings"
	"unicode/utf8"
)

// SameButRounding tells whether two results differ, if at all, only by what
// arithmetic with binary fractions leaves: in the digits past Excel's 15. A
// result under 1e-15 is as good as zero, what cancelling out leaves of a sum.
// It is for what was computed: a number typed in is another when a bit of it is.
func SameButRounding(a, b float64) bool {
	d := math.Abs(a - b)
	return d <= 5e-15*math.Max(math.Abs(a), math.Abs(b)) || d < 1e-15
}

// NumbersApart shows two numbers that differ, each with its workbook's date
// system, with as much of them as it takes to tell them apart: as Display
// does; or a date with the time its format hides; or with every digit.
func NumbersApart(a float64, fa Format, a1904 bool, b float64, fb Format, b1904 bool) (string, string) {
	show := func(v float64, f Format, y1904 bool) string {
		return Display(&Cell{Kind: Number, Num: v}, f, y1904)
	}
	if x, y := show(a, fa, a1904), show(b, fb, b1904); x != y {
		return x, y
	}
	if x, y := Exactly(a, fa, a1904), Exactly(b, fb, b1904); x != y {
		return x, y
	}
	return WholeNumber(a), WholeNumber(b)
}

// Exactly shows a number with all it holds, whatever its format hides.
func Exactly(v float64, f Format, date1904 bool) string {
	switch f.Kind {
	case Date, DateTime, Time:
		return ExactTemporal(v, f, date1904)
	case Percent:
		return WholePercent(v) + "%"
	}
	return WholeNumber(v)
}

// cutBefore is how much of what two texts begin with alike CutApart leaves.
const cutBefore = 20

// CutApart cuts two texts to a width, as Truncate does. Where that shows the
// same of both and they differ, it leaves out what they begin with alike, but
// the last of it.
func CutApart(a, b string, width int) (string, string) {
	x, y := Truncate(a, width), Truncate(b, width)
	if x != y || a == b {
		return x, y
	}
	n := 0
	for n < min(len(a), len(b)) && a[n] == b[n] {
		n++
	}
	for k := 0; n > 0 && (k < min(cutBefore, width/4) || n < len(a) && !utf8.RuneStart(a[n])); k++ {
		n--
	}
	if k := strings.LastIndex(a[:n], ", "); k > 0 && n-k < cutBefore {
		n = k + 2 // at the start of an argument, or of a cell
	}
	return "…" + Truncate(a[n:], width-1), "…" + Truncate(b[n:], width-1)
}
