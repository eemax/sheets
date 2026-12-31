package grid

import (
	"strings"
	"time"
	"unicode"
	"unicode/utf8"
)

// Nearest is the name of these most like one that is not among them, "" where none is
// near enough to be meant. Short names must agree apart from case, blanks and marks,
// or a swap in a three-letter name.
// Longer ones may differ by a letter in four, at most three (Sale for Sales,
// Jnauary for January), but not as two names in a series do.
func Nearest(name string, names []string) string {
	plain := func(s string) []rune {
		var out []rune
		for _, r := range strings.ToLower(s) {
			if unicode.IsLetter(r) || unicode.IsNumber(r) {
				out = append(out, r)
			}
		}
		return out
	}
	want := plain(name)
	best, by := "", 0
	for _, n := range names {
		have := plain(n)
		if len(have) == 0 || len(want) == 0 {
			continue
		}
		far := apart(want, have)
		swapped := len(want) == 3 && len(have) == 3 && far == 1 && want[1] != have[1] &&
			((want[0] == have[1] && want[1] == have[0]) || (want[2] == have[1] && want[1] == have[2]))
		if !swapped && far > min(3, min(len(want), len(have))/4) {
			continue
		}
		if far != 0 && (!swapped && max(len(want), len(have)) < 5 || sheetSeries(name, n)) {
			continue
		}
		if best == "" || far < by {
			best, by = n, far
		}
	}
	return best
}

// sheetSeries is asked only of names that differ in letters or numbers.
// Numbers can change or be added (FY24, FY25; Sales, Sales2). A letter
// on its own can change too (Region A, Region B), as can a month.
func sheetSeries(a, b string) bool {
	other := func(r rune) bool { return !unicode.IsLetter(r) }
	x, y := strings.FieldsFunc(a, other), strings.FieldsFunc(b, other)
	if strings.EqualFold(strings.Join(x, ""), strings.Join(y, "")) {
		return true
	}
	if len(x) != len(y) {
		return false
	}
	month := func(word string) bool {
		for m := time.January; m <= time.December; m++ {
			if strings.EqualFold(word, m.String()) || strings.EqualFold(word, m.String()[:3]) {
				return true
			}
		}
		return false
	}
	for i, word := range x {
		if strings.EqualFold(word, y[i]) || month(word) && month(y[i]) {
			continue
		}
		return i == len(x)-1 && utf8.RuneCountInString(word) == 1 && utf8.RuneCountInString(y[i]) == 1
	}
	return true
}

// apart is how many letters to add, drop, change or swap with the next to come from a to b.
func apart(a, b []rune) int {
	if d := len(a) - len(b); d > 3 || d < -3 {
		return 4 // more than anyone asks about
	}
	before, last, now := make([]int, len(b)+1), make([]int, len(b)+1), make([]int, len(b)+1)
	for j := range last {
		last[j] = j
	}
	for i := 1; i <= len(a); i++ {
		now[0] = i
		for j := 1; j <= len(b); j++ {
			cost := 1
			if a[i-1] == b[j-1] {
				cost = 0
			}
			now[j] = min(last[j]+1, now[j-1]+1, last[j-1]+cost)
			if i > 1 && j > 1 && a[i-1] == b[j-2] && a[i-2] == b[j-1] {
				now[j] = min(now[j], before[j-2]+1)
			}
		}
		before, last, now = last, now, before
	}
	return last[len(b)]
}
