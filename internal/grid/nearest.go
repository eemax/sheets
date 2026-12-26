package grid

import (
	"strings"
	"unicode"
)

// Nearest is the name of these most like one that is not among them, "" where none is
// near enough to be meant: it differs by case, blanks and marks alone, or by a letter in
// four and no more than three (Sale for Sales, Jnauary for January).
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
		if far > min(3, max(1, min(len(want), len(have))/4)) || far == max(len(want), len(have)) {
			continue
		}
		if best == "" || far < by {
			best, by = n, far
		}
	}
	return best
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
