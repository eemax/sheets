package engine

import (
	"math/rand/v2"
	"strings"
	"testing"
	"unicode"
	"unicode/utf8"
)

// Texts that are the same, in either way, have one key: a filter finds them by it.
func TestTextKey(t *testing.T) {
	for r := rune(1); r <= unicode.MaxRune; r++ {
		if !utf8.ValidRune(r) {
			continue
		}
		for _, before := range []string{"", "x"} {
			a := before + string(r)
			if b := foldCase(a); TextKey(a) != TextKey(b) {
				t.Errorf("%q and %q are one but for case, and their keys are %q and %q", a, b, TextKey(a), TextKey(b))
			}
		}
	}
	const from = "aAeE\u00e9\u00c9\u0301\u0308\u00df\u017fsS1\u00b2\uff11 \u00a0-'\u2013\u00ad\u200b\u0001\ufb01fi\u00e6\u0133ij\u03c2\u03c3\u03a3\u212a\u212bkK\u00e5\u30a2\u3042\u2116no.\u2122tm\u0130i"
	letters := []rune(from)
	rnd, equal := rand.New(rand.NewPCG(1, 2)), 0
	for range 400_000 {
		var a, b strings.Builder
		for range 1 + rnd.IntN(3) {
			a.WriteRune(letters[rnd.IntN(len(letters))])
			b.WriteRune(letters[rnd.IntN(len(letters))])
		}
		if n, sure := CompareTexts(a.String(), b.String()); n == 0 && sure || SameText(a.String(), b.String()) {
			equal++
			if TextKey(a.String()) != TextKey(b.String()) {
				t.Errorf("%q and %q are equal, and their keys are %q and %q", a.String(), b.String(), TextKey(a.String()), TextKey(b.String()))
			}
		}
	}
	if equal < 1000 {
		t.Errorf("only %d pairs were equal", equal)
	}
}
