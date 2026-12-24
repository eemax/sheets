package engine

import (
	"strings"
	"unicode/utf8"
)

// What a filter needs of the engine: how Excel orders and matches texts.

// CompareTexts orders two texts as Excel does, whatever their case: -1, 0 or
// 1. It is not sure where Excel for Windows and for Mac order them apart.
func CompareTexts(a, b string) (order int, sure bool) {
	n, c := (*textOrder)(nil).compareText(foldCase(a), foldCase(b))
	return n, c == certain
}

// SameText tells whether two texts are alike but for their case.
func SameText(a, b string) bool { return foldCase(a) == foldCase(b) }

// MatchWild tells whether the whole of a text fits a pattern with * and ?,
// where ~ makes the next one itself.
func MatchWild(pattern, text string) bool { return wildMatch(foldCase(pattern), foldCase(text)) }

// FoldText is a text as SameText compares it.
func FoldText(s string) string { return foldCase(s) }

// TextKey is alike for all texts CompareTexts is sure are equal, and maybe for
// others: what both systems see of it, without its accents.
func TextKey(s string) string {
	b := make([]byte, 0, len(s))
	for i := 0; i < len(s); i++ {
		c := s[i]
		if c >= utf8.RuneSelf {
			b = b[:0]
			for _, e := range textElements(s) {
				if e.class != classHidden && !e.dash {
					b = utf8.AppendRune(b, e.r)
				}
			}
			break
		}
		if c >= 'A' && c <= 'Z' {
			c += 'a' - 'A'
		}
		if classOf(rune(c)) != classHidden && !strings.ContainsRune(dashes, rune(c)) {
			b = append(b, c)
		}
	}
	return string(b)
}
