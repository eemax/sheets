package engine

import (
	_ "embed"
	"sort"
	"strings"
	"unicode"

	"github.com/eemax/sheets/internal/fault"
	uninorm "golang.org/x/text/unicode/norm"
)

// monthsText holds the names of months in every language Excel may be set to (see
// scripts/months.sh), sorted.
//
//go:embed months.txt
var monthsText string

var (
	monthsOnce fault.Once
	monthWords []string
)

// mayBeMonth tells whether a word, in small letters, may be a month in some language: a
// name of one, or the first letters of a name. "sep", "set" and "wrz" may, "qqq" is one
// in none.
func mayBeMonth(word string) bool {
	monthsOnce.Do(func() {
		for line := range strings.Lines(monthsText) {
			if line = strings.TrimSpace(line); line != "" && line[0] != '#' {
				monthWords = append(monthWords, line)
			}
		}
		sort.Strings(monthWords)
	})
	word = plainLetters(word)
	i := sort.SearchStrings(monthWords, word)
	return i < len(monthWords) && strings.HasPrefix(monthWords[i], word)
}

// plainLetters is a word in small letters without its accents.
func plainLetters(word string) string {
	if !strings.ContainsFunc(word, func(c rune) bool { return c >= 0x80 }) {
		return word
	}
	return strings.Map(func(c rune) rune {
		switch {
		case unicode.IsMark(c):
			return -1
		case c == 'ı':
			return 'i'
		}
		return c
	}, uninorm.NFD.String(word))
}
