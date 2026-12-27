package input

import (
	"math/rand"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/testwork"
)

var wholePattern = regexp.MustCompile(`^[+-]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$|^[+-]?\.\d+$|^[+-]?(\d+(\.\d+)?|\.\d+)[eE][+-]?\d+$`)

// slow reads text by the patterns alone, trying each in turn.
func slow(s string) (kind grid.Kind, num bool) {
	t := strings.TrimSpace(s)
	switch strings.ToUpper(t) {
	case "TRUE", "FALSE":
		return grid.Bool, false
	}
	if wholePattern.MatchString(t) || reParenNeg.MatchString(t) || rePercent.MatchString(t) || reDate.MatchString(t) || reDateTime.MatchString(t) || reTime.MatchString(t) {
		return grid.Number, true
	}
	if _, ok := currency(t); ok {
		return grid.Number, true
	}
	return grid.Text, false
}

// TestParseShortcuts holds what tells text from numbers early to the patterns.
func TestParseShortcuts(t *testing.T) {
	t.Parallel()
	words := []string{"0", "1", "12", "123", "1234", ",", ".", "+", "-", "%", " ", "(", ")", "$", "R$", "€", "kr", "zł", "CHF", "2026-01-02", "T", "10:30", ":", "true", "FALSE", "falſe", "a", "R", "é", "\u00a0", "00", "000", "e5", "Z", "x"}
	rnd := rand.New(rand.NewSource(1))
	for range testwork.Size(300000, 30000) {
		var b strings.Builder
		for range 1 + rnd.Intn(5) {
			b.WriteString(words[rnd.Intn(len(words))])
		}
		s := b.String()
		if like(s) != wholePattern.MatchString(s) {
			t.Fatalf("like(%q) = %v", s, like(s))
		}
		want, maybe := slow(s)
		got := Parse(s, false)
		// A number may still be text (007, a day that is none); text never a number.
		if got.Kind != want && !(maybe && got.Kind == grid.Text) {
			t.Fatalf("Parse(%q) = %v, the patterns say %v", s, got.Kind, want)
		}
		if got.Kind == grid.Text && !strings.HasPrefix(s, "'") && got.Text != s {
			t.Fatalf("Parse(%q) keeps %q", s, got.Text)
		}
	}
}

func BenchmarkParse(b *testing.B) {
	in := []string{"12", "2026-03-01", "Översikt", "Product 12", "12.50", "1,200", "12%", "TRUE", "call back", "00123"}
	b.ReportAllocs()
	for i := range b.N {
		Parse(in[i%len(in)], false)
	}
}
