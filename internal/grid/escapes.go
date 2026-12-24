package grid

import (
	"fmt"
	"regexp"
	"strconv"
	"strings"
	"unicode/utf8"
)

// EscapedText escapes text as Excel does, before XML escaping.
func EscapedText(s string) string {
	return EscapeChars(s, "_x%04X_", func(r rune) bool {
		return r < 0x20 && r != '\t' && r != '\n' && r != '\r' || r == 0xFFFE || r == 0xFFFF
	})
}

// EscapeChars writes the characters of s that escaped picks as format
// (_xHHHH_), and the underscore of each _xHHHH_ a reader would find in the
// outcome as _x005F_. Two of those can share an underscore (_x005F_x0041_),
// and an escaped character can complete one (_x0041 and a control character).
func EscapeChars(s, format string, escaped func(rune) bool) string {
	if !strings.Contains(s, "_x") && strings.IndexFunc(s, escaped) < 0 {
		return s
	}
	var b strings.Builder
	for i, r := range s {
		switch {
		case escaped(r):
			fmt.Fprintf(&b, format, r)
		case r == '_' && ooxmlEscape.MatchString(s[i:]):
			rest := s[i+len("_x0000"):]
			if next, _ := utf8.DecodeRuneInString(rest); next == '_' || rest != "" && escaped(next) {
				b.WriteString("_x005F")
			}
			b.WriteRune(r)
		default:
			b.WriteRune(r)
		}
	}
	return b.String()
}

// ooxmlEscape is the start of an escape, less its last underscore.
var ooxmlEscape = regexp.MustCompile(`^_x[0-9A-Fa-f]{4}`)

// UnescapedText decodes the _xHHHH_ escapes Excel uses for characters XML
// cannot hold (such as carriage returns, _x000D_). _x005F_ escapes a
// literal underscore.
func UnescapedText(s string) string {
	if !strings.Contains(s, "_x") {
		return s
	}
	var b strings.Builder
	for i := 0; i < len(s); i++ {
		if s[i] == '_' && i+6 < len(s) && s[i+1] == 'x' && s[i+6] == '_' {
			if n, err := strconv.ParseUint(s[i+2:i+6], 16, 16); err == nil {
				b.WriteRune(rune(n))
				i += 6
				continue
			}
		}
		b.WriteByte(s[i])
	}
	return b.String()
}
