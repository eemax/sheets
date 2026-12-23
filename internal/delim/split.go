package delim

import (
	"strings"
	"unicode/utf8"
)

// Rows are split as encoding/csv splits them with LazyQuotes (TestSplitRow
// holds the two together), but over the file's text in memory: a field is a
// piece of it, and only one with quotes or line breaks inside is written
// anew. That is what makes a large file cheap to read.

// lineBreak is the length of the line break s starts with, 0 for none.
func lineBreak(s string) int {
	if s != "" && s[0] == '\n' {
		return 1
	}
	if len(s) > 1 && s[0] == '\r' && s[1] == '\n' {
		return 2
	}
	return 0
}

// line gives the first line of s: what it says, its line break, and how long
// both are. A \r that ends the file is dropped.
func line(s string) (body, nl string, n int) {
	i := strings.IndexByte(s, '\n')
	if i < 0 {
		return strings.TrimSuffix(s, "\r"), "", len(s)
	}
	return strings.TrimSuffix(s[:i], "\r"), "\n", i + 1
}

// mostFields is the last column with a name of four letters, ZZZZ: far past a
// sheet's last (XFD), and the end of what can be read.
const mostFields = 26 + 26*26 + 26*26*26 + 26*26*26*26

// splitRow adds the fields of the row that s starts with to fields, and
// gives how long the row is, its line break included, or less than 0 for more than
// mostFields. s does not start with a line break.
func splitRow(fields []string, s string, comma rune) ([]string, int) {
	body, nl, n := line(s)
	width := utf8.RuneLen(comma)
	sep := string(comma)
	for {
		if len(fields) > mostFields {
			return fields, -1
		}
		if body == "" || body[0] != '"' {
			i := indexSep(body, sep)
			if i < 0 {
				return append(fields, body), n
			}
			fields = append(fields, body[:i])
			body = body[i+width:]
			continue
		}
		// A quoted field. built holds it once it is not one piece of the text.
		body = body[1:]
		var built []byte
		whole := true
		add := func(piece string) {
			built = append(built, piece...)
			whole = false
		}
		done := func(last string) {
			if whole {
				fields = append(fields, last)
				return
			}
			fields = append(fields, string(append(built, last...)))
		}
		for {
			i := strings.IndexByte(body, '"')
			if i < 0 {
				if n == len(s) { // the file ends inside the quotes
					done(body + nl)
					return fields, n
				}
				add(body)
				add(nl)
				var more int
				body, nl, more = line(s[n:])
				n += more
				continue
			}
			rest := body[i+1:]
			switch {
			case strings.HasPrefix(rest, `"`): // "" is one quote
				add(body[:i+1])
				body = rest[1:]
				continue
			case strings.HasPrefix(rest, sep):
				done(body[:i])
				body = rest[width:]
			case rest == "":
				done(body[:i])
				return fields, n
			default: // a quote where none should be stands for itself
				add(body[:i+1])
				body = rest
				continue
			}
			break
		}
	}
}

func indexSep(s, sep string) int {
	if len(sep) == 1 {
		return strings.IndexByte(s, sep[0])
	}
	return strings.Index(s, sep)
}
