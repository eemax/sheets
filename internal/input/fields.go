package input

import (
	"strings"
	"unicode/utf8"
)

// Fields splits delimited text into rows and fields, for every way in: a CSV file, a .tsv
// one, what is given on standard input. As Excel has it, a field that begins with a quote is
// quoted up to the next one that is not doubled, and what stands behind that up to the
// separator belongs to it as it is: "Blue" chair is Blue chair. A quote anywhere else is a
// character. A field is a piece of the text, and only one with quotes inside is written
// anew: that is what makes a large file cheap to read.
type Fields struct {
	Sep string
	CR  bool // a carriage return alone ends a line too (see BareCR)
}

// Separator reads Excel's sep= directive, if it is the entire first
// line after the byte order mark. The result includes the length of the
// line break; a quoted field or a longer line is ordinary data.
func Separator(text string) (sep rune, skip int) {
	if len(text) < 5 || !strings.EqualFold(text[:4], "sep=") {
		return 0, 0
	}
	sep, n := utf8.DecodeRuneInString(text[4:])
	if sep == utf8.RuneError || sep == '"' || sep < ' ' && sep != '\t' {
		return 0, 0
	}
	end := 4 + n
	if end == len(text) {
		return sep, end
	}
	if br := (Fields{CR: true}).Break(text[end:]); br > 0 {
		return sep, end + br
	}
	return 0, 0
}

// BareCR tells whether text holds a carriage return with no line feed after it, which ends a
// line as one with it does: files of old Macs have no other.
func BareCR(text string) bool {
	for {
		i := strings.IndexByte(text, '\r')
		if i < 0 {
			return false
		}
		if i+1 == len(text) || text[i+1] != '\n' {
			return true
		}
		text = text[i+2:]
	}
}

// Break is the length of the line break s starts with, 0 for none.
func (x Fields) Break(s string) int {
	switch {
	case s == "":
	case s[0] == '\n':
		return 1
	case s[0] == '\r' && len(s) > 1 && s[1] == '\n':
		return 2
	case s[0] == '\r' && x.CR:
		return 1
	}
	return 0
}

// line gives where the first line of s ends, without its line break and with it.
func (x Fields) line(s string) (stop, next int) {
	i := -1
	if x.CR {
		i = strings.IndexAny(s, "\r\n")
	} else if i = strings.IndexByte(s, '\n'); i > 0 && s[i-1] == '\r' {
		i--
	}
	if i < 0 {
		return len(s), len(s)
	}
	return i, i + x.Break(s[i:])
}

// Each gives the fields of the row that s starts with, one by one, as they stand (raw) and as
// they are read, until fn gives false. body is where the row ends without its line break,
// next where the one after it begins. open is where the last field begins, where its quote is
// never closed, else -1. s does not start with a line break.
func (x Fields) Each(s string, fn func(raw, field string) bool) (body, next, open int) {
	stop, next := x.line(s)
	for p := 0; ; {
		from, field, built := p, "", []byte(nil)
		if p < stop && s[p] == '"' {
			p++
			for piece := p; ; {
				i := strings.IndexByte(s[p:stop], '"')
				if i < 0 { // it goes on in the next line
					if next == len(s) {
						fn(s[from:], unbroken(append(built, s[piece:]...)))
						return len(s), len(s), from
					}
					p = next
					n, m := x.line(s[p:])
					stop, next = p+n, p+m
					continue
				}
				p += i + 1
				if p < stop && s[p] == '"' { // "" is one quote
					built, p = append(built, s[piece:p]...), p+1
					piece = p
					continue
				}
				if built == nil {
					field = s[piece : p-1]
				} else {
					field = string(append(built, s[piece:p-1]...))
				}
				if strings.IndexByte(field, '\r') >= 0 {
					field = unbroken([]byte(field))
				}
				break
			}
		}
		end := stop
		if i := strings.Index(s[p:stop], x.Sep); i >= 0 {
			end = p + i
		}
		if p < end {
			if p == from {
				field = s[p:end]
			} else {
				field += s[p:end]
			}
		}
		if !fn(s[from:end], field) {
			return end, end, -1
		}
		if end == stop {
			return stop, next, -1
		}
		p = end + len(x.Sep)
	}
}

// unbroken has the line breaks within a field as a cell has them.
func unbroken(b []byte) string { return strings.ReplaceAll(string(b), "\r\n", "\n") }

// Rows are the rows of delimited text; those with nothing after the last are none. A blank
// line is a row whose one field is empty. open is the line, from 1, on which a quote opens
// that is never closed, else 0.
func (x Fields) Rows(text string) (rows [][]string, open int) {
	x.CR = BareCR(text)
	end := 0
	for at := 0; at < len(text); {
		if n := x.Break(text[at:]); n > 0 {
			rows, at = append(rows, []string{""}), at+n
			continue
		}
		var row []string
		_, n, from := x.Each(text[at:], func(_, field string) bool { row = append(row, field); return true })
		if from >= 0 {
			open = x.LineOf(text, at+from)
		}
		rows, at = append(rows, row), at+n
		end = len(rows)
	}
	return rows[:end], open
}

// LineOf is the line of the text, from 1, that a place in it is on.
func (x Fields) LineOf(text string, at int) int {
	n := 1
	for p := 0; ; n++ {
		_, next := x.line(text[p:])
		if p += next; p > at || p >= len(text) {
			return n
		}
	}
}
