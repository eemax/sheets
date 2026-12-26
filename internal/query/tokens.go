package query

import (
	"regexp"
	"slices"
	"strings"
)

// token is a piece of SQL: a word, a name in quotes, 'a text', a number or an operator.
type token struct {
	at, to int
	kind   byte   // 'w', '"', '\'', '0' or 'o'
	low    string // the word, name or operator in lower case; a text as it is
}

var (
	numberAt = regexp.MustCompile(`^(0[xX][0-9a-fA-F]+|(\d[\d_]*(\.[\d_]*)?|\.\d[\d_]*)([eE][+-]?\d+)?)`)
	opsOfTwo = []string{"->>", "->", "<>", "<=", ">=", "<<", ">>", "==", "!=", "||"}
	// syntax are words that are no value beside those SQL keeps for itself (reserved).
	syntax = map[string]bool{"over": true, "filter": true, "partition": true, "recursive": true, "nulls": true, "materialized": true, "asc": true, "desc": true}
)

func tokens(q string) []token {
	var out []token
	eachTokenTo(q, func(at, to int, name string, quoted bool, c byte) {
		if n := len(out); n > 0 && at < out[n-1].to {
			return // of a number or an operator already taken
		}
		t := token{at: at, to: to, kind: 'w', low: strings.ToLower(name)}
		switch digits := numberAt.FindString(q[at:]); {
		case digits != "" && !quoted && !(c == '.' && len(out) > 0 && out[len(out)-1].isName() && out[len(out)-1].to == at):
			t.kind, t.low, t.to = '0', digits, at+len(digits)
		case quoted && q[at] == '\'':
			t.kind, t.low = '\'', name
		case quoted:
			t.kind = '"'
		case c != 0:
			t.kind, t.low = 'o', string(c)
			for _, op := range opsOfTwo {
				if strings.HasPrefix(q[at:], op) {
					t.low, t.to = op, at+len(op)
					break
				}
			}
		}
		out = append(out, t)
	})
	return out
}

// isName tells whether a token can be the name of a column or a function.
func (t token) isName() bool {
	return t.kind == '"' || t.kind == 'w' && !reserved[strings.ToUpper(t.low)] && !syntax[t.low]
}

func (t token) is(words ...string) bool {
	return (t.kind == 'w' || t.kind == 'o') && slices.Contains(words, t.low)
}

// span is a run of tokens, both ends in it.
type span struct{ from, to int }

// matching pairs brackets, and CASE with its END.
func matching(ts []token) map[int]int {
	pair := map[int]int{}
	var open []int
	for i, t := range ts {
		switch {
		case t.is("(", "case"):
			open = append(open, i)
		case t.is(")", "end") && len(open) > 0:
			o := open[len(open)-1]
			open = open[:len(open)-1]
			pair[o], pair[i] = i, o
		}
	}
	return pair
}

// after is the value that begins at token i, as an operator before it takes it.
func (l *looked) after(i int) (span, bool) {
	ts := l.ts
	if i >= len(ts) {
		return span{}, false
	}
	s := span{i, i}
	switch t := ts[i]; {
	case t.kind == '0' || t.kind == '\'':
		return s, true
	case t.is("(", "case"):
		to, ok := l.pair[i]
		return span{i, to}, ok
	case t.is("null"):
		return s, true
	case t.is("cast") || t.isName():
		for s.to+2 < len(ts) && ts[s.to+1].is(".") {
			s.to += 2
		}
		if s.to+1 < len(ts) && ts[s.to+1].is("(") {
			to, ok := l.pair[s.to+1]
			if !ok {
				return s, false
			}
			s.to = to
			for s.to+2 < len(ts) && ts[s.to+1].is("over", "filter") {
				if ts[s.to+2].is("(") {
					if to, ok = l.pair[s.to+2]; !ok {
						return s, false
					}
					s.to = to
				} else {
					s.to += 2
				}
			}
		}
		return s, true
	}
	return s, false
}

// before is the value that ends with token i, as an operator after it takes it.
func (l *looked) before(i int) (span, bool) {
	ts := l.ts
	for from := i; from >= 0; {
		switch t := ts[from]; {
		case t.kind == '0' || t.kind == '\'' || t.is("null"):
			return span{from, i}, true
		case t.is("end"):
			o, ok := l.pair[from]
			return span{o, i}, ok
		case t.is(")"):
			o, ok := l.pair[from]
			if !ok {
				return span{}, false
			}
			switch {
			case o > 0 && ts[o-1].is("over", "filter"):
				from = o - 2
				continue
			case o > 0 && ts[o-1].isName():
				from = o - 1
			default:
				return span{o, i}, true
			}
		case !t.isName():
			return span{}, false
		case from > 0 && ts[from-1].is("over"):
			from -= 2 // OVER w
			continue
		}
		for from >= 2 && ts[from-1].is(".") {
			from -= 2
		}
		return span{from, i}, true
	}
	return span{}, false
}
