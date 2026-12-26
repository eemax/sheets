package formula

import "strings"

// The @ a person types asks for one value of a range, the one in the
// formula's row or column: =@A2:A9*B1. Files have no @. A dynamic array
// stores it as _xlfn.SINGLE(A2:A9), and a plain formula leaves it out, for
// there it goes without saying.

// atToFile writes each @ as SINGLE.
func atToFile(f string) string {
	if !strings.Contains(f, "@") {
		return f
	}
	ts := lex(f)
	var b strings.Builder
	changed := false
	for i := 0; i < len(ts); i++ {
		// Do not join A1@B1 into the name A1_xlfn.SINGLE: the @ is
		// misplaced, and Loadable must still see it.
		if ts[i].text != "@" || i > 0 && ts[i-1].word {
			b.WriteString(ts[i].text)
			continue
		}
		end := operandEnd(ts, i+1)
		if end <= i+1 {
			b.WriteString(ts[i].text)
			continue
		}
		b.WriteString(xlfn + "SINGLE(" + strings.TrimSpace(atToFile(join(ts[i+1:end]))) + ")")
		i, changed = end-1, true
	}
	if !changed {
		return f
	}
	return b.String()
}

// operandEnd is where the operand starting at ts[i] ends: a reference with
// its sheet, a name, a table's column, a call or what parentheses hold.
func operandEnd(ts []token, i int) int {
	for i < len(ts) && strings.TrimSpace(ts[i].text) == "" {
		i++
	}
	once := func(i int) int { // after the bracket that closes ts[i]
		depth := 0
		for ; i < len(ts); i++ {
			switch ts[i].text {
			case "(":
				depth++
			case ")":
				if depth--; depth == 0 {
					return i + 1
				}
			}
		}
		return 0
	}
	closing := func(i int) int { // with the calls of what it gives: LAMBDA(x,x)(A2:A9)
		for i = once(i); i > 0 && i < len(ts) && ts[i].text == "("; {
			i = once(i)
		}
		return i
	}
	one := func(i int) int {
		if i >= len(ts) {
			return 0
		}
		if end, other := otherBook(ts, i); other && end+1 < len(ts) {
			if ts[end].text != "!" {
				return end + 1
			}
			i = end + 1
		} else if i+2 < len(ts) && ts[i+1].text == "!" {
			i += 2
		}
		switch {
		case i >= len(ts):
			return 0
		case ts[i].text == "(":
			return closing(i)
		case ts[i].call:
			return closing(i + 1)
		case !ts[i].word:
			if strings.HasPrefix(ts[i].text, "[") {
				return i + 1
			}
			return 0
		case i+1 < len(ts) && strings.HasPrefix(ts[i+1].text, "["):
			return i + 2
		}
		return i + 1
	}
	end := one(i)
	for end > 0 && end < len(ts) && ts[end].text == ":" {
		next := one(end + 1)
		if next == 0 {
			break
		}
		end = next
	}
	return end
}

// WithoutSingle takes SINGLE off a formula, as a plain one has it, but for
// those that are needed: one for each, from the left.
func WithoutSingle(f string, needed []bool) string {
	return withoutSingle(f, &needed)
}

func withoutSingle(f string, needed *[]bool) string {
	if !strings.Contains(strings.ToUpper(f), "SINGLE") {
		return f
	}
	ts := lex(f)
	var b strings.Builder
	for i := 0; i < len(ts); i++ {
		if !ts[i].call || !strings.EqualFold(bare(ts[i].text), "SINGLE") {
			b.WriteString(ts[i].text)
			continue
		}
		end := operandEnd(ts, i)
		if end == 0 {
			return f
		}
		keep := len(*needed) > 0 && (*needed)[0]
		*needed = (*needed)[min(1, len(*needed)):]
		inner := withoutSingle(join(ts[i+2:end-1]), needed)
		if keep {
			inner = ts[i].text + "(" + inner + ")"
		}
		b.WriteString(inner)
		i = end - 1
	}
	return b.String()
}

// HasAt tells whether a formula has an @ of its own: not one of a text or of
// a table's row.
func HasAt(f string) bool {
	if !strings.Contains(f, "@") {
		return false
	}
	for _, t := range lex(f) {
		if t.text == "@" {
			return true
		}
	}
	return false
}

// Shown is a formula as a file stores it, in the form a person types.
func Shown(stored string) string { return ShowAt(FromFile(stored)) }

// ShowAt writes a formula as Excel shows it: @A2:A9 for SINGLE(A2:A9), and
// the newer forms (modern.go) as a person types them.
func ShowAt(f string) string {
	return showSingle(showModern(f))
}

func showSingle(f string) string {
	if !strings.Contains(strings.ToUpper(f), "SINGLE(") {
		return f
	}
	ts := lex(f)
	var b strings.Builder
	for i := 0; i < len(ts); i++ {
		if ts[i].call && strings.EqualFold(bare(ts[i].text), "SINGLE") {
			if end := operandEnd(ts, i); end > i+3 {
				inner := showSingle(join(ts[i+2 : end-1]))
				in := lex(inner)
				endOf := operandEnd(in, 0)
				if endOf > 0 && endOf < len(in) && in[endOf].text == "#" {
					endOf++
				}
				if endOf == 0 || endOf != len(in) || in[0].text == "@" {
					inner = "(" + inner + ")"
				}
				b.WriteString("@" + inner)
				i = end - 1
				continue
			}
		}
		b.WriteString(ts[i].text)
	}
	return b.String()
}
