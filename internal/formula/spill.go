package formula

import "strings"

const anchor = xlfn + "ANCHORARRAY"

// lostAnchors finishes a reference rewrite. When an anchor becomes #REF!
// its spill goes too: #REF!# is not a formula Excel can open. A cell has
// the postfix spelling, a rule or defined name may still have the file's
// ANCHORARRAY call. Keep other spills, quoted text and table specifiers.
func lostAnchors(f string) string {
	if !strings.Contains(f, "#REF!#") && !strings.Contains(f, "#REF!)") {
		return f
	}
	ts := lex(f)
	changed := false
	for i, t := range ts {
		if t.text != "#" || i+2 >= len(ts) || ts[i+1].text != "REF" || ts[i+2].text != "!" {
			continue
		}
		left, right := i-1, i+3
		if left >= 1 && ts[left].text == "!" { // 'My Sheet'!#REF!
			left -= 2
		}
	spills:
		for right < len(ts) {
			switch {
			case ts[right].text == "#" && errorLiteral(ts, right) == right:
				ts[right].text = ""
			case ts[right].text == ")" && left >= 1 && ts[left].text == "(" && strings.EqualFold(ts[left-1].text, anchor):
				ts[left-1].text, ts[left].text, ts[right].text = "", "", ""
				left -= 2
			default:
				break spills
			}
			right++
			changed = true
		}
	}
	if !changed {
		return f
	}
	return join(ts)
}

// spillStarts gives the first token of the reference ending at each token,
// or -1. Keep an entire call including its arguments, even if called again,
// but not the operator before it: A1:INDEX(B:B,2)#. Quoted text, errors and
// the # in a column specifier are not spill references.
func spillStarts(ts []token) []int {
	starts := make([]int, len(ts))
	var open []int
	for i := 0; i < len(ts); i++ {
		t := ts[i]
		start := -1
		switch {
		case t.text == "#":
			end := errorLiteral(ts, i)
			if end == i && i > 0 {
				start = starts[i-1]
			}
			for ; i < end; i++ {
				starts[i] = -1
			}
		case t.text == "(":
			at := i
			if i > 0 && (ts[i-1].call || ts[i-1].text == ")") {
				at = starts[i-1]
			}
			open = append(open, at)
		case t.text == ")" && len(open) > 0:
			start = open[len(open)-1]
			open = open[:len(open)-1]
		case strings.HasPrefix(t.text, "[") && i > 0 && ts[i-1].word:
			start = starts[i-1]
		case strings.HasPrefix(t.text, "["), t.word && !isDigit(t.text[0]) && t.text[0] != '.' &&
			(t.call || !strings.EqualFold(t.text, "TRUE") && !strings.EqualFold(t.text, "FALSE")):
			start = i
			if i >= 2 && ts[i-1].text == "!" {
				start = i - 2
				if start > 0 && (strings.HasPrefix(ts[start-1].text, "[") || ts[start-1].text == "#" && strings.EqualFold(ts[start].text, "REF")) {
					start--
				}
			}
		}
		starts[i] = start
	}
	return starts
}

// spillRefsToFile inserts brackets rather than copying inner calls again
// for each outer #. An incomplete # stays for Loadable to see.
func spillRefsToFile(f string) string {
	if !strings.Contains(f, "#") {
		return f
	}
	ts := lex(f)
	starts := spillStarts(ts)
	changed := false
	for i := 1; i < len(ts); i++ {
		if ts[i].text != "#" || starts[i-1] < 0 {
			continue
		}
		at := starts[i-1]
		// Excel stores A1## as two nested ANCHORARRAY calls.
		first := i
		for i+1 < len(ts) && ts[i+1].text == "#" {
			ts[i].text = ")"
			i++
		}
		ts[i].text = ")"
		ts[at].text = strings.Repeat(anchor+"(", i-first+1) + ts[at].text
		changed = true
	}
	if !changed {
		return f
	}
	return join(ts)
}

// showSpills undoes just those ANCHORARRAY calls whose one operand
// would be wrapped the same way on entering it again.
func showSpills(ts []token) {
	var starts []int
	for i, t := range ts {
		if starts == nil && t.call && strings.EqualFold(t.text, anchor) {
			starts = spillStarts(ts)
		}
		if starts == nil || t.text != ")" {
			continue
		}
		at := starts[i]
		if at >= 0 && i > at+2 && starts[i-1] == at+2 && strings.EqualFold(ts[at].text, anchor) {
			ts[at], ts[at+1], ts[i] = token{}, token{}, token{text: "#"}
		}
	}
}

// SpillRefs has fn rewrite the references before #, inside out. A qualified
// reference comes with its sheet name; a call or an unqualified reference
// with home. Returning ref+"#" leaves it as it stands.
func SpillRefs(f, home string, fn func(ref, sheet string) string) string {
	if !strings.Contains(f, "#") {
		return f
	}
	ts := lex(f)
	starts := spillStarts(ts)
	changed := false
	for i, t := range ts {
		if t.text != "#" || i == 0 || starts[i-1] < 0 {
			continue
		}
		at, sheet := starts[i-1], home
		if name, ok := sheetPrefix(ts, at); ok {
			sheet = name
		}
		ref := join(ts[at:i])
		if now := fn(ref, sheet); now != ref+"#" {
			ts[at].text = now
			clear(ts[at+1 : i+1])
			changed = true
		}
	}
	if !changed {
		return f
	}
	return join(ts)
}
