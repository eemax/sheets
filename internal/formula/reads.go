package formula

import (
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// What a formula reads that is not a reference written in it: cells on each
// of several sheets, and those a range given too short stretches to.

// Span is a reference across several sheets: Jan:Mar!B2, 'Jan 1:Mar 2'!B2.
type Span struct {
	First, Last string // the sheets at its ends, as written
	Range       grid.Range
}

// Stretch is a call that reads past the end of a range it is given: SUMIF
// and AVERAGEIF add up as many cells as they test, from the first of the sum
// range (SUMIF(A1:A9,1,B1) reads B1:B9), and LOOKUP goes on down its result
// range to the place it found.
type Stretch struct {
	Like, Read Arg  // the range whose size counts, and the one stretched
	Line       bool // along its line alone (LOOKUP)
	Extra      int  // values in Like besides its references: {1,2,3}
	Unsized    bool // Like's size cannot be told: SEQUENCE(9)
}

// Arg is what an argument may refer to.
type Arg struct {
	Refs   []Ref
	Names  []string
	Scoped []ScopedName // those of Names looked up on a sheet named
	Alone  bool         // it is a reference or a name, and nothing else
}

// cutSpans takes the references across several sheets out of a formula. One that
// is no range (Jan:Mar!Tax) has no sheets named. Those of another workbook
// ([1]Jan:Mar!B2) read nothing here: outside tells of them.
func cutSpans(ts []token) (rest []token, spans []Span, outside bool) {
	for i := 0; i < len(ts); i++ {
		first, last, at := "", "", -1 // the exclamation mark
		switch t := ts[i].text; {
		case strings.HasPrefix(t, "'") && i+1 < len(ts) && ts[i+1].text == "!" && len(t) > 2:
			if f, l, two := strings.Cut(unquoteSheet(t), ":"); two && !strings.Contains(t, "[") {
				first, last, at = f, l, i+1
			}
		case (ts[i].word && !ts[i].call || strings.HasPrefix(t, "'")) && i+3 < len(ts) && ts[i+1].text == ":" && ts[i+3].text == "!" &&
			(ts[i+2].word || strings.HasPrefix(ts[i+2].text, "'")) && !strings.Contains(t, "$"):
			first, last, at = unquoteSheet(t), unquoteSheet(ts[i+2].text), i+3
		}
		if at < 0 {
			continue
		}
		if rest == nil {
			rest = append([]token(nil), ts...)
		}
		end := at
		if at+1 < len(ts) && ts[at+1].word && !ts[at+1].call {
			end = at + 1
			if at+3 < len(ts) && ts[at+2].text == ":" && ts[at+3].word {
				end = at + 3
			}
		}
		refs := Refs(join(ts[at+1 : end+1]))
		other := i > 0 && strings.HasPrefix(ts[i-1].text, "[") && ts[i-1].text != "[0]" && (i == 1 || !ts[i-2].word)
		switch {
		case other:
			outside = true
			rest[i-1].text = ""
		case len(refs) == 1:
			spans = append(spans, Span{first, last, refs[0].Range})
			if i > 0 && ts[i-1].text == "[0]" {
				rest[i-1].text = ""
			}
		default:
			spans = append(spans, Span{})
		}
		for k := i; k <= end; k++ {
			rest[k] = token{}
		}
		if end == at {
			rest[at] = token{text: "0"} // something stood here
		} else {
			rest[end] = token{text: "0"}
		}
		i = end
	}
	if rest == nil {
		rest = ts
	}
	return rest, spans, outside
}

// unquoteSheet is a sheet's name as written, without its quotes.
func unquoteSheet(s string) string {
	if len(s) > 1 && s[0] == '\'' && s[len(s)-1] == '\'' {
		return strings.ReplaceAll(s[1:len(s)-1], "''", "'")
	}
	return s
}

// makers are functions that give arrays of a size their references do not
// bound.
var makers = setOf(`SEQUENCE RANDARRAY MAKEARRAY EXPAND TEXTSPLIT MUNIT WRAPROWS WRAPCOLS REGEXEXTRACT ROW COLUMN MMULT FREQUENCY`)

// stretches lists the calls of a formula that may read past a range given.
func stretches(ts []token, params map[string]bool) []Stretch {
	var out []Stretch
	for i, t := range ts {
		if !t.call {
			continue
		}
		like, line := 0, false
		switch strings.ToUpper(bare(t.text)) {
		case "SUMIF", "AVERAGEIF":
		case "LOOKUP":
			like, line = 1, true
		default:
			continue
		}
		args := topLevelArgs(ts, i+1)
		if len(args) < 3 || len(args[2]) == 0 {
			continue
		}
		s := Stretch{Like: argOf(args[like], ts, params), Read: argOf(args[2], ts, params), Line: line}
		inside := false
		for _, a := range args[like] {
			switch {
			case a.text == "{":
				inside = true
				s.Extra++
			case a.text == "}":
				inside = false
			case inside && (a.text == "," || a.text == ";"):
				s.Extra++
			case a.call && makers[strings.ToUpper(bare(a.text))]:
				s.Unsized = true
			}
		}
		if len(s.Read.Refs)+len(s.Read.Names) > 0 {
			out = append(out, s)
		}
	}
	return out
}

// argOf reads what an argument may refer to; one that uses a name LET gave
// may refer to whatever the formula does.
func argOf(arg, ts []token, params map[string]bool) Arg {
	for _, t := range arg {
		if t.word && params[strings.ToUpper(bare(t.text))] {
			a := argOf(ts, nil, nil)
			a.Alone = false
			return a
		}
	}
	text := join(arg)
	a := Arg{Refs: Refs(text)}
	seen := map[string]bool{}
	for i, t := range arg {
		if !t.word || t.call && IsFunction(strings.ToUpper(bare(t.text))) || i+1 < len(arg) && arg[i+1].text == "!" {
			continue
		}
		if p, ok := parseRef(t.text); ok && (p.kind == cellRef || i+1 < len(arg) && arg[i+1].text == ":" || i > 0 && arg[i-1].text == ":") {
			continue
		}
		if t.text[0] >= '0' && t.text[0] <= '9' || t.text[0] == '.' {
			continue
		}
		if u := strings.ToUpper(bare(t.text)); u != "TRUE" && u != "FALSE" && !seen[u] {
			seen[u] = true
			a.Names = append(a.Names, bare(t.text))
			if i > 1 && arg[i-1].text == "!" {
				if sheet, ok := qualifiedBy(arg, i-2); ok && sheet != "" {
					a.Scoped = append(a.Scoped, ScopedName{sheet, bare(t.text)})
				}
			}
		}
	}
	a.Alone = len(a.Refs)+len(a.Names) == 1 && pureRef(arg)
	return a
}
