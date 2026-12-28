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

// sheetSpan reads the two sheet names as one prefix. Excel quotes them
// together ('Jan 1:Mar 2'!), but other writers quote them separately.
// A range written with its sheet twice (D!A1:D!B2) is not a span.
func sheetSpan(ts []token, i int) (first, last string, at int, outside bool) {
	t := ts[i]
	if !t.word && !strings.HasPrefix(t.text, "'") || t.call || i+1 >= len(ts) {
		return "", "", -1, false
	}
	if ts[i+1].text == "!" {
		if !strings.HasPrefix(t.text, "'") || strings.LastIndexByte(t.text, ':') <= strings.LastIndexByte(t.text, ']') {
			return "", "", -1, false
		}
		first, last, _ = strings.Cut(unquoteSheet(t.text), ":")
		at = i + 1
	} else {
		if t.parameter || i > 0 && ts[i-1].text == "!" || t.word && strings.Contains(t.text, "$") {
			return "", "", -1, false
		}
		j := i + 1
		for j < len(ts) && strings.TrimSpace(ts[j].text) == "" {
			j++
		}
		if j >= len(ts) || ts[j].text != ":" {
			return "", "", -1, false
		}
		j++
		for j < len(ts) && strings.TrimSpace(ts[j].text) == "" {
			j++
		}
		if j+1 >= len(ts) || ts[j+1].text != "!" || !ts[j].word && !strings.HasPrefix(ts[j].text, "'") {
			return "", "", -1, false
		}
		first, last, at = unquoteSheet(t.text), unquoteSheet(ts[j].text), j+1
	}
	first = strings.TrimPrefix(first, "[0]")
	outside = strings.Contains(first, "[") || strings.Contains(last, "[") ||
		i > 0 && strings.HasPrefix(ts[i-1].text, "[") && ts[i-1].text != "[0]" && (i == 1 || !ts[i-2].word)
	return
}

// A spanPrefix stays literal when addresses shift. Jan in Jan:Mar!A1 is
// not a column, and the address belongs to the span, not just to Mar.
type spanPrefix struct {
	start, after int // bytes, through the !
	sheet        string
}

func maySpan(f string) bool {
	colon := strings.IndexByte(f, ':')
	return colon >= 0 && strings.LastIndexByte(f, '!') > colon
}

func spanPrefixes(f string) (out []spanPrefix) {
	if !maySpan(f) {
		return nil
	}
	buf := tokens.get()
	ts := lexInto(*buf, f)
	defer tokens.put(buf, ts)
	pos := 0
	for i := 0; i < len(ts); i++ {
		a, b, at, outside := sheetSpan(ts, i)
		if at < 0 {
			pos += len(ts[i].text)
			continue
		}
		if outside && i > 0 && strings.HasPrefix(ts[i-1].text, "[") {
			a = ts[i-1].text + a
		}
		start := pos
		for _, t := range ts[i : at+1] {
			pos += len(t.text)
		}
		out = append(out, spanPrefix{start, pos, a + ":" + b})
		i = at
	}
	return out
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
		first, last, at, other := sheetSpan(ts, i)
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
		switch {
		case other:
			outside = true
			if i > 0 && strings.HasPrefix(ts[i-1].text, "[") {
				rest[i-1].text = ""
			}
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

// Join is a range by what its ends may refer to. It is all of what holds them
// where Exact, and else lies in it.
type Join struct {
	Arg
	Exact bool
}

// joins lists the ranges of a formula that are not read as one reference:
// those an end of which is worked out (a call, something in parentheses, a
// name LET gives, the cells a formula spills to), and A1 : B2 and D!A1:D!B2.
func joins(ts []token, params map[string]bool) []Join {
	blank := func(i int) bool { return strings.TrimSpace(ts[i].text) == "" }
	var out []Join
	done := -1 // the last token of the range before
	for i, t := range ts {
		if t.text != ":" || i <= done {
			continue
		}
		// Back over what stands before it, and on over A1:B2:C3.
		worked, apart, from := false, false, i
		end := func(k int) { // a word at one of its ends
			worked = worked || ts[k].call || params[strings.ToUpper(bare(ts[k].text))]
		}
		k := i - 1
		for k >= 0 && blank(k) {
			apart = true
			k--
		}
		switch {
		case k < 0:
			continue
		case ts[k].text == ")" || ts[k].text == "#":
			worked = true
			if ts[k].text == "#" {
				k--
			}
			if k >= 0 && ts[k].text == ")" {
				for depth := 0; k >= 0; k-- {
					if ts[k].text == ")" {
						depth++
					} else if ts[k].text == "(" {
						if depth--; depth == 0 {
							break
						}
					}
				}
				if k > 0 && ts[k-1].call {
					k--
				}
			}
		case ts[k].word:
			end(k)
		}
		if from = max(k, 0); from > 1 && ts[from-1].text == "!" {
			from -= 2
		}
		to := i
		for to < len(ts) && ts[to].text == ":" {
			for to++; to < len(ts) && blank(to); {
				apart = true
				to++
			}
			if to+2 < len(ts) && ts[to+1].text == "!" {
				apart = true
				to += 2
			}
			if to >= len(ts) {
				break
			}
			if ts[to].word {
				end(to)
			}
			if open := to; ts[open].text == "(" || ts[open].call {
				worked = true
				for depth := 0; to < len(ts); to++ {
					if ts[to].text == "(" {
						depth++
					} else if ts[to].text == ")" {
						if depth--; depth == 0 {
							break
						}
					}
				}
			}
			for to++; to < len(ts) && blank(to); {
				to++
			}
			if to < len(ts) && ts[to].text == "#" {
				worked = true
				to++
			}
		}
		done = to - 1
		if worked || apart {
			a := argOf(ts[from:min(to, len(ts))], ts, params)
			out = append(out, Join{a, !worked && len(a.Names) == 0})
		}
	}
	return out
}

// NamesRowPast tells whether a formula may name a row past end: a number so large stands in it.
func NamesRowPast(f string, end int) bool {
	n := 0
	for i := range len(f) {
		if c := f[i]; c < '0' || c > '9' {
			n = 0
		} else if n = min(n*10+int(c-'0'), 1<<40); n > end {
			return true
		}
	}
	return false
}
