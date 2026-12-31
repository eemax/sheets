package formula

import (
	"fmt"
	"regexp"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// What Excel's newer formulas are stored as, where that is not what a person
// types (seen in the files desktop Excel saves):
//
//	LAMBDA(x,[y],x)     _xlfn.LAMBDA(_xlpm.x,_xlop.y,_xlpm.x)   a parameter one may leave out
//	BYROW(A1:C3,SUM)    _xlfn.BYROW(A1:C3,_xleta.SUM)           a function passed by name
//	A1:.C9              _xlfn._TRO_TRAILING(A1:C9)              a reference without its empty end
//	A1.:C9              _xlfn._TRO_LEADING(A1:C9)               without its empty beginning
//	A1.:.C9             _xlfn._TRO_ALL(A1:C9)                   without either

// xleta is before a function passed by name.
const xleta = "_xleta."

// optional is the name of a parameter LAMBDA can do without, written [b] and
// held by the lexer as one token: "" for any other text.
func optional(text string) string {
	if len(text) < 3 || text[0] != '[' || text[len(text)-1] != ']' {
		return ""
	}
	name := strings.TrimSpace(text[1 : len(text)-1])
	for i := 0; i < len(name); i++ {
		if !isWordChar(name[i]) && name[i] != '\\' {
			return ""
		}
	}
	return name
}

// optionalStored is the same of the stored form, _xlop.b.
func optionalStored(text string) (string, bool) {
	if len(text) > len(xlop) && strings.EqualFold(text[:len(xlop)], xlop) {
		return text[len(xlop):], true
	}
	return "", false
}

// ByName is the function a word passes by name, SUM for _xleta.SUM: "" for any
// other word.
func ByName(word string) string {
	if len(word) > len(xleta) && strings.EqualFold(word[:len(xleta)], xleta) {
		return strings.ToUpper(word[len(xleta):])
	}
	return ""
}

// marked tells whether a word carries one of the marks that stay on it in
// memory: _xleta.SUM, _xlop.b.
func marked(word string) bool {
	_, ok := optionalStored(word)
	return ok || ByName(word) != ""
}

// ---- functions passed by name ----

// taker is which argument of a function is itself a function: its place, or -1
// for the last.
var taker = map[string]int{"MAP": -1, "REDUCE": -1, "SCAN": -1, "BYROW": -1, "BYCOL": -1, "MAKEARRAY": -1, "GROUPBY": 2, "PIVOTBY": 3}

// SUM can as well be a name of the workbook (Price and Rate are functions
// too), so only a place that takes a function counts: the last argument of
// BYROW and its like, GROUPBY's third, what LET calls f in f(…), and what a
// LAMBDA in sight calls. In memory the text keeps the mark, as a file does:
// ShowAt takes it off.

// maybeTakes is a quick look for a formula that takes functions.
func maybeTakes(f string) bool {
	if strings.Contains(f, ")(") || strings.Contains(f, ") (") {
		return true
	}
	for i := 0; i < len(f); i++ {
		if f[i] != '(' || i < 3 {
			continue
		}
		switch f[i-1] | 0x20 {
		case 'p', 'e', 'n', 'w', 'l', 'y', 't': // MAP REDUCE SCAN BYROW BYCOL MAKEARRAY GROUPBY PIVOTBY LET
			j := i
			for j > 0 && isWordChar(f[j-1]) {
				j--
			}
			n := strings.ToUpper(bare(f[j:i]))
			if _, ok := taker[n]; ok || n == "LET" {
				return true
			}
		}
	}
	return false
}

func functionWords(ts []token) map[int]bool {
	params := lambdaParams(ts)
	out := map[int]bool{}
	word := func(sp [2]int) (int, bool) { // a lone word as an argument
		at := -1
		for i := sp[0]; i < sp[1]; i++ {
			if strings.TrimSpace(ts[i].text) == "" {
				continue
			}
			if at >= 0 || !ts[i].word || ts[i].call {
				return 0, false
			}
			at = i
		}
		return at, at >= 0
	}
	name := func(i int) string { return strings.ToUpper(bare(ts[i].text)) }
	// asked are the names of LET and LAMBDA that stand where a function goes.
	asked := map[string]bool{}
	for i, t := range ts {
		if t.call && params[name(i)] {
			asked[name(i)] = true
		}
	}
	lone := func(sp [2]int) (int, bool) {
		if at, ok := word(sp); ok {
			if n := name(at); params[n] {
				asked[n] = true
			} else if IsFunction(n) && n != "TRUE" && n != "FALSE" {
				return at, true
			}
		}
		return 0, false
	}
	var slot func(sp [2]int)
	slot = func(sp [2]int) {
		if at, ok := lone(sp); ok {
			out[at] = true
			return
		}
		// HSTACK(SUM,COUNT) passes both.
		for i := sp[0]; i < sp[1]; i++ {
			if strings.TrimSpace(ts[i].text) == "" {
				continue
			}
			if n := name(i); ts[i].call && (n == "HSTACK" || n == "VSTACK") {
				for _, a := range argSpans(ts, i+1) {
					slot(a)
				}
			}
			return
		}
	}
	for i, t := range ts {
		if !t.call {
			continue
		}
		n := name(i)
		k, takes := taker[n]
		if !takes {
			continue
		}
		args := argSpans(ts, i+1)
		if k < 0 {
			k = len(args) - 1
		}
		if k > 0 && k < len(args) {
			slot(args[k])
		}
	}
	// What LET names, and what is given to a LAMBDA in sight, where that name
	// is called or passed on.
	bodies := map[string]int{} // a LET name: the LAMBDA it stands for
	give := func(lambda, open int) {
		ps, as := argSpans(ts, lambda+1), argSpans(ts, open)
		for k := 0; k < len(ps)-1 && k < len(as); k++ {
			p := ""
			for j := ps[k][0]; j < ps[k][1]; j++ {
				if o := optional(ts[j].text); o != "" {
					p = strings.ToUpper(o)
				} else if o, ok := optionalStored(ts[j].text); ok {
					p = strings.ToUpper(o)
				} else if ts[j].word {
					p = name(j)
				}
			}
			if at, ok := lone(as[k]); ok && asked[p] {
				out[at] = true
			}
		}
	}
	for i, t := range ts {
		if !t.call || name(i) != "LET" {
			continue
		}
		args := argSpans(ts, i+1)
		for k := 0; k+1 < len(args); k += 2 {
			p, ok := word(args[k])
			if !ok {
				continue
			}
			if at, ok := lone(args[k+1]); ok && asked[name(p)] {
				out[at] = true
			}
			for j := args[k+1][0]; j < args[k+1][1]; j++ {
				if strings.TrimSpace(ts[j].text) == "" {
					continue
				}
				if ts[j].call && name(j) == "LAMBDA" {
					bodies[name(p)] = j
				}
				break
			}
		}
	}
	for i, t := range ts {
		if !t.call {
			continue
		}
		if j, ok := bodies[name(i)]; ok && params[name(i)] {
			give(j, i+1)
		}
		end := closing(ts, i+1)
		if end+1 >= len(ts) || ts[end+1].text != "(" {
			continue
		}
		if name(i) == "LAMBDA" {
			give(i, end+1)
			continue
		}
		for _, a := range argSpans(ts, i+1) { // IF(A1,SUM,MAX)(B1:B9)
			if at, ok := lone(a); ok {
				out[at] = true
			}
		}
	}
	return out
}

// boundWords finds the words that are parameters of a LET or a LAMBDA around
// them: where each is declared, and where it counts. LET's names count in what
// comes after them, not in their own value: in LET(f,LAMBDA(n,f(n-1)),f(5))
// Excel knows no f within the LAMBDA.
func boundWords(ts []token) map[int]bool {
	var out map[int]bool
	bind := func(at int, from, to int) {
		name := bare(ts[at].text)
		if o := optional(ts[at].text); o != "" {
			name = o
		} else if o, ok := optionalStored(ts[at].text); ok {
			name = o
		}
		if out == nil {
			out = map[int]bool{}
		}
		out[at] = true
		_, opt := optionalStored(ts[at].text)
		told := opt || isMarked(ts[at].text)
		for i := from; i < to; i++ {
			if ts[i].call && IsFunction(name) {
				continue // LET(sum,5,SUM(1,2)): the function goes before
			}
			if told && !ts[i].call && !isMarked(ts[i].text) && refAt(ts, i) {
				continue // LET(_xlpm.k,2,SUM(K:K)): the column, as the mark tells
			}
			if ts[i].word && strings.EqualFold(bare(ts[i].text), name) && (i+1 >= len(ts) || ts[i+1].text != "!") && ts[i-1].text != "!" {
				out[i] = true
			}
		}
	}
	for i, t := range ts {
		if !t.call {
			continue
		}
		fn := strings.ToUpper(bare(t.text))
		if fn != "LET" && fn != "LAMBDA" {
			continue
		}
		args := argSpans(ts, i+1)
		for k := 0; k < len(args)-1; k++ {
			if fn == "LET" && k%2 == 1 {
				continue
			}
			at, n := -1, 0
			for j := args[k][0]; j < args[k][1]; j++ {
				if strings.TrimSpace(ts[j].text) != "" {
					at = j
					n++
				}
			}
			if n != 1 || ts[at].call {
				continue
			}
			_, stored := optionalStored(ts[at].text)
			if opt := stored || optional(ts[at].text) != ""; !opt && !ts[at].word || opt && fn == "LET" {
				continue
			}
			from := args[k][1]
			if fn == "LET" {
				from = args[k+1][1]
			}
			bind(at, from, args[len(args)-1][1])
		}
	}
	return out
}

// isMarked tells whether a word has the mark of a name of LET or LAMBDA.
func isMarked(w string) bool {
	return len(w) > len(xlpm) && strings.EqualFold(w[:len(xlpm)], xlpm)
}

// refAt tells whether the word at ts[i] is a reference where it stands: a cell, or
// a column beside a :.
func refAt(ts []token, i int) bool {
	p, ok := parseRef(ts[i].text)
	return ok && (p.kind == cellRef || i > 0 && ts[i-1].text == ":" || i+1 < len(ts) && ts[i+1].text == ":")
}

// closing is the ) of the ( at ts[open], or the end.
func closing(ts []token, open int) int {
	depth := 0
	for i := open; i < len(ts); i++ {
		switch ts[i].text {
		case "(":
			depth++
		case ")":
			if depth--; depth == 0 {
				return i
			}
		}
	}
	return len(ts)
}

// ---- trimmed references ----

const (
	troAll      = "_TRO_ALL"
	troLeading  = "_TRO_LEADING"
	troTrailing = "_TRO_TRAILING"
)

// isRefWord tells whether a word is a cell, a column or a row: an end of a
// range.
func isRefWord(w string) bool {
	_, ok := parseRef(w)
	return ok
}

// readsAsRef tells whether a name of LET or LAMBDA is a cell or a column too: k2,
// s, tax. Excel takes it for the name wherever that is in scope, on both sides of a
// : as well, LET(s,B2,e,B5,SUM(s:e)). So in memory it keeps its mark wherever it
// stands: all that reads or moves references then passes it by, and K:K beside it
// is the column still.
func readsAsRef(w string) bool {
	return w != "" && isAlpha(w[0]) && isRefWord(w)
}

// mayDeclare is a quick look for LET and LAMBDA. One with more of them than fit in a
// formula of Excel is none (8,192 letters), and following its names would take hours.
func mayDeclare(f string) bool {
	n := 0
	for i := 3; i < len(f) && n <= 1500; i++ {
		if f[i] == '(' && (strings.EqualFold(f[i-3:i], "LET") || i >= 6 && strings.EqualFold(f[i-6:i], "LAMBDA")) {
			n++
		}
	}
	return n > 0 && n <= 1500
}

// markNames marks the names of LET and LAMBDA that read as references, which are
// not marked in a text as typed or shown.
func markNames(f string) string {
	if !mayDeclare(f) {
		return f
	}
	ts := lex(f)
	changed := false
	for i := range boundWords(ts) {
		if ts[i].call {
			continue // a1(5) is no cell; in memory it has no mark (ownCall)
		}
		if readsAsRef(ts[i].text) {
			ts[i].text, changed = xlpm+ts[i].text, true
		} else if o := optional(ts[i].text); readsAsRef(o) {
			ts[i].text, changed = xlop+o, true
		}
	}
	if !changed {
		return f
	}
	return join(ts)
}

// Marked gives the parser a formula with its LET and LAMBDA names
// marked, and each spill as a call, including INDEX(…)# and name#.
func Marked(f string) string { return spillRefsToFile(markNames(f)) }

// asGiven gives a formula that was taken apart and changed the form it came in: of
// one as typed, with a name of LET or LAMBDA that reads as a reference unmarked, the
// marks it was read by come off again (see Unmarked). All that moves references
// ends with it, so nobody who hands over a text has to think of them.
func asGiven(f string, out *string) {
	if *out != f {
		*out = lostAnchors(*out)
		if markNames(f) != f {
			*out = Unmarked(*out)
		}
	}
}

// Unmarked takes off the marks of LET's and LAMBDA's names that memory keeps
// (_xlpm.s), for a text that is entered again. They stay where a column is called as
// a name is by now, LET(_xlpm.k,2,SUM(K:K)): entered without, K would be the name.
func Unmarked(f string) string {
	if out := unmarked(f); markNames(out) == markNames(f) {
		return out
	}
	return f
}

// ToEnter is ShowAt for a text that is entered again: see Unmarked.
func ToEnter(f string) string {
	if Unmarked(f) == f && unmarked(f) != f {
		return f
	}
	return ShowAt(f)
}

func unmarked(f string) string {
	if !strings.Contains(f, "_xl") {
		return f
	}
	ts := lex(f)
	for i, t := range ts {
		if isMarked(t.text) && !t.call && readsAsRef(bare(t.text)) {
			ts[i].text = bare(t.text)
		} else if o, ok := optionalStored(t.text); ok && readsAsRef(o) {
			ts[i].text = "[" + o + "]"
		}
	}
	return join(ts)
}

// rowOrColumn is a row or a column written as R1C1 has it: r2, c5, rc3.
var rowOrColumn = regexp.MustCompile(`^(?i:(r)|r?c)([0-9]{1,7})$`)

// parameterFault says why Excel does not take a name for LET or LAMBDA, typed:
// k2, tax2024 and r1c1 it takes, r2 and c5 not.
func parameterFault(name string) string {
	switch {
	case strings.EqualFold(name, "TRUE") || strings.EqualFold(name, "FALSE"):
		return "it is a value"
	case strings.Contains(name, "."):
		return "it has a point"
	case strings.Contains(name, "$"):
		return "it has a $"
	}
	if m := rowOrColumn.FindStringSubmatch(name); m != nil {
		n, most := 0, grid.MaxCols
		if m[1] != "" {
			most = grid.MaxRows
		}
		if fmt.Sscan(m[2], &n); n >= 1 && n <= most {
			return "Excel reads a row or a column in it"
		}
	}
	return ""
}

// checkParameters refuses the names of LET and LAMBDA that Excel refuses when
// typed. A file can hold some of them, marked, and they are kept.
func checkParameters(f string) error {
	if !mayDeclare(f) {
		return nil
	}
	ts := lex(f)
	// Inspect each LET's declarations separately: a nested LET can
	// reuse a name, but one LET cannot give it two values.
	for i, t := range ts {
		if !t.call || isMarked(t.text) || !strings.EqualFold(bare(t.text), "LET") {
			continue
		}
		args := argSpans(ts, i+1)
		seen := map[string]bool{}
		for k := 0; k < len(args)-1; k += 2 {
			arg := trim(ts[args[k][0]:args[k][1]])
			if len(arg) != 1 || !arg[0].word {
				return fmt.Errorf("LET needs a name like x for argument %d", k+1)
			}
			name := arg[0].text
			if !isMarked(name) {
				if why := nameSpelling(name); why != "" {
					return fmt.Errorf("LET needs a name for argument %d: %s", k+1, why)
				}
			}
			key := strings.ToUpper(bare(name))
			if seen[key] {
				return fmt.Errorf("LET defines %s twice: give the second value another name", bare(name))
			}
			seen[key] = true
		}
	}
	for i := range boundWords(ts) {
		name := ts[i].text
		if o := optional(name); o != "" {
			name = o
		}
		if isMarked(name) {
			continue
		}
		if why := parameterFault(name); why != "" {
			return fmt.Errorf("Excel does not take %s for a name of LET or LAMBDA (%s): name it otherwise, like %s_", name, why, strings.Trim(strings.NewReplacer(".", "_", "$", "").Replace(name), "_"))
		}
	}
	return nil
}

// trimmedAt finds a trimmed reference whose : is ts[i]: the function it is
// stored as.
func trimmedAt(ts []token, i int) (fn string, ok bool) {
	if ts[i].text != ":" || i == 0 || i+1 >= len(ts) || !ts[i-1].word || !ts[i+1].word {
		return "", false
	}
	a, b := ts[i-1].text, ts[i+1].text
	lead, trail := strings.HasSuffix(a, "."), strings.HasPrefix(b, ".")
	if !lead && !trail || !isRefWord(strings.TrimSuffix(a, ".")) || !isRefWord(strings.TrimPrefix(b, ".")) {
		return "", false
	}
	switch {
	case lead && trail:
		return troAll, true
	case lead:
		return troLeading, true
	}
	return troTrailing, true
}

// untrimmed writes trimmed references as calls of the functions a file stores
// them as, A1:.C9 as _TRO_TRAILING(A1:C9). That is how they are held in memory
// too, so that all that reads or moves references finds a range there.
func untrimmed(f, prefix string) string {
	if !strings.Contains(f, ":.") && !strings.Contains(f, ".:") {
		return f
	}
	ts := lex(f)
	changed := false
	for i := range ts {
		fn, ok := trimmedAt(ts, i)
		if !ok {
			continue
		}
		start := i - 1
		if start >= 2 && ts[start-1].text == "!" {
			start -= 2
			if start >= 1 && strings.HasPrefix(ts[start-1].text, "[") {
				start--
			}
		}
		ts[i-1].text = strings.TrimSuffix(ts[i-1].text, ".")
		ts[i+1].text = strings.TrimPrefix(ts[i+1].text, ".") + ")"
		ts[start].text = prefix + fn + "(" + ts[start].text
		changed = true
	}
	if !changed {
		return f
	}
	return join(ts)
}

// showModern writes the stored forms of this file as a person types them. A
// trimmed reference that holds no range any more (its cells were deleted) stays
// a call.
func showModern(f string) string {
	if !strings.Contains(f, "_TRO_") && !strings.Contains(f, "_xl") {
		return f
	}
	ts := lex(f)
	for i, t := range ts {
		if o, ok := optionalStored(t.text); ok {
			ts[i].text = "[" + o + "]"
		} else if ownCall(t) && !t.call {
			ts[i].text = bare(t.text) // LET(k2,…): typed so, it is that name again
		} else if fn := ByName(t.text); fn != "" {
			ts[i].text = fn
		}
	}
	for i := range ts {
		fn := bare(ts[i].text)
		if !ts[i].call || fn != troAll && fn != troLeading && fn != troTrailing {
			continue
		}
		end := closing(ts, i+1)
		if end >= len(ts) || end-3 <= i+1 || ts[end-2].text != ":" || !isRefWord(ts[end-1].text) || !isRefWord(ts[end-3].text) {
			continue
		}
		if n := end - 3 - (i + 2); n > 0 && ts[end-4].text != "!" || n > 3 {
			continue
		}
		ts[i].text, ts[i+1].text, ts[end].text = "", "", ""
		if fn != troTrailing {
			ts[end-3].text += "."
		}
		if fn != troLeading {
			ts[end-1].text = "." + ts[end-1].text
		}
	}
	return join(ts)
}
