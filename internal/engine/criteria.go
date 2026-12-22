package engine

import (
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// A criterion of COUNTIF, SUMIF and the *IFS functions: "<5", ">=1/1/2024",
// "<>x", "a*", "", or a value. As in Excel: text compares without regard
// to case; * ? and ~ are wildcards in = and <> tests on text; text that
// reads as a number is matched as that number; a blank criterion matches
// blank cells.
type criterion struct {
	op      string // = <> < > <= >=
	kind    Kind   // Number, Text, Bool, Error, or Empty for "" / "<>"
	num     float64
	text    string // folded
	wild    bool
	pattern wild // text as a pattern, where it is one
	// nothing: "=" alone, which a formula's "" does not meet.
	nothing bool
	exact   Value // a value given as the criterion (not text)
	// unknown, when set, receives a cell's text whose match depends on
	// Excel's language setting.
	unknown *string
	// unordered, when set, receives a cell's text and the criterion's where
	// Excel's systems order the two apart (">co-op").
	unordered *[2]string
	// texts orders text.
	texts *textOrder
	// why says why the criterion itself is unknown: a date written as
	// text, which Excel reads by its language setting.
	why string
	// d1904: the workbook counts dates from 1904, so a date written as
	// text (2024-01-02) has a serial 1,462 days lower.
	d1904 bool
}

// parseCriterion reads a criterion. A date written as text in it reads
// only as ISO (2020-01-02), which every language of Excel reads alike;
// written otherwise (1/2/2020, Jan 2 2020) its reading depends on Excel's
// language setting, and the criterion is unknown.
func parseCriterion(c *ctx, v Value) criterion {
	cr := parseCriterionOf(v)
	if c != nil && c.e.Date1904 {
		cr.d1904 = true
		if cr.kind == Number && cr.text != "" && isISODateText(cr.text) {
			cr.num -= epoch1904
		}
	}
	return cr
}

func parseCriterionOf(v Value) criterion {
	switch v.Kind {
	case Number:
		return criterion{op: "=", kind: Number, num: v.Num}
	case Bool:
		return criterion{op: "=", kind: Bool, num: b2f(v.Bool)}
	case Error:
		return criterion{op: "=", kind: Error, text: v.Str}
	case Empty:
		// A blank cell as the criterion matches cells holding 0? Excel
		// reads it as "=0".
		return criterion{op: "=", kind: Number, num: 0}
	}
	s := v.Str
	op := "="
	for _, p := range []string{"<=", ">=", "<>", "<", ">", "="} {
		if strings.HasPrefix(s, p) {
			op, s = p, s[len(p):]
			break
		}
	}
	if s == "" {
		// "=" finds cells that hold nothing, "" those holding "" too.
		return criterion{op: op, kind: Empty, nothing: op == "=" && v.Str != ""}
	}
	if n, ok := universalNumberOf(strings.TrimSpace(s), false); ok {
		return criterion{op: op, kind: Number, num: n, text: foldCase(s)}
	}
	// A month's name alone ("March") is text to match: Excel matches it
	// with cells holding that text.
	digits := strings.ContainsAny(s, "0123456789")
	if digits && (dateText(s) || dayFirstDate(s)) {
		return criterion{op: op, kind: Text, text: foldCase(s),
			why: "its criterion " + strconv.Quote(v.Str) + " holds a date written as text, which Excel reads by its language setting (write it as a DATE, or as 2020-01-02)"}
	}
	if n, ok := textNumberOf(s, false); ok && digits {
		return criterion{op: op, kind: Number, num: n, text: foldCase(s)}
	}
	switch strings.ToUpper(s) {
	case "TRUE":
		return criterion{op: op, kind: Bool, num: 1}
	case "FALSE":
		return criterion{op: op, kind: Bool, num: 0}
	}
	if code, ok := errorAt(s); ok && code == strings.ToUpper(s) {
		return criterion{op: op, kind: Error, text: code}
	}
	cr := criterion{op: op, kind: Text, text: foldCase(s), wild: strings.ContainsAny(s, "*?~")}
	if cr.wild {
		cr.pattern = wildOf(cr.text)
	}
	return cr
}

func b2f(b bool) float64 {
	if b {
		return 1
	}
	return 0
}

// match tests a cell's value.
func (cr criterion) match(v Value) bool {
	switch cr.kind {
	case Empty:
		blank := v.Kind == Empty || v.Kind == Text && v.Str == ""
		switch cr.op {
		case "=":
			return blank && !(cr.nothing && v.Kind == Text)
		case "<>":
			return v.Kind != Empty
		}
		return false
	case Number:
		var x float64
		switch v.Kind {
		case Number:
			x = v.Num
		case Text:
			if cr.op != "=" && cr.op != "<>" {
				return false // only = and <> read text as a number
			}
			n, ok, dependent := readNumberOf(v.Str, false)
			if dependent && cr.unknown != nil {
				// Read by Excel's language: whether it matches cannot
				// be told.
				*cr.unknown = v.Str
			}
			if !ok {
				return cr.op == "<>"
			}
			if cr.d1904 && isISODateText(v.Str) {
				n -= epoch1904
			}
			x = n
		default:
			return cr.op == "<>"
		}
		return cmpOp(cr.op, cmpFloat(x, cr.num))
	case Bool:
		if v.Kind != Bool {
			return cr.op == "<>"
		}
		return cmpOp(cr.op, cmpFloat(b2f(v.Bool), cr.num))
	case Error:
		if v.Kind != Error {
			return cr.op == "<>"
		}
		return cmpOp(cr.op, strings.Compare(v.Str, cr.text))
	}
	// Text.
	if v.Kind != Text {
		if cr.op == "<>" {
			return true
		}
		if (cr.op == "=") && v.Kind == Empty {
			return false
		}
		return false
	}
	t := foldCase(v.Str)
	switch cr.op {
	case "=":
		if cr.wild {
			return cr.pattern.match(t)
		}
		return t == cr.text
	case "<>":
		if cr.wild {
			return !cr.pattern.match(t)
		}
		return t != cr.text
	}
	r, sure := cr.texts.compareText(v.Str, cr.text)
	if sure != certain && cr.unordered != nil {
		*cr.unordered = [2]string{v.Str, cr.text}
	}
	return cmpOp(cr.op, r)
}

func cmpOp(op string, r int) bool {
	switch op {
	case "=":
		return r == 0
	case "<>":
		return r != 0
	case "<":
		return r < 0
	case ">":
		return r > 0
	case "<=":
		return r <= 0
	}
	return r >= 0
}

// wild is a pattern with * (any run), ? (one character) and ~ (the next *, ?
// or ~ as itself; else a ~ like any other, as COUNTIF takes it: MATCH and
// SEARCH drop it first, see dropTildes), as the pieces its stars part.
type wild [][]rune

const anyOne = rune(-2) // a ? in a piece; -1 is no rune either

func wildOf(pattern string) wild {
	p := []rune(pattern)
	w := wild{nil}
	for i := 0; i < len(p); i++ {
		c := p[i]
		switch {
		case c == '*':
			w = append(w, nil)
			continue
		case c == '?':
			c = anyOne
		case c == '~' && i+1 < len(p) && (p[i+1] == '*' || p[i+1] == '?' || p[i+1] == '~'):
			i++
			c = p[i]
		}
		w[len(w)-1] = append(w[len(w)-1], c)
	}
	return w
}

// pieceAt tells whether a piece stands at the start of t.
func pieceAt(piece, t []rune) bool {
	if len(piece) > len(t) {
		return false
	}
	for i, c := range piece {
		if c != anyOne && c != t[i] {
			return false
		}
	}
	return true
}

// after finds a piece in t, the first there is, and gives what follows it.
func after(piece, t []rune) ([]rune, bool) {
	for ; len(t) >= len(piece); t = t[1:] {
		if pieceAt(piece, t) {
			return t[len(piece):], true
		}
		if len(t) == 0 {
			break
		}
	}
	return nil, false
}

// match tells whether the whole of a text matches. Both are folded.
func (w wild) match(text string) bool {
	t := []rune(text)
	first, last := w[0], w[len(w)-1]
	if !pieceAt(first, t) {
		return false
	}
	t = t[len(first):]
	if len(w) == 1 {
		return len(t) == 0
	}
	for _, piece := range w[1 : len(w)-1] {
		var ok bool
		if t, ok = after(piece, t); !ok {
			return false
		}
	}
	return len(t) >= len(last) && pieceAt(last, t[len(t)-len(last):])
}

func wildMatch(pattern, text string) bool { return wildOf(pattern).match(text) }

// find gives where in t the pattern first matches, -1 for nowhere. Where the
// first piece stands and the others do not follow, they follow none later.
func (w wild) find(t []rune) int {
	for i := 0; i <= len(t); i++ {
		if !pieceAt(w[0], t[i:]) {
			continue
		}
		rest, ok := t[i+len(w[0]):], true
		for _, piece := range w[1:] {
			if rest, ok = after(piece, rest); !ok {
				return -1
			}
		}
		return i
	}
	return -1
}

// dropTildes takes out each ~ that escapes no *, ? or ~: MATCH and SEARCH
// pass over it, so SEARCH("~b","a~b") is 3, MATCH("a~",{"a","a~"},0) is 1
// and SEARCH("~","a~b"), for nothing, is 1. COUNTIF does not: "~apple"
// counts no "apple".
func dropTildes(pattern string) string {
	if !strings.Contains(pattern, "~") {
		return pattern
	}
	var b strings.Builder
	for i := 0; i < len(pattern); i++ {
		if pattern[i] == '~' {
			if i+1 == len(pattern) || !strings.ContainsRune("*?~", rune(pattern[i+1])) {
				continue
			}
			b.WriteByte('~')
			i++
		}
		b.WriteByte(pattern[i])
	}
	return b.String()
}

// ifsExact is ifs for the functions that want a target as large as their
// ranges: SUMIFS(A1:A8,Q1:Q7,"East") is #VALUE!, where SUMIF stretches.
func ifsExact(c *ctx, op string, target Value, ranges, crits []Value) Value {
	if target.Kind == Ref && ranges[0].Kind == Ref {
		if a, b := target.Ref.Areas[0], ranges[0].Ref.Areas[0]; a.Rows() != b.Rows() || a.Cols() != b.Cols() {
			return errv(ErrValue)
		}
	}
	return ifs(c, op, target, ranges, crits)
}

// ifs is the engine of the conditional aggregates: op over target's cells
// (or a count) where every range's cell meets its criterion. Criteria
// that are arrays (in array evaluation) give an array of results.
func ifs(c *ctx, op string, target Value, ranges, crits []Value) Value {
	for _, r := range append(append([]Value{}, ranges...), target) {
		if r.Kind == Error {
			return r
		}
	}
	for _, r := range ranges {
		if r.Kind != Ref {
			return errv(ErrValue)
		}
	}
	if op != "count" && target.Kind != Ref {
		return errv(ErrValue)
	}
	// Each range is a grid of the same shape as the first; SUMIF's sum
	// range stretches from its top-left cell to that shape.
	shape := ranges[0].Ref.Areas[0]
	for _, r := range ranges[1:] {
		a := r.Ref.Areas[0]
		if a.Rows() != shape.Rows() || a.Cols() != shape.Cols() {
			return errv(ErrValue)
		}
	}
	// Only the cells up to the last filled row of any range can match
	// anything but a blank criterion; past it every range is blank.
	// The same goes for columns, and a range stretched past the sheet's edge
	// has no cells there.
	rows, cols := 0, 0
	for _, r := range append(append([]Value{}, ranges...), target) {
		if r.Kind != Ref {
			continue
		}
		a := r.Ref.Areas[0]
		b := c.bounded(r.Ref.Sheet, Area{a.R1, a.C1, min(a.R1+shape.Rows()-1, maxRows), min(a.C1+shape.Cols()-1, grid.MaxCols)})
		rows, cols = max(rows, b.R2-a.R1+1), max(cols, b.C2-a.C1+1)
	}
	rows, cols = min(rows, shape.Rows()), min(cols, shape.Cols())
	run := func(cs []criterion) Value {
		var unknown string
		var unordered [2]string
		for k := range cs {
			cs[k].unknown, cs[k].unordered, cs[k].texts = &unknown, &unordered, &c.e.texts
		}
		defer func() {
			if unordered[1] != "" {
				c.fail(languageOrder(unordered[0], unordered[1]))
			}
			if unknown != "" {
				c.fail(unsupported("it compares " + strconv.Quote(unknown) + " with a number, which depends on Excel's language setting"))
			}
		}()
		var acc []float64
		count := 0
		for i := 0; i < rows; i++ {
			for j := 0; j < cols; j++ {
				ok := true
				for k, r := range ranges {
					a := r.Ref.Areas[0]
					if !cs[k].match(c.cell(r.Ref.Sheet, a.R1+i, a.C1+j)) {
						ok = false
						break
					}
				}
				if !ok {
					continue
				}
				count++
				if op == "count" {
					continue
				}
				a := target.Ref.Areas[0]
				if a.R1+i > maxRows || a.C1+j > grid.MaxCols {
					continue // stretched past the sheet's edge
				}
				v := c.cell(target.Ref.Sheet, a.R1+i, a.C1+j)
				switch v.Kind {
				case Error:
					return v
				case Number:
					acc = append(acc, v.Num)
				}
			}
		}
		// Blank rows past the data match a blank criterion too.
		if (rows < shape.Rows() || cols < shape.Cols()) && op == "count" {
			blank := true
			for _, cr := range cs {
				if !cr.match(Value{}) {
					blank = false
				}
			}
			if blank {
				count += shape.Rows()*shape.Cols() - rows*cols
			}
		}
		switch op {
		case "count":
			return num(float64(count))
		case "sum":
			return num(sum(acc))
		case "average":
			if len(acc) == 0 {
				return errv(ErrDiv0)
			}
			return num(mean(acc))
		case "max", "min":
			if len(acc) == 0 {
				return num(0)
			}
			m := acc[0]
			for _, x := range acc[1:] {
				if op == "max" && x > m || op == "min" && x < m {
					m = x
				}
			}
			return num(m)
		}
		return errv(ErrValue)
	}
	// Criteria that are arrays apply one by one, giving an array. A range
	// of criteria does so in array evaluation; in a normal formula it
	// gives the cell in the formula's row or column, or #VALUE! when
	// there is none (Excel's implicit intersection, @F10:F14), which as a
	// criterion matches cells holding #VALUE!.
	var arrs []*Arr
	rr, cc := 1, 1
	for _, cv := range crits {
		var a *Arr
		if c.lifts(cv) {
			a = c.spread(cv)
		}
		arrs = append(arrs, a)
	}
	ends := make([]**Arr, len(arrs))
	for i := range arrs {
		ends[i] = &arrs[i]
	}
	full, ok := c.align(ends...)
	if !ok {
		return c.unfollowed()
	}
	for _, a := range arrs {
		if a != nil {
			rr, cc = max(rr, a.Rows), max(cc, a.Cols)
		}
	}
	// An error is a criterion like any value: COUNTIF(A:A,#N/A) counts
	// the cells holding #N/A.
	known := func(cv Value) (criterion, *Value) {
		if cv.Kind == Error && (cv.Str == ErrUnsupported || cv.Str == ErrCycle) {
			return criterion{}, &cv
		}
		if tooLong(cv) {
			v := errv(ErrValue) // its operator counts too: "<>" and 254 letters
			return criterion{}, &v
		}
		cr := parseCriterion(c, cv)
		if cr.why != "" {
			v := c.fail(unsupported(cr.why))
			return criterion{}, &v
		}
		return cr, nil
	}
	if rr == 1 && cc == 1 && full == 0 {
		cs := make([]criterion, len(crits))
		for k, cv := range crits {
			cr, err := known(c.scalar(cv))
			if err != nil {
				return *err
			}
			cs[k] = cr
		}
		return run(cs)
	}
	out := newArr(rr, cc)
	for i := 0; i < rr; i++ {
		for j := 0; j < cc; j++ {
			cs := make([]criterion, len(crits))
			for k, cv := range crits {
				if arrs[k] != nil {
					cv = pick(arrs[k], i, j)
				} else {
					cv = c.scalar(cv)
				}
				cr, err := known(cv)
				if err != nil {
					return *err
				}
				cs[k] = cr
			}
			out.V[i*cc+j] = run(cs)
		}
	}
	return arrOf(tailed(out, full))
}
