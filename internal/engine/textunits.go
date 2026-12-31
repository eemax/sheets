package engine

import (
	"math"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf16"
	"unicode/utf8"
)

// Excel's text is UTF-16, and most text functions count its units: a
// character above U+FFFF, as an emoji, is two. LEN("😀") is 2, and
// FIND("b","😀b") is 3. LEFT and RIGHT count characters all the same:
// LEFT("😀b",1) is 😀.

// maxText is the longest text a cell or a function's result holds, in units.
const maxText = 32767

// len16 is a text's length in UTF-16 units.
func len16(s string) int {
	n := 0
	for i := 0; i < len(s); i++ {
		// One unit for each character, two for one of four bytes: count
		// the bytes that begin one, and those that begin a long one again.
		if s[i]&0xC0 != 0x80 {
			n++
			if s[i] >= 0xF0 {
				n++
			}
		}
	}
	return n
}

// at16 is the byte where unit n of s begins (the end, past it). whole is
// false when n is the second unit of a pair; the byte is then the pair's.
func at16(s string, n int) (at int, whole bool) {
	for i, r := range s {
		if n <= 0 {
			return i, true
		}
		if r > 0xFFFF {
			if n == 1 {
				return i, false
			}
			n--
		}
		n--
	}
	return len(s), true
}

// halfPair is the unknown value of a text that would hold half a pair of
// UTF-16 units: Excel keeps it (LEN(MID("a😀b",2,1)) is 1), sheets' text
// cannot.
func halfPair(fn string) Value {
	return unsupported(fn + " cuts a character of two UTF-16 units (as an emoji) in half")
}

// asUnits rewrites a text with one rune for each UTF-16 unit, halves of a
// pair as private characters, so that what counts runes counts units.
func asUnits(s string) string {
	if len16(s) == utf8.RuneCountInString(s) {
		return s
	}
	var b strings.Builder
	for _, u := range utf16.Encode([]rune(s)) {
		r := rune(u)
		if utf16.IsSurrogate(r) {
			r += 0x100000
		}
		b.WriteRune(r)
	}
	return b.String()
}

// tooManyBytes is more than a text of maxText characters can take.
const tooManyBytes = 4 * maxText

// joined is a text made of parts, or tooLong when it is over the limit.
func joined(s, tooLong string) Value {
	if len(s) > maxText && len16(s) > maxText {
		return errv(tooLong)
	}
	return str(s)
}

// character tells whether a code point is one UNICHAR gives: no surrogate
// (55296) and none Unicode keeps as no character (64976 to 65007, and the
// last two of every plane, 65534 and 65535 first).
func character(r rune) bool {
	return utf8.ValidRune(r) && r&0xFFFE != 0xFFFE && (r < 0xFDD0 || r > 0xFDEF)
}

// ---- delimiters, for TEXTBEFORE, TEXTAFTER and TEXTSPLIT ----

// delimiters are the texts one of these functions looks for, all at once:
// TEXTAFTER("a-b_c",{"_","-"}) is b_c, after the first of any. Where two
// match at one place the longer counts: TEXTSPLIT("a--b",{"-","--"}) is
// {"a","b"}.
type delimiters struct {
	texts [][]rune
	empty bool // one is ""
	fold  bool // match_mode 1: no regard to case
}

// delimitersOf reads the argument, a value or an array. A range of several
// cells with nothing in one is refused, as Excel does but in an array formula,
// where TEXTAFTER("a-b",E1:E8) finds the "" of E6.
func delimitersOf(c *ctx, v Value) (d delimiters, bad *Value) {
	many := v.Kind == Ref && isMulti(v)
	c.eachValue(v, false, func(x Value, _ bool) bool {
		s, err := toText(x)
		if err == nil && s == "" && many && (!c.array || x.Kind == Empty) {
			e := errv(ErrValue)
			if c.array {
				e = c.fail(unsupported("whether a blank cell counts among several delimiters in an array formula is not known"))
			}
			err = &e
		}
		if err != nil {
			bad = err
			return false
		}
		if s == "" {
			d.empty = true
		} else {
			c.e.space.reserve(1, 1)
			c.e.space.addText(4 * len(s))
			d.texts = append(d.texts, []rune(s))
		}
		return true
	})
	return d, bad
}

// at is the length of the longest delimiter at rs[i:], 0 for none.
func (d delimiters) at(rs []rune, i int) int {
	best := 0
	for _, t := range d.texts {
		if len(t) <= best || i+len(t) > len(rs) {
			continue
		}
		same := true
		for k, r := range t {
			if x := rs[i+k]; x != r && (!d.fold || foldCase(string(x)) != foldCase(string(r))) {
				same = false
				break
			}
		}
		if same {
			best = len(t)
		}
	}
	return best
}

// find is the place of the nth delimiter, from the end when n is below 0:
// the search goes on from the one before, so that in "aaaaa" the last "aa"
// stands before "" and the last but one before "aa".
func (d delimiters) find(rs []rune, n int) (start, end int, seen int) {
	if n > 0 {
		for i := 0; i < len(rs); {
			k := d.at(rs, i)
			if k == 0 {
				i++
				continue
			}
			if seen++; seen == n {
				return i, i + k, seen
			}
			i += k
		}
		return -1, -1, seen
	}
	for i := len(rs) - 1; i >= 0; i-- {
		if k := d.at(rs, i); k > 0 {
			if seen++; seen == -n {
				return i, i + k, seen
			}
			rs = rs[:i]
		}
	}
	return -1, -1, seen
}

// switchArg reads an argument that is 0 or 1 (match_mode, match_end); any
// other number is #VALUE!, a fraction is cut.
func switchArg(a []Value, i int) (bool, *Value) {
	x, err := numArg(a, i, 0)
	if err != nil {
		return false, err
	}
	if x <= -1 || x >= 2 {
		e := errv(ErrValue)
		return false, &e
	}
	return x >= 1, nil
}

// textBeside is TEXTBEFORE and TEXTAFTER.
func textBeside(after bool) *fnSpec {
	return &fnSpec{min: 2, max: 6, args: []argKind{aVal, aRef, aVal}, f: func(c *ctx, a []Value) Value {
		text, err := toText(a[0])
		if err != nil {
			return *err
		}
		d, err := delimitersOf(c, a[1])
		if err != nil {
			return *err
		}
		inst, err := numArg(a, 2, 1)
		if err != nil {
			return *err
		}
		if d.fold, err = switchArg(a, 3); err != nil {
			return *err
		}
		toEnd, err := switchArg(a, 4)
		if err != nil {
			return *err
		}
		// The whole number below it, for negative ones too: -1.9 is -2.
		if inst = math.Floor(inst); inst == 0 {
			return errv(ErrValue)
		}
		rs := []rune(text)
		cut := func(start, end int) Value {
			if after {
				return str(string(rs[end:]))
			}
			return str(string(rs[:start]))
		}
		if d.empty {
			// "" stands at the start, or at the end counted from there,
			// however many are asked for: TEXTAFTER("abc","",4) is abc.
			if inst > 0 {
				return cut(0, 0)
			}
			return cut(len(rs), len(rs))
		}
		// An instance above the text's length is #VALUE!, whatever
		// if_not_found says; left out, it is not looked at:
		// TEXTAFTER("","-",1) is #VALUE!, TEXTAFTER("","-") is #N/A.
		if _, given := opt(a, 2); given && math.Abs(inst) > float64(len16(text)) {
			return errv(ErrValue)
		}
		n := int(inst)
		start, end, seen := d.find(rs, n)
		switch {
		case start >= 0:
			return cut(start, end)
		case toEnd && len(rs) > 0 && seen == max(n, -n)-1:
			// match_end: the text's end is one delimiter more, or its start
			// from the end: TEXTBEFORE("a-b-c","-",3,,1) is a-b-c.
			if n > 0 {
				return cut(len(rs), len(rs))
			}
			return cut(0, 0)
		}
		if v, ok := opt(a, 5); ok {
			if v.Kind == Empty {
				return str("")
			}
			return v
		}
		return errv(ErrNA)
	}}
}

// textSplit is TEXTSPLIT. The delimiters of columns come before those of
// rows where both match. An empty text or delimiter is #VALUE!.
func textSplit(c *ctx, a []Value) Value {
	text, err := toText(a[0])
	if err != nil {
		return *err
	}
	var by [2]delimiters // of columns, of rows
	for i := range by {
		v, ok := opt(a, i+1)
		if !ok {
			continue
		}
		if by[i], err = delimitersOf(c, v); err != nil {
			return *err
		}
	}
	ignore, err := boolArg(a, 3, false)
	if err != nil {
		return *err
	}
	fold, err := switchArg(a, 4)
	if err != nil {
		return *err
	}
	pad := errv(ErrNA)
	if len(a) > 5 {
		if isMulti(a[5]) {
			return errv(ErrValue)
		}
		pad = c.scalar(a[5])
		if isMissing(pad) {
			pad = Value{} // TEXTSPLIT("a-b;c","-",";",,,) pads with a blank: 0
		}
	}
	if text == "" || by[0].empty || by[1].empty || len(by[0].texts)+len(by[1].texts) == 0 {
		return errv(ErrValue)
	}
	by[0].fold, by[1].fold = fold, fold
	rs := []rune(text)
	var grid [][]string
	var row []string
	from := 0
	cell := func(to int) {
		if to > from || !ignore {
			row = append(row, string(rs[from:to]))
		}
	}
	endRow := func() {
		if len(row) > 0 {
			grid = append(grid, row)
		}
		row = nil
	}
	for i := 0; i < len(rs); {
		k := by[0].at(rs, i)
		if k > 0 {
			cell(i)
		} else if k = by[1].at(rs, i); k > 0 {
			cell(i)
			endRow()
		} else {
			i++
			continue
		}
		i += k
		from = i
	}
	cell(len(rs))
	endRow()
	cols := 0
	for _, r := range grid {
		cols = max(cols, len(r))
	}
	if cols == 0 {
		return errv(ErrCalc)
	}
	out := c.newArr(len(grid), cols)
	for i := range grid {
		for j := 0; j < cols; j++ {
			v := pad
			if j < len(grid[i]) {
				v = str(grid[i][j])
			}
			out.V[i*cols+j] = v
		}
	}
	return arrOf(out)
}

// ---- numbers from text ----

// valueText reads text as VALUE does, dependent as readNumber. Beyond readNumber it knows a percent
// sign in front (VALUE("%10") is 0.1) and a whole number with a fraction
// (VALUE("1 1/2") is 1.5), which every language reads alike; and it refuses
// a no-break space or a tab around the number, which readNumber cuts off.
func valueText(s string) (n float64, ok, dependent bool) {
	t := strings.Trim(s, " ")
	if t != strings.TrimSpace(t) {
		return 0, false, false
	}
	if n, ok := mixedNumber(t); ok {
		return n, true, false
	}
	if n, ok, dependent = readNumber(t); ok || dependent {
		return n, ok, dependent
	}
	// One percent sign, in front, behind the number's sign or before it.
	body, minus := t, false
	if body != "" && (body[0] == '-' || body[0] == '+') {
		minus, body = body[0] == '-', strings.TrimLeft(body[1:], " ")
	}
	if foreignNumber(t) {
		return 0, false, true
	}
	body, found := strings.CutPrefix(body, "%")
	if !found || strings.Contains(body, "%") || dateText(body) {
		return 0, false, false
	}
	body = strings.TrimLeft(body, " ")
	if minus && body != "" && (body[0] == '-' || body[0] == '+') {
		return 0, false, false
	}
	if n, ok = mixedNumber(body); !ok {
		n, ok, dependent = readNumber(body)
	}
	if minus {
		n = -n
	}
	return n / 100, ok, dependent
}

// foreignNumber tells whether text reads as a number once what depends on
// the language is taken off: a currency sign (VALUE("€5") is 5 where Excel
// takes euros for money, #VALUE! elsewhere), commas between thousands,
// parentheses ("(10)%", "$1 1/2"). Its caller has tried it as it is.
func foreignNumber(t string) bool {
	u := strings.Map(func(r rune) rune {
		if r == ',' || r == '(' || r == ')' || unicode.Is(unicode.Sc, r) {
			return -1
		}
		return r
	}, t)
	if _, ok := mixedNumber(strings.Trim(strings.Replace(u, " -", " ", 1), " ")); ok {
		return true // "1 -1/2" too: the date 1/1/2002 in English
	}
	if u == t || strings.HasSuffix(t, "$") {
		return false
	}
	plain := strings.Trim(strings.Trim(u, " "), "-")
	_, ok, dependent := readNumber(plain)
	symbol := strings.IndexFunc(t, func(r rune) bool { return r != '$' && unicode.Is(unicode.Sc, r) }) >= 0
	return (ok || dependent) && (symbol || strings.HasPrefix(t, "(") && strings.HasSuffix(t, ")%"))
}

// mixedNumber reads "1 1/2": a whole number, one space, and a fraction of
// at most five digits a side; a sign in front, a percent sign behind.
// "1  1/2" and "1 1 / 2" are no numbers.
func mixedNumber(t string) (float64, bool) {
	t, pct := strings.CutSuffix(t, "%")
	sign := 1.0
	if t != "" && (t[0] == '-' || t[0] == '+') {
		if t[0] == '-' {
			sign = -1
		}
		t = strings.TrimLeft(t[1:], " ")
	}
	whole, rest, ok := strings.Cut(t, " ")
	above, below, ok2 := strings.Cut(rest, "/")
	if !ok || !ok2 || len(above) > 5 || len(below) > 5 {
		return 0, false
	}
	var x [3]float64
	for i, d := range []string{whole, above, below} {
		if d == "" || strings.Trim(d, "0123456789") != "" {
			return 0, false
		}
		x[i], _ = strconv.ParseFloat(d, 64)
	}
	if x[2] == 0 {
		return 0, false
	}
	n := sign * (x[0] + x[1]/x[2])
	if pct {
		n /= 100
	}
	return n, true
}

// numberValue is NUMBERVALUE: of each separator its first character
// counts, an empty one and two alike are refused, spaces and line ends go
// wherever they stand, and each percent sign at the end divides by 100
// (one in front as well: "%5%" is 0.0005). A thousands separator after the
// decimal one is refused: NUMBERVALUE("1.2,3",".",",") is #VALUE!. Nothing
// left is 0.
func numberValue(text, dec, group string) Value {
	bad := errv(ErrValue)
	if dec == "" || group == "" {
		return bad
	}
	d, _ := utf8.DecodeRuneInString(dec)
	g, _ := utf8.DecodeRuneInString(group)
	if d == g {
		return bad
	}
	var b strings.Builder
	point := false
	for _, r := range text {
		switch r {
		case ' ', '\t', '\n', '\r': // before the separators: a space is none
		case d:
			if point {
				return bad
			}
			point = true
			b.WriteByte('.')
		case g:
			if point {
				return bad
			}
		default:
			if r == '.' || r == ',' {
				return bad
			}
			b.WriteRune(r)
		}
	}
	t := b.String()
	div := 1.0
	for strings.HasSuffix(t, "%") {
		t, div = t[:len(t)-1], div*100
	}
	minus := ""
	if t != "" && (t[0] == '-' || t[0] == '+') && strings.HasPrefix(t[1:], "%") {
		minus, t = t[:1], t[1:]
	}
	if strings.HasPrefix(t, "%") {
		t, div = t[1:], div*100
	}
	if t == "" && minus == "" {
		return num(0)
	}
	if t = minus + t; t != strings.TrimSpace(t) || strings.HasSuffix(t, "%") {
		return bad
	}
	// Its separators are given, so only a date or a time in the text hangs on
	// the language: NUMBERVALUE("1 1/2"), its space dropped, is 2 November or
	// 11 February.
	n, ok := textNumber(t)
	if _, date := parseDateTimeOf(t); date || !ok {
		var dependent bool
		if n, ok, dependent = readNumber(t); dependent {
			return languageDependent(text)
		}
	}
	if !ok {
		return bad
	}
	return num(n / div)
}
