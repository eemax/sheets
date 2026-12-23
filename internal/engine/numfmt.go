package engine

import (
	"math"
	"strconv"
	"strings"
	"unicode"
)

// Excel's number formats: sections for positive, negative, zero and text;
// 0 # ? placeholders, thousands separators, scaling commas, percent,
// exponents, fractions, literals, and date and time codes. The rules here
// are Excel's answers (testdata/excel/numfmt.txt), not its manual.

// FormatNumber shows a number as a cell with that format code does. Where
// TEXT gives #VALUE! (a date before 1900 or after 9999, no section for the
// number) a cell is filled with ########.
func FormatNumber(v float64, code string, date1904 bool) string {
	if code == "" {
		return GeneralText(v)
	}
	r := showNumber(v, code, date1904)
	if r.bad {
		return strings.Repeat("#", 8)
	}
	return r.text
}

// DateParts are parts of a date and time.
type DateParts struct{ Year, Month, Day, Hour, Minute, Second bool }

// DatePartsOf tells which parts of a date and time a cell with that format
// code writes of the number v: none for a code without any. A weekday alone
// is no day.
func DatePartsOf(v float64, code string) DateParts {
	var p DateParts
	f := formatOf(code)
	if f.bad {
		return p
	}
	sec, _, ok := f.section(v)
	if !ok || sec == nil || !sec.has("De") {
		return p
	}
	minutes := minuteCodes(sec.toks)
	for i, t := range sec.toks {
		if t.kind != 'D' && t.kind != 'e' {
			continue
		}
		switch t.ch {
		case 'y':
			p.Year = true
		case 'd':
			p.Day = p.Day || t.n <= 2
		case 'h':
			p.Hour = true
		case 's':
			p.Second = true
		case 'm':
			if t.kind == 'e' || minutes[i] {
				p.Minute = true
			} else {
				p.Month = true
			}
		}
	}
	return p
}

// maxShown is the longest text TEXT and FIXED give; above it, #VALUE!:
// LEN(TEXT(1,REPT("0",255))) is 255, with 256 it is #VALUE!.
const maxShown = 255

// maxDecimals is the most decimals a format may have: FIXED(1,127) is a
// number, FIXED(1,128) is #VALUE!.
const maxDecimals = 127

// textOfNumber is TEXT of a number: #VALUE! for a code Excel does not
// take, for a date outside the calendar and for a text over 255
// characters; unknown where Excel's language, or an odd code, decides.
func textOfNumber(v float64, code string, date1904 bool) Value {
	if why := FormatLanguage(code); why != "" {
		return unsupported(why)
	}
	return showNumber(v, code, date1904).value(code)
}

// textOfText is TEXT of text: the code's text section, or the text as it
// is where the code has none. The code must still be one Excel takes:
// TEXT("a","0;0;0;0") is #VALUE!.
func textOfText(s, code string) Value {
	f := formatOf(code)
	r := shown{bad: f.bad, why: f.why, text: s}
	if f.text != nil {
		var b strings.Builder
		for _, t := range f.text.toks {
			switch t.kind {
			case '@', 'G':
				b.WriteString(s)
			case '1':
				b.WriteString(t.lit)
			default:
				b.WriteString(t.literal())
			}
		}
		r.text = b.String()
	}
	return r.value(code)
}

// shown is a number written with a format code.
type shown struct {
	text string
	bad  bool   // Excel refuses the code, or the number in it
	why  string // set where what Excel writes is not known
}

func (r shown) value(code string) Value {
	switch {
	case r.why != "":
		return unsupported("its format " + strconv.Quote(code) + " " + r.why)
	case r.bad || len16(r.text) > maxShown:
		return errv(ErrValue)
	}
	return str(r.text)
}

// fmtTok is a piece of a format code.
//
//	0 a digit placeholder (ch: 0 # ?)    1 a digit 1-9, which stands for itself
//	. , % / : @                          themselves
//	E an exponent (ch: its + or -)       G General
//	D a date part (ch: y m d h s; n)     e an elapsed part, [h] (ch, n)
//	a AM/PM (n 5) or A/P (n 3)           l literal text (lit)
type fmtTok struct {
	kind byte
	ch   byte
	n    int
	lit  string
}

// literal is what a token writes where it is no code.
func (t fmtTok) literal() string {
	switch t.kind {
	case 'l', '1':
		return t.lit
	case '.', ',', '%', '/', ':':
		return string(t.kind)
	}
	return ""
}

type fmtSection struct {
	toks    []fmtTok
	hasCond bool
	op      string
	lim     float64
	enUS    bool // it carries [$-409]
	empty   bool // no code at all: writes nothing
	only    bool // nothing but [..] parts: writes General
}

func (s *fmtSection) has(kinds string) bool {
	for _, t := range s.toks {
		if strings.IndexByte(kinds, t.kind) >= 0 {
			return true
		}
	}
	return false
}

type format struct {
	secs []*fmtSection // the sections for numbers, up to three
	text *fmtSection   // the section for text, if any
	bad  bool
	why  string
}

// parseFormat reads a format code as Excel does, which refuses many that
// look harmless: a quote left open ("0""open"), \ _ or * at the end, a
// fifth section, digits beside date codes ("0 h") or a colon ("0:00"),
// @ outside the last section, number or date codes beside it ("@." too),
// e+ in lower case.
func parseFormat(code string) *format {
	f := &format{}
	cur := &fmtSection{}
	var all []*fmtSection
	brackets := false // the section has [..] parts
	end := func() {
		if len(cur.toks) == 0 {
			if brackets {
				// Nothing but [Red] or [>1] is General.
				cur.toks, cur.only = []fmtTok{{kind: 'G'}}, true
			} else {
				cur.empty = true
			}
		}
		all = append(all, cur)
		cur, brackets = &fmtSection{}, false
	}
	add := func(t fmtTok) { cur.toks = append(cur.toks, t) }
	rs := []rune(code)
	for i := 0; i < len(rs); i++ {
		ch := rs[i]
		switch {
		case ch == ';':
			end()
		case ch == '"':
			j := i + 1
			for j < len(rs) && rs[j] != '"' {
				j++
			}
			if j == len(rs) {
				f.bad = true
			}
			add(fmtTok{kind: 'l', lit: string(rs[i+1 : j])})
			i = j
		case ch == '\\' || ch == '_' || ch == '*':
			i++
			if i == len(rs) {
				f.bad = true
				break
			}
			switch ch {
			case '\\':
				add(fmtTok{kind: 'l', lit: string(rs[i])})
			case '_': // the width of a character: a space
				add(fmtTok{kind: 'l', lit: " "})
			default: // a fill: TEXT and a cell's text leave it out
				add(fmtTok{kind: 'l'})
			}
		case ch == '[':
			j := i + 1
			for j < len(rs) && rs[j] != ']' {
				j++
			}
			if j == len(rs) {
				f.bad = true
				i = j
				break
			}
			brackets = true
			f.bracket(cur, string(rs[i+1:j]), add)
			i = j
		case ch == '0' || ch == '#' || ch == '?':
			add(fmtTok{kind: '0', ch: byte(ch)})
		case ch >= '1' && ch <= '9':
			add(fmtTok{kind: '1', lit: string(ch)})
		case ch == '.' || ch == ',' || ch == '%' || ch == '/' || ch == ':' || ch == '@':
			add(fmtTok{kind: byte(ch)})
		case hasFold(rs[i:], "GENERAL"):
			add(fmtTok{kind: 'G'})
			i += len("GENERAL") - 1
		case hasFold(rs[i:], "AM/PM"):
			add(fmtTok{kind: 'a', n: 5, ch: byte(ch)})
			i += len("AM/PM") - 1
		case hasFold(rs[i:], "A/P"):
			add(fmtTok{kind: 'a', n: 3, ch: byte(ch)})
			i += len("A/P") - 1
		case strings.ContainsRune("yYmMdDhHsS", ch):
			j := i
			for j < len(rs) && rs[j]|0x20 == ch|0x20 {
				j++
			}
			add(fmtTok{kind: 'D', ch: byte(ch | 0x20), n: j - i})
			i = j - 1
		case (ch == 'E' || ch == 'e') && i+1 < len(rs) && (rs[i+1] == '+' || rs[i+1] == '-'):
			if ch == 'e' {
				f.bad = true // TEXT(12345,"0.00e+00") is #VALUE!
			}
			add(fmtTok{kind: 'E', ch: byte(rs[i+1])})
			i++
		case unicode.IsLetter(ch):
			if f.why == "" && ch|0x20 != 'x' {
				f.why = "holds " + string(ch) + ", not a format code of English (US) Excel"
			}
			add(fmtTok{kind: 'l', lit: string(ch)})
		default:
			add(fmtTok{kind: 'l', lit: string(ch)})
		}
	}
	end()
	f.sections(all)
	return f
}

// bracket reads what stands in [..]: a colour, a test, a currency or
// locale, or an elapsed time.
func (f *format) bracket(sec *fmtSection, inner string, add func(fmtTok)) {
	lo := strings.ToLower(inner)
	switch {
	case inner == "":
		f.bad = true
		return
	case inner[0] == '$':
		sym, tag, _ := strings.Cut(inner[1:], "-")
		add(fmtTok{kind: 'l', lit: sym})
		sec.enUS = sec.enUS || isEnUS(tag)
		return
	case strings.Trim(lo, lo[:1]) == "" && strings.Contains("hms", lo[:1]):
		add(fmtTok{kind: 'e', ch: lo[0], n: len(lo)})
		return
	}
	if op, lim, ok := sectionCondition("[" + inner + "]"); ok {
		sec.hasCond, sec.op, sec.lim = true, op, lim
		return
	}
	switch lo {
	case "black", "blue", "cyan", "green", "magenta", "red", "white", "yellow":
		return
	}
	if n, ok := strings.CutPrefix(lo, "color"); ok {
		k, err := strconv.Atoi(strings.TrimSpace(n))
		if err != nil || k < 1 || k > 56 {
			f.bad = true
		}
		return
	}
	if strings.IndexFunc(inner, unicode.IsLetter) < 0 {
		f.bad = true
	} else if f.why == "" {
		// Excel refuses it, unless its language has a colour of that name.
		f.why = "holds [" + inner + "], no colour or code of English (US) Excel"
	}
}

// sections tells the text section from those for numbers and checks what
// each holds. The text section is the fourth, or the last when it holds
// @: "0;@" has one section for numbers, so TEXT(-5,"0;@") is -5.
func (f *format) sections(all []*fmtSection) {
	if len(all) > 4 {
		f.bad = true
		all = all[:4]
	}
	last := all[len(all)-1]
	if len(all) == 4 || last.has("@") {
		f.text = last
		all = all[:len(all)-1]
		f.bad = f.bad || last.hasCond || last.has("01.%/EDea") || last.has("@") && last.has("G")
	}
	f.secs = all
	for i, s := range all {
		date := s.has("Dea")
		switch {
		case s.has("@"),
			i == 2 && s.hasCond,
			date && s.has("1%E"),
			s.has("0") && s.has("G"),
			!date && s.has("0") && s.has(":"),
			!date && s.has("E") && !s.exponentOK():
			f.bad = true
		}
		if e := index(s.toks, 'E'); !date && e >= 0 && s.exponentOK() && f.why == "" {
			n := 1
			for e+n < len(s.toks) && s.toks[e+n].kind == '0' {
				n++
			}
			if count(s.toks[e+n:], '0') > 0 {
				f.why = "has digits apart from the exponent's after it"
			}
		}
		if s.has("G") && (date || s.has("./E") || count(s.toks, 'G') > 1) && f.why == "" {
			f.why = "holds General beside other codes"
		}
		if date {
			f.checkDate(s)
		} else if s.has("/") {
			f.checkFraction(s)
		} else if point := index(s.toks, '.'); point >= 0 {
			n := 0
			for _, t := range s.toks[point:] {
				if t.kind == 'E' {
					break
				}
				if t.kind == '0' {
					n++
				}
			}
			f.bad = f.bad || n > maxDecimals
		}
	}
}

// exponentOK: one E, with digits before and right after it.
func (s *fmtSection) exponentOK() bool {
	e := index(s.toks, 'E')
	if e+1 >= len(s.toks) {
		return false
	}
	return count(s.toks, 'E') == 1 && count(s.toks[:e], '0') > 0 && s.toks[e+1].kind == '0'
}

func index(ts []fmtTok, kind byte) int {
	for i, t := range ts {
		if t.kind == kind {
			return i
		}
	}
	return -1
}

func count(ts []fmtTok, kind byte) int {
	n := 0
	for _, t := range ts {
		if t.kind == kind {
			n++
		}
	}
	return n
}

func hasFold(rs []rune, s string) bool {
	return len(rs) >= len(s) && strings.EqualFold(string(rs[:len(s)]), s)
}

// section picks the section for a number, and tells whether a negative
// number loses its minus there (the section's own text says it).
//
// Without tests the second section is for negative numbers, the third for
// zero. With a test in the first or the second, a section without one has
// the test its place implies (> 0, then < 0), and the last takes the rest;
// where nothing takes the number, #VALUE!: TEXT(2,"[>3]0;[<1]0.0"). One
// section alone that does not take it leaves General: TEXT(50,"[>100]0.0")
// is 50; but TEXT(50,"[>100]General") is #VALUE!.
//
// The minus goes where the test lets in negative numbers alone:
// TEXT(-5,"[<0]0;0.0") is 5, TEXT(-5,"[<10]0;0.0") is -5. In the second
// section taking the rest it goes by the first one's limit: when that is
// below 0, or is 0 with > or >=. TEXT(-5,"[>0]0;0.0") is 5.0, and so is
// TEXT(-2,"[<-3]0;0.0") 2.0, but TEXT(-50,"[>100]0.0;0") is -50.
func (f *format) section(v float64) (sec *fmtSection, bare, ok bool) {
	neg := v < 0
	n := len(f.secs)
	general := &fmtSection{toks: []fmtTok{{kind: 'G'}}}
	if n == 0 { // the text section alone: TEXT(-5,"@")
		return general, false, true
	}
	s := f.secs[0]
	if n == 1 {
		switch {
		case !s.hasCond:
			return s, false, true
		case cmpOp(s.op, cmpFloat(v, s.lim)):
			return s, negativeOnly(s.op, s.lim), true
		case len(s.toks) == 1 && s.toks[0].kind == 'G' && !s.only:
			return nil, false, false
		}
		return general, restBare(s.op, s.lim), true
	}
	s2 := f.secs[1]
	if !s.hasCond && !s2.hasCond {
		switch {
		case neg:
			return s2, true, true
		case n == 3 && v == 0:
			return f.secs[2], false, true
		}
		return s, false, true
	}
	op, lim := ">", 0.0
	if s.hasCond {
		op, lim = s.op, s.lim
	}
	if cmpOp(op, cmpFloat(v, lim)) {
		return s, negativeOnly(op, lim), true
	}
	if n == 2 && !s2.hasCond {
		return s2, restBare(op, lim), true
	}
	op, lim = "<", 0
	if s2.hasCond {
		op, lim = s2.op, s2.lim
	}
	if cmpOp(op, cmpFloat(v, lim)) {
		return s2, negativeOnly(op, lim), true
	}
	if n == 3 {
		return f.secs[2], false, true
	}
	return nil, false, false
}

func negativeOnly(op string, lim float64) bool {
	return op == "<" && lim <= 0 || (op == "<=" || op == "=") && lim < 0
}

func restBare(op string, lim float64) bool {
	return op != "=" && lim < 0 || lim == 0 && (op == ">" || op == ">=")
}

func showNumber(v float64, code string, date1904 bool) shown {
	f := formatOf(code)
	if f.bad {
		return shown{bad: true, why: f.why}
	}
	sec, bare, ok := f.section(v)
	if !ok {
		return shown{bad: true, why: f.why}
	}
	r := shown{why: f.why}
	if sec.has("Dea") {
		d := showDate(v, sec, date1904)
		if r.why != "" {
			d.why = r.why
		}
		return d
	}
	zero := false // the digits written are all 0: no minus
	switch {
	case sec.empty:
	case sec.has("/"):
		r.text, zero = showFraction(math.Abs(v), sec.toks)
	case sec.has("0."):
		r.text, zero = showDigits(math.Abs(v), sec.toks)
	default:
		var b strings.Builder
		for _, t := range sec.toks {
			if t.kind == 'G' {
				b.WriteString(GeneralText(math.Abs(v)))
			} else {
				b.WriteString(t.literal())
			}
		}
		r.text = b.String()
	}
	if v < 0 && !bare && !zero {
		// In front of everything, text too: TEXT(-5,"$0") is -$5, and
		// TEXT(-5,"") is a minus alone.
		r.text = "-" + r.text
	}
	return r
}

// ---- numbers as Excel writes them ----

// decimal is a number above 0 in the 15 digits Excel shows: 0.d1d2… times
// 10^exp. No digits is 0.
type decimal struct {
	digits string
	exp    int
}

func decimalOf(v float64) decimal {
	v = math.Abs(v)
	if v == 0 || math.IsInf(v, 0) || math.IsNaN(v) {
		return decimal{}
	}
	s := strconv.FormatFloat(v, 'e', 14, 64)
	mant, e, _ := strings.Cut(s, "e")
	exp, _ := strconv.Atoi(e)
	return decimal{strings.TrimRight(strings.Replace(mant, ".", "", 1), "0"), exp + 1}
}

// round gives the digits before the point (without leading zeros) and
// the given number of digits after it, rounding halves away from zero on
// the decimal digits: TEXT(1.005,"0.00") is 1.01. Fewer than 0 decimals
// round to tens, hundreds, …
func (d decimal) round(decimals int) (whole, frac string) {
	keep := d.exp + decimals
	digits := d.digits
	if keep < 0 {
		digits = ""
	} else if keep < len(digits) {
		up := digits[keep] >= '5'
		b := []byte(digits[:keep])
		if up {
			i := keep - 1
			for ; i >= 0 && b[i] == '9'; i-- {
				b[i] = '0'
			}
			if i >= 0 {
				b[i]++
			} else {
				b = append([]byte{'1'}, b...)
				keep++
			}
		}
		digits = string(b)
	}
	if strings.Trim(digits, "0") == "" {
		return "", strings.Repeat("0", max(decimals, 0))
	}
	digits += strings.Repeat("0", max(keep-len(digits), 0)+max(-decimals, 0))
	if decimals <= 0 {
		return digits, ""
	}
	if len(digits) <= decimals {
		return "", strings.Repeat("0", decimals-len(digits)) + digits
	}
	return digits[:len(digits)-decimals], digits[len(digits)-decimals:]
}

// GeneralText writes a number as General shows it, in a cell and in TEXT:
// in 11 characters, the point counted and the minus not. TEXT(1/3,"General")
// is 0.333333333 and TEXT(123456789012,"General") 1.23457E+11. Below
// 0.0001 a number stays written out only if it fits exactly:
// TEXT(0.000012345,"General") is 0.000012345, TEXT(0.00001234567,"General")
// is 1.23457E-05. (Joined to text it is another matter: NumberText.)
func GeneralText(v float64) string {
	const width = 11
	d := decimalOf(v)
	if d.digits == "" {
		return "0"
	}
	sign := ""
	if v < 0 {
		sign = "-"
	}
	decimals := width - 2 // after "0."
	if d.exp > 0 {
		decimals = max(width-d.exp-1, 0)
	}
	if d.exp > -4 && d.exp <= width || d.exp <= -4 && len(d.digits)-d.exp <= decimals {
		whole, frac := d.round(decimals)
		if len(whole) <= width {
			if whole == "" {
				whole = "0"
			}
			if frac = strings.TrimRight(frac, "0"); frac != "" {
				whole += "." + frac
			}
			return sign + whole
		}
	}
	for exp := d.exp - 1; ; exp++ {
		e := exponentText(exp)
		whole, frac := decimal{d.digits, d.exp - exp}.round(width - 2 - len(e))
		if len(whole) > 1 {
			continue // 9.999999E+20 rounds to 1E+21
		}
		if frac = strings.TrimRight(frac, "0"); frac != "" {
			whole += "." + frac
		}
		return sign + whole + e
	}
}

func exponentText(exp int) string {
	sign := "+"
	if exp < 0 {
		sign, exp = "-", -exp
	}
	if exp < 10 {
		sign += "0"
	}
	return "E" + sign + strconv.Itoa(exp)
}

// showDigits writes a number (not negative) with digit placeholders.
func showDigits(v float64, ts []fmtTok) (text string, zero bool) {
	mant, tail := ts, []fmtTok(nil)
	exp := index(ts, 'E')
	if exp >= 0 {
		mant, tail = ts[:exp], ts[exp:]
	}
	mant, scale, group := commas(mant)
	// The first point is the point; any other stands for itself, and the
	// digits go on after it: TEXT(1234.56,"0.0.0") is 1234.5.6.
	whole, frac, point := mant, []fmtTok(nil), index(mant, '.')
	if point >= 0 {
		whole, frac = mant[:point:point], mant[point+1:]
	}
	bare := count(whole, '0') == 0
	if bare {
		// TEXT(12.5,".0") is 12.5.
		whole = append(whole[:len(whole):len(whole)], fmtTok{kind: '0', ch: '#'}) // a copy: the format is kept
	}
	places, decimals := count(whole, '0'), count(frac, '0')
	d := decimalOf(v)
	expVal := 0
	var ip, fp string
	if exp < 0 {
		d.exp += 2*count(ts, '%') - 3*scale
		ip, fp = d.round(decimals)
	} else {
		if bare {
			places = 0 // TEXT(1.5,".0E+0") is .2E+1
		}
		// Neither % nor a comma scales here. The exponent is a multiple of
		// the digits before the point, and goes up when rounding fills
		// them: TEXT(999.96,"##0.0E+0") is 1.0E+3.
		if d.digits != "" {
			if places == 0 {
				expVal = d.exp
			} else {
				e := d.exp - 1
				expVal = e - (e%places+places)%places
			}
		}
		for {
			ip, fp = decimal{d.digits, d.exp - expVal}.round(decimals)
			if len(ip) <= places {
				break
			}
			expVal += max(places, 1)
		}
		if d.digits == "" {
			// TEXT(0,"##0.0E+0") is 000.0E+0.
			ip = strings.Repeat("0", places)
		}
	}
	var b strings.Builder
	fillWhole(&b, whole, ip, group)
	if point >= 0 {
		b.WriteByte('.')
		last := len(strings.TrimRight(fp, "0"))
		k := 0
		for _, t := range frac {
			if t.kind != '0' {
				b.WriteString(t.literal())
				continue
			}
			switch {
			case k < last || t.ch == '0':
				b.WriteByte(fp[k])
			case t.ch == '?':
				b.WriteByte(' ')
			}
			k++
		}
	}
	if exp >= 0 {
		b.WriteByte('E')
		if expVal < 0 {
			b.WriteByte('-')
		} else if tail[0].ch == '+' {
			b.WriteByte('+')
		}
		n := 1
		for n < len(tail) && tail[n].kind == '0' {
			n++
		}
		fillWhole(&b, tail[1:n], strconv.Itoa(max(expVal, -expVal)), false)
		for _, t := range tail[n:] {
			if t.kind != ',' {
				b.WriteString(t.literal())
			}
		}
	}
	return b.String(), exp < 0 && strings.Trim(ip+fp, "0") == ""
}

// commas takes the commas that are codes out of a number's section. One
// right after a digit placeholder or the point groups thousands when a
// placeholder follows it before the point; divides by 1,000 when none
// follows in its part (0.0,, shows millions: TEXT(1234567,"0.0,,") is
// 1.2); and does nothing between others. After anything else a comma
// stands for itself: TEXT(1234567,",0") is ,1234567.
func commas(ts []fmtTok) (out []fmtTok, scale int, group bool) {
	point := index(ts, '.')
	if point < 0 {
		point = len(ts)
	}
	code, plain := false, false // the token before is a code, a comma as it is
	for i, t := range ts {
		if t.kind != ',' {
			code, plain = t.kind == '0' || t.kind == '.', false
			out = append(out, t)
			continue
		}
		if !code {
			if !plain { // of several in a row one is written: ",,0"
				out = append(out, fmtTok{kind: 'l', lit: ","})
			}
			plain = true
			continue
		}
		part := ts[i:]
		if i < point {
			part = ts[i:point]
		}
		next := 0
		for next < len(part) && part[next].kind == ',' {
			next++
		}
		switch {
		case count(part, '0') == 0:
			scale++
		case i < point && next < len(part) && part[next].kind == '0':
			group = true
		}
	}
	return out, scale, group
}

// fillWhole writes digits into placeholders from the right; the first
// placeholder takes all that are left over. Without a digit 0 writes 0,
// ? a space and # nothing, and so does the comma of the thousands beside
// it: TEXT(5,"?,???") is five characters wide.
func fillWhole(b *strings.Builder, ts []fmtTok, digits string, group bool) {
	slots, slot := count(ts, '0'), 0
	for _, t := range ts {
		if t.kind != '0' {
			b.WriteString(t.literal())
			continue
		}
		place := slots - 1 - slot // of the slot's last digit, from the right
		slot++
		var d string
		if have := len(digits) - place; have > 0 {
			d = digits[have-1 : have]
			if slot == 1 {
				d = digits[:have]
			}
		}
		if d == "" {
			switch t.ch {
			case '0':
				d = "0"
			case '?':
				d = " "
			}
		}
		for i := 0; i < len(d); i++ {
			b.WriteByte(d[i])
			if p := place + len(d) - 1 - i; group && p > 0 && p%3 == 0 {
				if d[i] == ' ' {
					b.WriteByte(' ')
				} else {
					b.WriteByte(',')
				}
			}
		}
	}
}

// ---- fractions ----

// fractionParts is a section around its slash: the whole number, what
// stands between, the numerator, the denominator and the rest.
type fractionParts struct {
	whole, sep, num, gap1, gap2, den, rest []fmtTok
	fixed                                  int // a denominator given as a number
}

func splitFraction(ts []fmtTok) (p fractionParts, ok bool) {
	s := index(ts, '/')
	if s < 0 || count(ts, '/') != 1 {
		return p, false
	}
	i := s
	for i > 0 && ts[i-1].kind == 'l' {
		i--
	}
	j := i
	for j > 0 && ts[j-1].kind == '0' {
		j--
	}
	p.num, p.gap1 = ts[j:i], ts[i:s]
	k := j
	for k > 0 && ts[k-1].kind != '0' {
		k--
	}
	if k > 0 {
		p.whole, p.sep = ts[:k], ts[k:j]
	} else {
		p.sep = ts[:j] // no whole number: text in front
	}
	i = s + 1
	for i < len(ts) && ts[i].kind == 'l' {
		i++
	}
	p.gap2 = ts[s+1 : i]
	j = i
	if j < len(ts) && ts[j].kind == '1' {
		for j < len(ts) && (ts[j].kind == '1' || ts[j].kind == '0' && ts[j].ch == '0') && j-i < 9 {
			d := 0
			if ts[j].kind == '1' {
				d = int(ts[j].lit[0] - '0')
			}
			p.fixed = p.fixed*10 + d
			j++
		}
	} else {
		for j < len(ts) && ts[j].kind == '0' {
			j++
		}
	}
	p.den, p.rest = ts[i:j], ts[j:]
	return p, len(p.num) > 0 && len(p.den) > 0
}

func (f *format) checkFraction(s *fmtSection) {
	p, ok := splitFraction(s.toks)
	if !ok || s.has(".EG") || p.fixed > 0 && len(p.rest) > 0 && p.rest[0].kind == '0' {
		f.bad = true // "/", "0/", "# ?/?/?", "0.0 ?/?", "# ?/16?"
		return
	}
	kinds := ""
	for _, t := range p.den {
		if t.kind == '0' {
			kinds += string(t.ch)
		}
	}
	odd := count(p.rest, '0') > 0 || count(p.rest, '1') > 0 || count(p.rest, ',') > 0 ||
		count(p.sep, ',') > 0 || count(p.gap1, 'l') > 1 || count(p.gap2, 'l') > 1 ||
		p.fixed == 0 && (len(p.den) > 6 || strings.Contains(kinds, "#") && strings.Contains(kinds, "?"))
	if odd && f.why == "" {
		f.why = "is a fraction written in a way sheets does not know"
	}
}

// showFraction writes a number (not negative) as a fraction. A given
// denominator is kept as it is (TEXT(1.25,"# ??/16") is 1  4/16);
// placeholders ask for the last convergent of the continued fraction
// whose denominator has no more digits than they are, which is not always
// the nearest fraction: TEXT(0.056,"# ?/?") is 0, not 1/9.
func showFraction(v float64, ts []fmtTok) (text string, zero bool) {
	p, _ := splitFraction(ts)
	d := decimalOf(v)
	d.exp += 2 * count(ts, '%')
	digits := len(d.digits)
	ip, fp := d.round(max(digits-d.exp, 0))
	part, _ := strconv.ParseFloat("0."+fp+"0", 64)
	n, den := 0.0, float64(p.fixed)
	if p.fixed > 0 {
		n = math.Floor(roundSig(part*den, 15) + 0.5)
	} else {
		n, den = convergent(part, math.Pow(10, float64(len(p.den)))-1)
	}
	if n == den {
		one := decimalOf(1)
		if ip != "" {
			w, _ := strconv.ParseFloat(ip, 64)
			one = decimalOf(w + 1)
		}
		ip, _ = one.round(0)
		n = 0
	}
	var b strings.Builder
	numZero := false // the numerator is written even when it is 0
	for _, t := range p.num {
		numZero = numZero || t.ch == '0'
	}
	literals := func(ts []fmtTok) {
		for _, t := range ts {
			b.WriteString(t.literal())
		}
	}
	fraction := func() {
		fillWhole(&b, p.num, strconv.FormatFloat(n, 'f', 0, 64), false)
		literals(p.gap1)
		b.WriteByte('/')
		literals(p.gap2)
		s := strconv.FormatFloat(den, 'f', 0, 64)
		if p.fixed == 0 {
			// 0 fills up in front, ? behind: "01/04", "1/4 ".
			zeros, spaces := 0, 0
			for _, t := range p.den {
				if t.ch == '0' || zeros > 0 {
					zeros++
				}
				if t.ch == '?' {
					spaces++
				}
			}
			s = strings.Repeat("0", max(zeros-len(s), 0)) + s
			if zeros == 0 {
				s += strings.Repeat(" ", max(spaces-len(s), 0))
			}
		}
		b.WriteString(s)
	}
	if len(p.whole) == 0 {
		// No place for a whole number: TEXT(2.5,"?/?") is 5/2.
		w, _ := strconv.ParseFloat("0"+ip, 64)
		n += w * den
		literals(p.sep)
		fraction()
		literals(p.rest)
		return b.String(), n == 0
	}
	whole, group := p.whole, false
	whole, _, group = commas(whole)
	switch {
	case n == 0 && !numZero:
		// The whole number alone, 0 too. Any ? keeps the width of what is
		// left out: TEXT(3,"# ?/?") is "3    ", TEXT(3,"# #/#") is "3".
		if ip == "" {
			ip = "0"
		}
		fillWhole(&b, whole, ip, group)
		width, keep := 1, false
		for _, ts := range [][]fmtTok{p.sep, p.num, p.gap1, p.gap2, p.den} {
			for _, t := range ts {
				keep = keep || t.kind == '0' && t.ch == '?'
				if t.kind == '0' {
					width++
				} else {
					width += len16(t.literal())
				}
			}
		}
		if keep {
			b.WriteString(strings.Repeat(" ", width))
		}
	default:
		bare := count(whole, '0') == countCh(whole, '#')
		if ip == "" && n == 0 && !bare {
			ip = "0" // TEXT(0,"? 0/0") is 0 0/1
		}
		fillWhole(&b, whole, ip, group)
		if ip == "" && bare {
			// No digit in front of it: what stands between leaves its width
			// before a ? (TEXT(0.5,"#"" and ""?/?") starts with five
			// spaces), else nothing: TEXT(0.5,"# #/#") is 1/2.
			if p.num[0].ch == '?' {
				for _, t := range p.sep {
					b.WriteString(strings.Repeat(" ", len16(t.literal())))
				}
			}
		} else {
			literals(p.sep)
		}
		fraction()
	}
	literals(p.rest)
	return b.String(), false
}

func countCh(ts []fmtTok, ch byte) int {
	n := 0
	for _, t := range ts {
		if t.kind == '0' && t.ch == ch {
			n++
		}
	}
	return n
}

// convergent is the last convergent of x (from 0 to 1) whose denominator
// is not above most.
func convergent(x, most float64) (n, d float64) {
	n0, d0, n, d := 1.0, 0.0, 0.0, 1.0
	for x > 0 {
		x = 1 / x
		a := math.Floor(x)
		if r := math.Round(x); math.Abs(x-r) < 1e-9*x {
			a = r // 1/7 in 15 digits is 1/6.99999999999999
		}
		n1, d1 := a*n+n0, a*d+d0
		if d1 > most {
			break
		}
		n0, d0, n, d = n, d, n1, d1
		if x -= a; x < 1e-9*a {
			break
		}
	}
	return n, d
}

// ---- dates and times ----

// checkDate checks a section with date or time codes.
func (f *format) checkDate(s *fmtSection) {
	elapsed, fractions := count(s.toks, 'e'), 0
	odd := ""
	for i := 0; i < len(s.toks); i++ {
		if s.toks[i].kind != '0' {
			continue
		}
		// Zeros after a point are parts of a second, three at most; any
		// other placeholder is refused: "0 h", "yyyy #", "ss.0000".
		j := i
		for j < len(s.toks) && s.toks[j].kind == '0' && s.toks[j].ch == '0' {
			j++
		}
		if i == 0 || s.toks[i-1].kind != '.' || j == i || j-i > 3 || j < len(s.toks) && s.toks[j].kind == '0' {
			f.bad = true
			return
		}
		fractions++
		i = j - 1
	}
	if elapsed > 1 || elapsed == 1 && s.has("a") {
		f.bad = true // "[h]:[mm]", "[h] AM/PM"
		return
	}
	if fractions > 1 {
		odd = "has two parts of a second"
	}
	if elapsed == 1 {
		// Excel's own answers go astray where an elapsed part stands beside
		// a part above it or before it: TEXT(1.51234,"[m] ss h") ends in
		// 1120. Known are those it leads, with smaller parts after it.
		first := true
		unit := byte(0)
		for _, t := range s.toks {
			switch t.kind {
			case 'e':
				if !first {
					odd = "has an elapsed time after another part"
				}
				unit = t.ch
			case 'D':
				ok := unit == 'h' && t.ch != 'h' || unit == 'm' && t.ch == 's'
				if !first && !ok {
					odd = "has an elapsed time beside a larger part"
				}
			}
			if t.kind == 'e' || t.kind == 'D' {
				first = false
			}
		}
	}
	if odd != "" && f.why == "" {
		f.why = odd
	}
}

// lastSerial is the serial after 9999-12-31, the first a date cannot have.
const lastSerial = 2958466

// showDate writes a serial with date and time codes. A negative one, or
// one that rounds past 9999-12-31, is refused, unless the code is a lone
// elapsed time: TEXT(-1,"[h]") is -24, TEXT(-0.5,"[h]:mm") is #VALUE!.
func showDate(v float64, sec *fmtSection, date1904 bool) shown {
	ts := sec.toks
	if count(ts, 'e') == 1 && count(ts, 'D') == 0 && index(ts, '0') < 0 {
		return showElapsed(v, ts)
	}
	// The 1904 system moves the calendar, not elapsed time.
	shift := 0.0
	if date1904 {
		shift = epoch1904
	}
	if v < 0 {
		r := shown{bad: true}
		if date1904 {
			r.why = "shows a negative date, which the 1904 date system writes in its own way"
		}
		return r
	}
	// Excel rounds to the second, or to the shown part of one, by adding
	// half of it and cutting; then it takes the hours, the minutes and the
	// seconds one from the other. So 2.5 seconds are 2 and 3.5 are 4:
	// the steps are binary, and are kept as Excel's.
	parts := 0
	if i := index(ts, '0'); i >= 0 {
		for i < len(ts) && ts[i].kind == '0' {
			parts++
			i++
		}
	}
	unit := math.Pow(10, float64(parts))
	t := v + shift + 0.5/86400/unit
	if t >= lastSerial {
		return shown{bad: true}
	}
	days := math.Floor(t)
	// float64() keeps a processor that multiplies and subtracts in one step
	// from doing so: Excel rounds between them.
	x := float64((t - days) * 24)
	h := math.Floor(x)
	x = float64((x - h) * 60)
	mi := math.Floor(x)
	ticks := math.Floor(float64((x-mi)*60) * unit)
	s := math.Floor(ticks / unit)
	ticks -= s * unit
	y, mo, d := civilDate(days)
	hours := (days-shift)*24 + h
	elapsed := map[byte]float64{'h': hours, 'm': hours*60 + mi, 's': (hours*60+mi)*60 + s}

	minutes := minuteCodes(ts)
	ampm := count(ts, 'a') > 0
	var b strings.Builder
	pad := func(x float64, n int) {
		s := strconv.FormatFloat(x, 'f', 0, 64)
		b.WriteString(strings.Repeat("0", max(n-len(s), 0)) + s)
	}
	for i := 0; i < len(ts); i++ {
		switch tk := ts[i]; tk.kind {
		case 'e':
			pad(elapsed[tk.ch], tk.n)
		case 'a':
			// With [$-409] A/P is written AM or PM as well.
			name := "AM"
			if h >= 12 {
				name = "PM"
			}
			if tk.n == 3 && !sec.enUS {
				name = name[:1]
				if tk.ch == 'a' {
					name = strings.ToLower(name)
				}
			}
			b.WriteString(name)
		case '0':
			pad(ticks, parts)
			for i+1 < len(ts) && ts[i+1].kind == '0' {
				i++
			}
		case 'D':
			two := min(tk.n, 2)
			switch {
			case tk.ch == 'y' && tk.n <= 2:
				pad(float64(y%100), 2)
			case tk.ch == 'y':
				pad(float64(y), 4)
			case minutes[i]:
				pad(mi, two)
			case tk.ch == 'm' && tk.n == 3:
				b.WriteString(monthTitles[mo-1][:3])
			case tk.ch == 'm' && tk.n == 5:
				b.WriteString(monthTitles[mo-1][:1])
			case tk.ch == 'm' && tk.n > 3:
				b.WriteString(monthTitles[mo-1])
			case tk.ch == 'm':
				pad(float64(mo), two)
			case tk.ch == 'd' && tk.n == 3:
				b.WriteString(dayNames[weekdayOf(days)][:3])
			case tk.ch == 'd' && tk.n > 3:
				b.WriteString(dayNames[weekdayOf(days)])
			case tk.ch == 'd':
				pad(float64(d), two)
			case tk.ch == 'h' && ampm:
				pad(math.Mod(h+11, 12)+1, two)
			case tk.ch == 'h':
				pad(h, two)
			default:
				pad(s, two)
			}
		default:
			b.WriteString(tk.literal())
		}
	}
	return shown{text: b.String()}
}

// minuteCodes tells which m and mm are minutes: the first after an h, or
// after an s that has had none yet, whatever stands between; and one with
// an s, or parts of a second, right after it. All others are months:
// TEXT(45322.52,"hh dd mm") is 12 31 28, "hh:mm mm/dd" 12:28 01/31.
func minuteCodes(ts []fmtTok) map[int]bool {
	out := map[int]bool{}
	due, had := false, false // an h or s waits for its minutes; they were written
	prev := -1               // the part before
	for i, t := range ts {
		switch {
		case t.kind == '0' && ts[i-1].kind == '.': // parts of a second
			t.ch = 's'
		case t.kind != 'D' && t.kind != 'e':
			continue
		}
		switch {
		case t.ch == 'h':
			due, had = true, false
		case t.ch == 's':
			if prev >= 0 && ts[prev].kind == 'D' && ts[prev].ch == 'm' && ts[prev].n <= 2 && !out[prev] {
				out[prev], had = true, true
			}
			due = !had
		case t.ch == 'm' && t.kind == 'e':
			due, had = false, true
		case t.ch == 'm' && t.n <= 2 && due:
			out[i], due, had = true, false, true
		}
		prev = i
	}
	return out
}

// showElapsed writes a lone [h], [m] or [s]: any number has one, rounded
// to the second first.
func showElapsed(v float64, ts []fmtTok) shown {
	var r shown
	e := ts[index(ts, 'e')]
	per := map[byte]float64{'h': 24, 'm': 1440, 's': 86400}[e.ch]
	n := math.Floor(float64((math.Abs(v) + 0.5/86400) * per))
	if secs := float64(math.Abs(v) * 86400); secs < 1e12 {
		if part := secs - math.Floor(secs); e.ch == 's' && math.Abs(part-0.5) < 1e-4 {
			r.why = "rounds half a second"
		}
	}
	var b strings.Builder
	if v < 0 {
		if n == 0 {
			r.why = "shows a negative time that rounds to 0"
		}
		b.WriteByte('-')
	}
	for _, t := range ts {
		if t.kind == 'e' {
			s := strconv.FormatFloat(n, 'f', 0, 64)
			b.WriteString(strings.Repeat("0", max(t.n-len(s), 0)) + s)
		} else {
			b.WriteString(t.literal())
		}
	}
	r.text = b.String()
	return r
}

// FormatLanguage tells why a format code's output depends on the
// language Excel is set to, or "" when it does not (the language rule):
// month and day names (mmm and longer, ddd and longer) and AM/PM or A/P
// are written in Excel's language, unless the section carries the en-US
// locale tag [$-409]; another locale tag sets another language, which
// shows in dates only ([$€-407]#,##0.00 is €1,234.50, as Excel's own
// settings say, not the tag's); and a letter en-US Excel does not know as
// a code (ÅÅÅÅ, JJJJ) is a code of another language's Excel. Thousands and decimal separators are taken as
// en-US. The text section (the fourth) shows text, and is not looked at.
func FormatLanguage(code string) string {
	secs := splitSections(code)
	if len(secs) > 3 {
		secs = secs[:3]
	}
	for _, sec := range secs {
		if why := sectionLanguage(sec); why != "" {
			return "its format " + strconv.Quote(code) + " " + why
		}
	}
	return ""
}

func sectionLanguage(sec string) string {
	enUS, foreign, dates := false, "", false
	names := ""
	rs := []rune(sec)
	upper := []rune(strings.ToUpper(sec))
	if len(upper) != len(rs) {
		upper = rs // a letter whose upper case is longer: compare as written
	}
	has := func(i int, s string) bool {
		return i+len(s) <= len(upper) && string(upper[i:i+len(s)]) == s
	}
	for i := 0; i < len(rs); i++ {
		ch := rs[i]
		switch {
		case ch == '"':
			for i++; i < len(rs) && rs[i] != '"'; i++ {
			}
		case ch == '\\' || ch == '_' || ch == '*':
			i++ // the next character is a literal, a space's width, or a fill
		case ch == '[':
			j := i + 1
			for j < len(rs) && rs[j] != ']' {
				j++
			}
			inner := string(rs[i+1 : min(j, len(rs))])
			if strings.HasPrefix(inner, "$") {
				if _, tag, ok := strings.Cut(inner, "-"); ok {
					if isEnUS(tag) {
						enUS = true
					} else if foreign == "" || !latinDigits(tag) {
						foreign = inner
					}
				}
			} else if inner != "" && strings.Trim(strings.ToLower(inner), "hms") == "" {
				dates = true
			}
			i = j
		case has(i, "GENERAL"):
			i += len("GENERAL") - 1
		case has(i, "AM/PM"):
			if names == "" {
				names = "AM/PM"
			}
			dates = true
			i += len("AM/PM") - 1
		case has(i, "A/P"):
			if names == "" {
				names = "A/P"
			}
			dates = true
			i += len("A/P") - 1
		case ch == 'm' || ch == 'M' || ch == 'd' || ch == 'D':
			j := i
			for j < len(rs) && rs[j]|0x20 == ch|0x20 {
				j++
			}
			if j-i >= 3 && names == "" {
				if ch|0x20 == 'm' {
					names = "month names"
				} else {
					names = "day names"
				}
			}
			dates = true
			i = j - 1
		case strings.ContainsRune("yYhHsS", ch):
			dates = true
		case (ch == 'e' || ch == 'E') && i+1 < len(rs) && (rs[i+1] == '+' || rs[i+1] == '-'):
			i++ // an exponent
		case unicode.IsLetter(ch):
			j := i
			for j < len(rs) && unicode.IsLetter(rs[j]) {
				j++
			}
			if j == i+1 && ch|0x20 == 'x' {
				continue // "0.0x", as finance writes multiples: no language's code
			}
			return "holds " + string(rs[i:j]) + ", not a format code of English (US) Excel: a code of another language's Excel"
		}
	}
	if foreign != "" {
		if _, tag, _ := strings.Cut(foreign, "-"); dates || !latinDigits(tag) {
			return "has the locale tag [" + foreign + "], which sets a language other than English (US)"
		}
	}
	if names != "" && !enUS {
		return "writes " + names + ", which are in the language Excel is set to"
	}
	return ""
}

// isEnUS tells whether a locale tag's language part names English (US):
// 409 (as hexadecimal, with no calendar or numeral bits) or en-US.
func isEnUS(tag string) bool {
	if strings.EqualFold(tag, "en-US") {
		return true
	}
	n, err := strconv.ParseUint(tag, 16, 32)
	return err == nil && n == 0x409
}

// latinDigits tells whether a locale tag is one a number is written the
// same under as without it: a plain language (no calendar, no numerals of
// its own: [$-2000401] writes Arabic ones) known to use the digits 0-9.
func latinDigits(tag string) bool {
	switch strings.ToLower(tag) {
	case "x-euro", "x-euro1", "x-euro2", "en-us":
		return true
	}
	n, err := strconv.ParseUint(tag, 16, 32)
	if err != nil || n > 0xFFFF {
		return false
	}
	// The low ten bits are the language. 2 alone is the euro's own tag.
	switch n & 0x3FF {
	case 0x02, 0x04, 0x05, 0x06, 0x07, 0x08, 0x09, 0x0A, 0x0B, 0x0C, 0x0D, 0x0E, 0x0F,
		0x10, 0x11, 0x12, 0x13, 0x14, 0x15, 0x16, 0x18, 0x19, 0x1A, 0x1B, 0x1D, 0x1F,
		0x22, 0x24, 0x25, 0x26, 0x27, 0x39:
		return true
	}
	return false
}

func splitSections(code string) []string {
	var out []string
	var b strings.Builder
	inQ := false
	for i := 0; i < len(code); i++ {
		ch := code[i]
		switch {
		case ch == '"':
			inQ = !inQ
		case (ch == '\\' || ch == '_' || ch == '*') && !inQ && i+1 < len(code):
			// The next character is one to show, to leave the width of or
			// to fill with: 0_;;0 has two sections.
			b.WriteByte(ch)
			i++
			ch = code[i]
		case ch == ';' && !inQ:
			out = append(out, b.String())
			b.Reset()
			continue
		}
		b.WriteByte(ch)
	}
	return append(out, b.String())
}

// sectionCondition reads a section's leading [<3] test.
func sectionCondition(sec string) (string, float64, bool) {
	if !strings.HasPrefix(sec, "[") {
		return "", 0, false
	}
	i := strings.IndexByte(sec, ']')
	if i < 0 {
		return "", 0, false
	}
	inner := sec[1:i]
	for _, op := range []string{"<=", ">=", "<>", "<", ">", "="} {
		if strings.HasPrefix(inner, op) {
			n, err := strconv.ParseFloat(strings.TrimSpace(inner[len(op):]), 64)
			if err != nil {
				return "", 0, false
			}
			return op, n, true
		}
	}
	return "", 0, false
}

var dayNames = []string{"Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"}
var monthTitles = []string{"January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"}

// weekday gives 0 for Sunday .. 6 for Saturday. Excel counts serial 1 as
// a Sunday and every serial on from it, the phantom 29 February included.
func weekdayOf(serial float64) int {
	n := int(math.Floor(serial))
	return ((n-1)%7 + 7) % 7
}
