package engine

import (
	stdslices "slices"
	"strconv"
	"strings"
	"unicode"
)

// REGEXTEST, REGEXEXTRACT and REGEXREPLACE. Excel's patterns are those of PCRE2,
// with Unicode's letters and digits. Here is the part of them that real patterns
// are made of, read and matched as PCRE2 does it: the first way that fits, not
// the longest. What is beyond it (looking around, back references, possessive
// repeats) is unknown, never taken for something else; what PCRE2 refuses is
// #VALUE!.

// ---- the pattern ----

type rxOp uint8

const (
	rxSet   rxOp = iota // one character of a set
	rxSplit             // go on at a, and should that fail at b
	rxJump
	rxSave // note where a group starts or ends
	rxLineStart
	rxTextStart
	rxLineEnd
	rxTextEnd     // the end, or before a newline that ends the text
	rxVeryEnd     // the end
	rxBoundary    // between a word and what is not
	rxNotBoundary // anywhere else
	rxDone
)

type rxInst struct {
	op   rxOp
	a, b int
	set  *rxChars
}

// rxChars is a set of characters.
type rxChars struct {
	not    bool
	fold   bool // its letters count in both cases
	ranges [][2]rune
	sets   []rxClass
}

type rxClass struct {
	not bool
	// kind names a category or a script it is, for beside.
	kind string
	in   func(r rune) (yes, sure bool)
}

func (s *rxChars) has(r rune) (yes, sure bool) {
	in := func(r rune) bool {
		for _, x := range s.ranges {
			if r >= x[0] && r <= x[1] {
				return true
			}
		}
		return false
	}
	yes, sure = in(r), true
	if s.fold && !yes {
		for f := unicode.SimpleFold(r); f != r && !yes; f = unicode.SimpleFold(f) {
			yes = in(f)
		}
	}
	for _, c := range s.sets {
		if yes {
			break
		}
		x, ok := c.in(r)
		if ok {
			yes = x != c.not
		}
		sure = sure && ok
	}
	return yes != s.not, sure || yes
}

// saysNo tells whether one of its classes is a category or script said no to.
func (s *rxChars) saysNo(i int) bool {
	if i >= len(s.sets) || s.sets[i].kind == "" {
		return false
	}
	return s.sets[i].not || s.not && len(s.sets) == 1 && len(s.ranges) == 0
}

func sureOf(in func(r rune) bool) func(r rune) (bool, bool) {
	return func(r rune) (bool, bool) { return in(r), true }
}

func ofTables(ts ...*unicode.RangeTable) func(r rune) (bool, bool) {
	return sureOf(func(r rune) bool { return unicode.In(r, ts...) })
}

func rxDown(r rune) bool { // \v
	return r >= '\n' && r <= '\r' || r == 0x85 || r == 0x2028 || r == 0x2029
}

func rxAcross(r rune) bool { return r == '\t' || r == 0x180E || unicode.Is(unicode.Zs, r) } // \h

func rxWord(r rune) bool { return unicode.In(r, unicode.L, unicode.N, unicode.Mn, unicode.Pc) }

var (
	rxDigit   = ofTables(unicode.Nd)
	rxLetters = ofTables(unicode.Lu, unicode.Ll, unicode.Lt)
	rxSpaces  = sureOf(func(r rune) bool { return rxDown(r) || rxAcross(r) || unicode.Is(unicode.Z, r) })
)

var rxEscaped = map[byte]func(r rune) (bool, bool){
	'd': rxDigit, 'w': sureOf(rxWord), 's': rxSpaces, 'h': sureOf(rxAcross), 'v': sureOf(rxDown),
}

// rxPosix are the names of [[:alpha:]].
var rxPosix = map[string]func(r rune) (bool, bool){
	"alpha": ofTables(unicode.L), "lower": ofTables(unicode.Ll), "upper": ofTables(unicode.Lu), "digit": rxDigit,
	"alnum": ofTables(unicode.L, unicode.N), "space": rxSpaces, "word": sureOf(rxWord),
}

// rxProblem is why a pattern is not computed: "" for one PCRE2 refuses.
type rxProblem string

// rxProgram is a pattern ready to match.
type rxProgram struct {
	insts  []rxInst
	groups int
	names  map[string]int
	ends   bool // it asks where a line or the text ends
	lines  bool // it names a \r or a \n
	bad    *rxProblem
}

type rxFlags struct{ fold, lines, dots bool }

type rxParser struct {
	p     []rune
	i     int
	depth int
	flags rxFlags
	out   *rxProgram
	// nots are the categories and scripts it says no to (\D, \P{Lu}), true for
	// one it repeats: see beside.
	nots map[string]bool
}

// refuse stops reading: PCRE2 refuses the pattern too.
func (p *rxParser) refuse() { panic(rxProblem("")) }

func (p *rxParser) unknown(what string) {
	panic(rxProblem("a pattern with " + what + " is not supported by the sheets calculator"))
}

func rxCompile(pattern string) (out *rxProgram) {
	out = &rxProgram{names: map[string]int{}}
	defer func() {
		if r := recover(); r != nil {
			why, ok := r.(rxProblem)
			if !ok {
				panic(r)
			}
			out.bad = &why
		}
	}()
	p := &rxParser{p: []rune(pattern), out: out, nots: map[string]bool{}}
	code := p.alternatives()
	if p.i < len(p.p) {
		p.refuse() // a ) too many
	}
	p.beside()
	out.insts = append(rxGroup(code, 0), rxInst{op: rxDone})
	return out
}

// beside gives up on a repeated \P{…} or \D and another of its kind, as in
// \P{Lu}+\D: PCRE2, and Excel with it, takes the two for having no character in
// common, and finds nothing in most texts that fit.
func (p *rxParser) beside() {
	for _, again := range p.nots {
		if again && len(p.nots) > 1 {
			p.unknown("a repeated \\P{…} or \\D and another one of them")
		}
	}
}

// rxLongest is how many instructions a pattern makes at most.
const rxLongest = 50_000

func rxGroup(code []rxInst, n int) []rxInst {
	return append(append([]rxInst{{op: rxSave, a: 2 * n}}, code...), rxInst{op: rxSave, a: 2*n + 1})
}

// Code is written so that it can stand anywhere: a jump and a split say how far
// from themselves they go.

func (p *rxParser) more() bool { return p.i < len(p.p) }

func (p *rxParser) looking(s string) bool {
	return strings.HasPrefix(string(p.p[p.i:min(len(p.p), p.i+len(s))]), s)
}

func (p *rxParser) alternatives() []rxInst {
	if p.depth++; p.depth > 200 {
		p.unknown("groups nested so deep")
	}
	defer func() { p.depth-- }()
	ways, size := [][]rxInst{p.sequence()}, 0
	for size = len(ways[0]); p.more() && p.p[p.i] == '|'; {
		p.i++
		way := p.sequence()
		if ways, size = append(ways, way), size+2+len(way); size > rxLongest {
			p.unknown("so many repeats")
		}
	}
	if len(ways) == 1 {
		return ways[0]
	}
	code := make([]rxInst, 0, size)
	for i, way := range ways {
		if i == len(ways)-1 {
			return append(code, way...)
		}
		code = append(append(code, rxInst{op: rxSplit, a: 1, b: len(way) + 2}), way...)
		code = append(code, rxInst{op: rxJump, a: size - len(code)})
	}
	return code
}

func (p *rxParser) sequence() []rxInst {
	var code []rxInst
	for p.more() && p.p[p.i] != '|' && p.p[p.i] != ')' {
		item, repeats := p.item()
		if len(code)+len(item) > rxLongest {
			p.unknown("so many repeats")
		}
		code = append(code, p.repeated(item, repeats)...)
	}
	return code
}

// quantifier reads {2}, {2,}, {2,5} and {,5}; ok is false for a { that is one.
func (p *rxParser) quantifier() (least, most int, ok bool) {
	end := p.i + 1
	for end < len(p.p) && p.p[end] != '}' {
		end++
	}
	if end == len(p.p) {
		return 0, 0, false
	}
	in := string(p.p[p.i+1 : end])
	if strings.Trim(in, "0123456789, \t") != "" || strings.Trim(in, ", \t") == "" {
		return 0, 0, false
	}
	if strings.ContainsAny(in, " \t") {
		p.unknown("a space inside {" + in + "}")
	}
	lo, hi, two := strings.Cut(in, ",")
	if strings.Contains(hi, ",") {
		return 0, 0, false
	}
	size := func(s string, def int) int {
		if s == "" {
			return def
		}
		n, err := strconv.Atoi(s)
		if err != nil || n > 1000 {
			p.unknown("more than 1000 repeats")
		}
		return n
	}
	least = size(lo, 0)
	if most = least; two {
		most = size(hi, -1)
	}
	p.i = end + 1
	return least, most, true
}

func (p *rxParser) repeated(item []rxInst, repeats bool) []rxInst {
	if !p.more() {
		return item
	}
	least, most := 0, -1
	switch p.p[p.i] {
	case '*':
		p.i++
	case '+':
		least = 1
		p.i++
	case '?':
		most = 1
		p.i++
	case '{':
		var ok bool
		if least, most, ok = p.quantifier(); !ok {
			return item
		}
	default:
		return item
	}
	if !repeats {
		p.unknown("a repeat of what takes no characters")
	}
	if most >= 0 && least > most {
		p.refuse()
	}
	lazy := false
	if p.more() {
		switch p.p[p.i] {
		case '?':
			lazy = true
			p.i++
		case '+':
			p.unknown("a possessive repeat (a++)")
		}
	}
	if p.more() {
		switch p.p[p.i] {
		case '*':
			p.refuse()
		case '+', '?', '{':
			at := p.i
			if p.p[p.i] == '{' {
				if _, _, ok := p.quantifier(); !ok {
					p.i = at
					break
				}
			}
			p.unknown("a repeat of a repeat")
		}
	}
	if most != least {
		if rxEmpty(item) {
			p.unknown("a repeat of what may be empty")
		}
		for _, in := range item {
			if in.op == rxSet {
				for i, c := range in.set.sets {
					if in.set.saysNo(i) {
						p.nots[c.kind] = true
					}
				}
			}
		}
	}
	if len(item)*max(least, most, 1) > rxLongest {
		p.unknown("so many repeats")
	}
	split := func(on, past int) rxInst {
		if lazy {
			on, past = past, on
		}
		return rxInst{op: rxSplit, a: on, b: past}
	}
	var code []rxInst
	for range least {
		code = append(code, item...)
	}
	if most < 0 {
		code = append(code, split(1, len(item)+2))
		code = append(code, item...)
		return append(code, rxInst{op: rxJump, a: -len(item) - 1})
	}
	for left := most - least; left > 0; left-- {
		code = append(code, split(1, left*(len(item)+1)))
		code = append(code, item...)
	}
	return code
}

// rxEmpty tells whether code can go through without taking a character.
func rxEmpty(code []rxInst) bool {
	seen := make([]bool, len(code)+1)
	todo := []int{0}
	for len(todo) > 0 {
		at := todo[len(todo)-1]
		todo = todo[:len(todo)-1]
		if seen[at] {
			continue
		}
		if seen[at] = true; at == len(code) {
			return true
		}
		switch in := code[at]; in.op {
		case rxSet:
		case rxSplit:
			todo = append(todo, at+in.a, at+in.b)
		case rxJump:
			todo = append(todo, at+in.a)
		default:
			todo = append(todo, at+1)
		}
	}
	return false
}

// names notes a \r or a \n the pattern names, itself or in a set.
func (p *rxParser) names(r rune) { p.out.lines = p.out.lines || r == '\r' || r == '\n' }

func (p *rxParser) one(s *rxChars) []rxInst { return []rxInst{{op: rxSet, set: s}} }

func (p *rxParser) literal(r rune) []rxInst {
	p.names(r)
	return p.one(&rxChars{fold: p.flags.fold, ranges: [][2]rune{{r, r}}})
}

// item reads one thing; repeats tells whether it can be repeated.
func (p *rxParser) item() (code []rxInst, repeats bool) {
	r := p.p[p.i]
	switch r {
	case '(':
		return p.group()
	case '[':
		return p.one(p.class()), true
	case '.':
		p.i++
		if p.flags.dots {
			return p.one(&rxChars{not: true}), true
		}
		return p.one(&rxChars{not: true, ranges: [][2]rune{{'\n', '\n'}, {'\r', '\r'}}}), true
	case '^':
		p.i++
		if p.flags.lines {
			p.out.ends = true
			return []rxInst{{op: rxLineStart}}, false
		}
		return []rxInst{{op: rxTextStart}}, false
	case '$':
		p.i++
		p.out.ends = true
		if p.flags.lines {
			return []rxInst{{op: rxLineEnd}}, false
		}
		return []rxInst{{op: rxTextEnd}}, false
	case '*', '+', '?':
		p.refuse()
	case '{':
		if _, _, ok := p.quantifier(); ok {
			p.unknown("a repeat of nothing")
		}
	case '\\':
		return p.escape()
	}
	p.i++
	return p.literal(r), true
}

// rxNames tells whether a group's name can hold a character.
func rxNames(r rune) bool { return r == '_' || unicode.IsLetter(r) || unicode.IsDigit(r) }

func (p *rxParser) group() ([]rxInst, bool) {
	p.i++
	was := p.flags
	n := -1
	number := func() {
		p.out.groups++
		n = p.out.groups
	}
	switch {
	case p.looking("*"):
		p.unknown("(*…)")
	case !p.looking("?"):
		number()
	case p.looking("?:"):
		p.i += 2
	case p.looking("?=") || p.looking("?!") || p.looking("?<=") || p.looking("?<!"):
		p.unknown("a look ahead or behind, (?=…) or (?<=…),")
	case p.looking("?<") || p.looking("?P<") || p.looking("?'"):
		for p.p[p.i] != '<' && p.p[p.i] != '\'' {
			p.i++
		}
		closing := '>'
		if p.p[p.i] == '\'' {
			closing = '\''
		}
		p.i++
		from := p.i
		for p.more() && rxNames(p.p[p.i]) && (p.i > from || !unicode.IsDigit(p.p[p.i])) {
			p.i++
		}
		name := string(p.p[from:p.i])
		if name == "" || p.i-from > 32 || !p.more() || p.p[p.i] != closing {
			p.unknown("a group named so")
		}
		if _, twice := p.out.names[name]; twice {
			p.refuse()
		}
		p.i++
		number()
		p.out.names[name] = n
	default:
		// (?i) counts to the end of the group it stands in, and (?i:…) within.
		on := true
		for p.i++; p.more() && p.p[p.i] != ')' && p.p[p.i] != ':'; p.i++ {
			switch p.p[p.i] {
			case '-':
				if !on {
					p.refuse()
				}
				on = false
			case 'i':
				p.flags.fold = on
			case 'm':
				p.flags.lines = on
			case 's':
				p.flags.dots = on
			default:
				p.unknown("(?" + string(p.p[p.i]) + "…)")
			}
		}
		if !p.more() {
			p.refuse()
		}
		if p.i++; p.p[p.i-1] == ')' {
			return nil, false
		}
	}
	code := p.alternatives()
	if !p.more() {
		p.refuse()
	}
	p.i++
	p.flags = was
	if n > 0 {
		code = rxGroup(code, n)
	}
	return code, true
}

// Letters PCRE2 has no meaning for behind a \, or refuses.
const rxNoEscape = "FiIjJlLmMOTquUyY"

const rxHex = "0123456789abcdefABCDEF"

// char reads a \ that stands for one character; ok is false for another.
func (p *rxParser) char() (r rune, ok bool) {
	if p.i+1 >= len(p.p) {
		p.refuse()
	}
	e := p.p[p.i+1]
	hex := func(from, to int) rune {
		n, err := strconv.ParseInt(string(p.p[from:to]), 16, 32)
		if err != nil || n > unicode.MaxRune || n >= 0xD800 && n < 0xE000 {
			p.unknown("such a \\x")
		}
		return rune(n)
	}
	switch {
	case e >= 0x80 || !unicode.IsLetter(e) && !unicode.IsDigit(e):
		r = e
	case e == 'x':
		if p.i+2 < len(p.p) && p.p[p.i+2] == '{' {
			end := p.i + 3
			for end < len(p.p) && p.p[end] != '}' {
				end++
			}
			if end == len(p.p) {
				p.unknown("such a \\x")
			}
			from, to := p.i+3, end
			for ; from < to && (p.p[from] == ' ' || p.p[from] == '\t'); from++ {
			}
			for ; from < to && (p.p[to-1] == ' ' || p.p[to-1] == '\t'); to-- {
			}
			if strings.Trim(string(p.p[from:to]), rxHex) != "" {
				p.refuse()
			}
			r = hex(from, to)
			p.i = end + 1
			return r, true
		}
		end := p.i + 2
		for end < len(p.p) && end < p.i+4 && strings.ContainsRune(rxHex, p.p[end]) {
			end++
		}
		if end != p.i+4 {
			p.unknown("such a \\x")
		}
		r = hex(p.i+2, end)
		p.i = end
		return r, true
	case unicode.IsDigit(e):
		p.unknown("a back reference (\\1) or an octal number")
	case strings.ContainsRune(rxNoEscape, e):
		p.refuse()
	default:
		i := strings.IndexRune("tnrfae", e)
		if i < 0 {
			return 0, false
		}
		r = rune("\t\n\r\f\a\x1b"[i])
	}
	p.i += 2
	return r, true
}

// kind notes which category or script a class is.
func (p *rxParser) kind(c *rxClass, name string) {
	if c.kind = name; c.not && !p.nots[name] {
		p.nots[name] = false
	}
}

// classEscape reads \d and its like, and \p{…}.
func (p *rxParser) classEscape() (c rxClass, ok bool) {
	e := p.p[p.i+1]
	low := e | 0x20
	if in := rxEscaped[byte(low)]; e < 0x80 && in != nil {
		p.i += 2
		c = rxClass{not: e != low, in: in}
		if low == 'd' {
			p.kind(&c, "Nd")
		}
		return c, true
	}
	if e != 'p' && e != 'P' {
		return c, false
	}
	c.not = e == 'P'
	if p.i += 2; !p.more() {
		p.refuse()
	}
	name := string(p.p[p.i])
	if p.i++; name == "{" {
		from := p.i
		for p.more() && p.p[p.i] != '}' {
			p.i++
		}
		if !p.more() {
			p.refuse()
		}
		name = string(p.p[from:p.i])
		p.i++
	}
	if strings.HasPrefix(name, "^") {
		c.not, name = !c.not, name[1:]
	}
	p.kind(&c, name)
	switch name {
	case "Any":
		c.in = sureOf(func(rune) bool { return true })
		return c, true
	case "L&":
		c.in = rxLetters
		return c, true
	case "Xwd":
		c.in = sureOf(rxWord)
		return c, true
	case "Lu", "Ll", "Lt":
		if p.flags.fold {
			c.in = rxLetters
			return c, true
		}
	case "Latin", "Greek", "Cyrillic":
		script := unicode.Scripts[name]
		c.in = func(r rune) (yes, sure bool) {
			// What several scripts share may count too: which, is not known here.
			return unicode.Is(script, r), r < 0x80 || !unicode.In(r, unicode.Common, unicode.Inherited)
		}
		return c, true
	}
	t := unicode.Categories[name]
	if t == nil || name[0] == 'C' || len(name) > 2 {
		p.unknown("\\p{" + name + "}")
	}
	c.in = ofTables(t)
	return c, true
}

func (p *rxParser) escape() ([]rxInst, bool) {
	if p.i+1 >= len(p.p) {
		p.refuse()
	}
	e := p.p[p.i+1]
	at := func(op rxOp) ([]rxInst, bool) {
		p.i += 2
		return []rxInst{{op: op}}, false
	}
	switch e {
	case 'A':
		return at(rxTextStart)
	case 'z':
		return at(rxVeryEnd)
	case 'Z':
		p.out.ends = true
		return at(rxTextEnd)
	case 'b':
		return at(rxBoundary)
	case 'B':
		return at(rxNotBoundary)
	case 'Q':
		var code, last []rxInst
		for p.i += 2; p.more(); p.i++ {
			if p.looking(`\E`) {
				p.i += 2
				break
			}
			code = append(code, last...)
			last = p.literal(p.p[p.i])
		}
		if last == nil {
			p.unknown(`an empty \Q\E`)
		}
		return append(code, p.repeated(last, true)...), false
	case 'E':
		p.unknown(`\E without \Q`)
	}
	if r, ok := p.char(); ok {
		return p.literal(r), true
	}
	if c, ok := p.classEscape(); ok {
		return p.one(&rxChars{sets: []rxClass{c}}), true
	}
	p.unknown("\\" + string(e))
	return nil, false
}

// posix tells whether what follows a [ is written as [:alpha:] is, with its : or
// a . or a = at both ends.
func (p *rxParser) posix() bool {
	if !p.looking(":") && !p.looking(".") && !p.looking("=") {
		return false
	}
	end := p.p[p.i]
	for i := p.i + 1; i+1 < len(p.p); i++ {
		switch r, next := p.p[i], p.p[i+1]; {
		case r == '\\' && (next == ']' || next == '\\'):
			i++
		case r == '[' && next == end || r == ']':
			return false
		case r == end && next == ']':
			return true
		}
	}
	return false
}

func (p *rxParser) class() *rxChars {
	s := &rxChars{fold: p.flags.fold}
	start := p.i
	if p.i++; p.posix() {
		p.refuse() // [:alpha:] outside a set
	}
	if p.looking("^") {
		s.not = true
		p.i++
	}
	first := true
	last := rune(-1) // the character before, which a - may make a range
	after := false   // behind a range or \d, where a - is something else
	for ; ; first = false {
		if !p.more() {
			p.refuse()
		}
		r := p.p[p.i]
		if r == ']' && !first {
			p.i++
			if s.saysNo(0) { // [^\d] is \D
				p.kind(&rxClass{not: true}, s.sets[0].kind)
			}
			return s
		}
		if r == '-' && !first && (last >= 0 || after) && p.i+1 < len(p.p) && p.p[p.i+1] != ']' {
			if after || p.looking("--") {
				p.unknown("such a - in " + string(p.p[start:p.i+1]))
			}
			p.i++
			to := p.p[p.i]
			switch {
			case to == '[':
				p.unknown("a [ inside a set")
			case to != '\\':
				p.i++
			default:
				var ok bool
				if to, ok = p.setChar(); !ok {
					p.refuse() // [a-\d]
				}
			}
			if to < last {
				p.refuse()
			}
			p.names(to)
			s.ranges = append(s.ranges, [2]rune{last, to})
			last, after = -1, true
			continue
		}
		after = false
		switch {
		case r == '[':
			// Excel reads a set within a set, and refuses [[].
			if !p.looking("[:") {
				p.unknown("a [ inside a set (write \\[ for the character)")
			}
			end := p.i + 2
			for end < len(p.p) && p.p[end] != ':' {
				end++
			}
			name := string(p.p[p.i+2 : end])
			if end+1 >= len(p.p) || p.p[end+1] != ']' {
				p.unknown("a [ inside a set (write \\[ for the character)")
			}
			c := rxClass{}
			name, c.not = strings.CutPrefix(name, "^")
			if c.in = rxPosix[name]; c.in == nil {
				if !stdslices.Contains([]string{"ascii", "blank", "cntrl", "graph", "print", "punct", "xdigit"}, name) {
					p.refuse()
				}
				p.unknown("[:" + name + ":]")
			}
			if s.fold && (name == "lower" || name == "upper") {
				p.unknown("[:" + name + ":] where both cases count")
			}
			s.sets = append(s.sets, c)
			p.i = end + 2
			last, after = -1, true
			continue
		case r == '\\':
			if p.i+1 >= len(p.p) {
				p.refuse()
			}
			if c, ok := p.setChar(); ok {
				last = c
				break
			}
			c, ok := p.classEscape()
			if !ok {
				p.unknown("\\" + string(p.p[p.i+1]) + " in a set")
			}
			s.sets = append(s.sets, c)
			last, after = -1, true
			continue
		case strings.ContainsRune("&-~|", r) && p.i+1 < len(p.p) && p.p[p.i+1] == r:
			p.unknown("two " + string(r) + " in a set, which Excel takes for an operator,")
		default:
			last = r
			p.i++
		}
		p.names(last)
		s.ranges = append(s.ranges, [2]rune{last, last})
	}
}

// setChar is char within a set, where \b is a backspace.
func (p *rxParser) setChar() (rune, bool) {
	if p.i+1 < len(p.p) {
		switch p.p[p.i+1] {
		case 'b':
			p.i += 2
			return '\b', true
		case 'Q', 'E':
			p.unknown(`\Q or \E in a set`)
		}
	}
	return p.char()
}

// ---- matching ----

// rxStepsMost is how many steps one match takes before it is given up. Excel
// gives up too, with #VALUE!, but later.
const rxStepsMost = 2_000_000

// rxMatcher goes through one text.
type rxMatcher struct {
	prog   *rxProgram
	text   []rune
	steps  int
	unsure bool // a character it does not know the script of
	stack  []rxTurn
	groups []int
}

// rxTurn is a way not taken yet, or a group's place to put back.
type rxTurn struct{ pc, at, slot int }

// match tries at one place. filled wants a match that takes something.
func (m *rxMatcher) match(from int, filled bool) []int {
	if m.groups == nil {
		m.groups = make([]int, 2*m.prog.groups+2)
	}
	groups := m.groups
	m.steps += len(groups) / 16
	for i := range groups {
		groups[i] = -1
	}
	m.stack = append(m.stack[:0], rxTurn{0, from, -1})
	word := func(i int) bool { return i >= 0 && i < len(m.text) && rxWord(m.text[i]) }
	n := len(m.text)
	for len(m.stack) > 0 {
		t := m.stack[len(m.stack)-1]
		m.stack = m.stack[:len(m.stack)-1]
		if t.slot >= 0 {
			groups[t.slot] = t.at
			continue
		}
		pc, at := t.pc, t.at
	run:
		for {
			if m.steps++; m.steps > rxStepsMost {
				return nil
			}
			in := &m.prog.insts[pc]
			ok := true
			switch in.op {
			case rxSet:
				if at >= n {
					break run
				}
				m.steps += len(in.set.ranges) / 8
				yes, sure := in.set.has(m.text[at])
				if !sure {
					m.unsure = true
				}
				ok = yes
				at++
			case rxSplit:
				m.stack = append(m.stack, rxTurn{pc + in.b, at, -1})
				pc += in.a
				continue
			case rxJump:
				pc += in.a
				continue
			case rxSave:
				m.stack = append(m.stack, rxTurn{0, groups[in.a], in.a})
				groups[in.a] = at
			case rxTextStart:
				ok = at == 0
			case rxLineStart:
				ok = at == 0 || at < n && m.text[at-1] == '\n'
			case rxLineEnd:
				ok = at == n || m.text[at] == '\n'
			case rxTextEnd:
				ok = at == n || at == n-1 && m.text[at] == '\n'
			case rxVeryEnd:
				ok = at == n
			case rxBoundary:
				ok = word(at-1) != word(at)
			case rxNotBoundary:
				ok = word(at-1) == word(at)
			case rxDone:
				if filled && at == from {
					break run
				}
				return stdslices.Clone(groups)
			}
			if !ok {
				break
			}
			pc++
		}
	}
	return nil
}

// find is the first match from a place on. As in PCRE2, none is looked for
// between a \r and its \n, unless the pattern names one of them.
func (m *rxMatcher) find(from int) []int {
	for at := from; at <= len(m.text); at++ {
		if at > from && at < len(m.text) && m.text[at] == '\n' && m.text[at-1] == '\r' && !m.prog.lines {
			continue
		}
		if g := m.match(at, false); g != nil || m.steps > rxStepsMost {
			return g
		}
	}
	return nil
}

// all are the matches one after the other: behind one that took nothing, one
// that takes something at the same place comes next, as PCRE2 has it.
func (m *rxMatcher) all() [][]int {
	var out [][]int
	at, empty := 0, false
	for at <= len(m.text) && m.steps <= rxStepsMost {
		var g []int
		if !empty {
			if g = m.find(at); g == nil {
				break
			}
		} else if g = m.match(at, true); g == nil {
			at, empty = at+1, false
			continue
		}
		out = append(out, g)
		at, empty = g[1], g[1] == g[0]
	}
	return out
}

func (m *rxMatcher) group(g []int, i int) (string, bool) {
	if g[2*i] < 0 || g[2*i+1] < 0 {
		return "", false
	}
	return string(m.text[g[2*i]:g[2*i+1]]), true
}

// ---- the functions ----

// rxMost is how many steps all matches of a workbook take together.
const rxMost = 300_000_000

// matcher reads a text and a pattern; stop is what the function gives instead.
func (c *ctx) matcher(a []Value, cases int) (m *rxMatcher, stop *Value) {
	bad := errv(ErrValue)
	text, err := toText(a[0])
	if err != nil {
		return nil, err
	}
	pattern, err := toText(a[1])
	if err != nil {
		return nil, err
	}
	fold, err := numArg(a, cases, 0)
	if err != nil {
		return nil, err
	}
	if fold != 0 && fold != 1 {
		if fold > 0 && fold < 2 {
			u := unsupported("whether both cases count, given as a fraction, is not supported")
			return nil, &u
		}
		return nil, &bad
	}
	key := strconv.Itoa(int(fold)) + pattern
	prog := c.e.patterns[key]
	if prog == nil {
		if fold == 1 {
			pattern = "(?i)" + pattern
		}
		if prog = rxCompile(pattern); c.e.patterns == nil || len(c.e.patterns) >= 1000 || c.e.patternSize > 20*rxLongest {
			c.e.patterns, c.e.patternSize = map[string]*rxProgram{}, 0
		}
		c.e.patternSize += len(prog.insts)
		c.e.matching += len(prog.insts)
		c.e.patterns[key] = prog
	}
	if prog.bad != nil {
		if *prog.bad != "" {
			bad = unsupported(string(*prog.bad))
		}
		return nil, &bad
	}
	if c.e.matching > rxMost {
		u := unsupported("the patterns of this workbook take more steps than the sheets calculator goes through")
		return nil, &u
	}
	m = &rxMatcher{prog: prog, text: []rune(text)}
	if prog.ends && strings.Contains(text, "\r") {
		u := unsupported("a pattern that asks for the end of a line, in a text with a carriage return, is not supported")
		return nil, &u
	}
	return m, nil
}

// matched is what matching left to say.
func (c *ctx) matched(m *rxMatcher) (stop *Value) {
	c.e.matching += m.steps
	c.spend(m.steps / 8)
	why := ""
	switch {
	case m.steps > rxStepsMost:
		why = "a pattern that takes this long to match is not supported: Excel too gives up on some"
	case m.unsure:
		why = "a character several scripts share is not supported in \\p{Latin} and its like"
	default:
		return nil
	}
	u := unsupported(why)
	return &u
}

func regexTest(c *ctx, a []Value) Value {
	m, stop := c.matcher(a, 2)
	if stop != nil {
		return *stop
	}
	g := m.find(0)
	if stop = c.matched(m); stop != nil {
		return *stop
	}
	return boolean(g != nil)
}

func regexExtract(c *ctx, a []Value) Value {
	mode, err := numArg(a, 2, 0)
	m, stop := c.matcher(a, 3)
	if stop != nil {
		return *stop
	}
	if err != nil {
		return *err
	}
	var out []Value
	switch mode = whole(mode); mode {
	case 0:
		if g := m.find(0); g != nil {
			t, _ := m.group(g, 0)
			out = append(out, str(t))
		}
	case 1:
		for _, g := range m.all() {
			t, _ := m.group(g, 0)
			if t == "" && stdslices.Contains(m.text, '\r') {
				return unsupported("a pattern that matches nothing at all, in a text with a carriage return, is not supported")
			}
			out = append(out, str(t))
		}
	case 2:
		if m.prog.groups == 0 {
			return errv(ErrValue)
		}
		if g := m.find(0); g != nil {
			for i := range m.prog.groups {
				t, ok := m.group(g, i+1)
				if out = append(out, str(t)); !ok {
					out[i] = errv(ErrNA)
				}
			}
		}
	default:
		return errv(ErrValue)
	}
	if stop = c.matched(m); stop != nil {
		return *stop
	}
	switch len(out) {
	case 0:
		return errv(ErrNA)
	case 1:
		return out[0]
	}
	return arrOf(&Arr{Rows: 1, Cols: len(out), V: out})
}

// rxPiece is a part of what REGEXREPLACE puts in: a text, or a group.
type rxPiece struct {
	text  string
	group int // -1 for a text
}

// pieces reads the replacement: $1, ${1}, $name, ${name}, $0, $&, $$, \1, \$, \\ and \n.
// ok is false where Excel gives #VALUE!.
func (p *rxProgram) pieces(s string) (out []rxPiece, why string, ok bool) {
	text := func(t string) { out = append(out, rxPiece{t, -1}) }
	named := func(name string) bool {
		n, err := strconv.Atoi(name)
		if err != nil {
			if n, ok = p.names[name]; !ok {
				return false
			}
		} else if n > p.groups {
			return false
		}
		out = append(out, rxPiece{"", n})
		return true
	}
	span := func(from int, in func(b byte) bool) int {
		for from < len(s) && in(s[from]) {
			from++
		}
		return from
	}
	digit := func(b byte) bool { return b >= '0' && b <= '9' }
	name := func(from int) int { // where one that starts there ends
		for i, r := range s[from:] {
			if !rxNames(r) {
				return from + i
			}
		}
		return len(s)
	}
	const special = "a replacement with %s is not supported by the sheets calculator"
	unknown := func(what string) ([]rxPiece, string, bool) {
		return nil, strings.Replace(special, "%s", what, 1), true
	}
	for i := 0; i < len(s); {
		if s[i] != '$' && s[i] != '\\' {
			end := span(i, func(b byte) bool { return b != '$' && b != '\\' })
			text(s[i:end])
			i = end
			continue
		}
		var next byte
		if i+1 < len(s) {
			next = s[i+1]
		}
		if s[i] == '\\' {
			switch {
			case next == '0':
				return nil, "", false
			case digit(next):
				if i+2 < len(s) && digit(s[i+2]) {
					return unknown("\\ and two digits")
				}
				if !named(s[i+1 : i+2]) {
					return unknown("\\ and a group the pattern does not have")
				}
			case next == '$':
				text("$")
			case next == 'n':
				text("\n")
			case next == '\\':
				text(`\`)
			default:
				return unknown("a \\ before anything but a digit or a $")
			}
			i += 2
			continue
		}
		switch {
		case next == '$':
			text("$")
			i += 2
		case next == '&':
			named("0")
			i += 2
		case digit(next):
			end := span(i+1, digit)
			if !named(s[i+1 : end]) {
				return nil, "", false
			}
			i = end
		case next == '_':
			return unknown("$_")
		case name(i+1) > i+1:
			end := name(i + 1)
			if !named(s[i+1 : end]) {
				return nil, "", false
			}
			i = end
		case next == '{':
			end := name(i + 2)
			if end == len(s) || s[end] != '}' || end == i+2 {
				return unknown("such a ${…}")
			}
			if !named(s[i+2 : end]) {
				return nil, "", false
			}
			i = end + 1
		case next == 0 || next == ' ' || next == ']':
			return nil, "", false
		default:
			return unknown("$" + string(rune(next)))
		}
	}
	return out, "", true
}

func regexReplace(c *ctx, a []Value) Value {
	with, err := toText(a[2])
	occurrence, wrong := numArg(a, 3, 0)
	m, stop := c.matcher(a, 4)
	if stop != nil {
		return *stop
	}
	if err != nil {
		return *err
	}
	if wrong != nil {
		return *wrong
	}
	matches := m.all()
	if stop = c.matched(m); stop != nil {
		return *stop
	}
	pieces, why, ok := m.prog.pieces(with)
	if why != "" {
		return unsupported(why)
	}
	switch n := int(max(min(whole(occurrence), 1<<20), -1<<20)); {
	case !ok && len(matches) == 0:
		return unsupported("a replacement that Excel refuses, where there is nothing to replace, is not supported")
	case !ok && n != 0 && max(n, -n) > len(matches):
		return unsupported("a replacement that Excel refuses, where there is nothing to replace, is not supported")
	case !ok:
		return errv(ErrValue)
	case max(n, -n) > len(matches):
		matches = nil
	case n > 0:
		matches = matches[n-1 : n]
	case n < 0:
		matches = matches[len(matches)+n:][:1]
	}
	var b strings.Builder
	tooLong := unsupported("a text longer than a cell holds is not supported from REGEXREPLACE")
	at := 0
	for _, g := range matches {
		if b.Len() > 4*maxText { // bytes, at most three to a character counted
			return tooLong
		}
		if g[0] == g[1] && stdslices.Contains(m.text, '\r') {
			return unsupported("a pattern that matches nothing at all, in a text with a carriage return, is not supported")
		}
		b.WriteString(string(m.text[at:g[0]]))
		for _, p := range pieces {
			if p.group >= 0 {
				p.text, _ = m.group(g, p.group)
			}
			b.WriteString(p.text)
		}
		at = g[1]
	}
	b.WriteString(string(m.text[at:]))
	if len16(b.String()) > maxText {
		return tooLong
	}
	return str(b.String())
}

func init() {
	reg("REGEXTEST", &fnSpec{min: 2, max: 3, f: regexTest})
	reg("REGEXEXTRACT", &fnSpec{min: 2, max: 4, f: regexExtract})
	reg("REGEXREPLACE", &fnSpec{min: 3, max: 5, f: regexReplace})
}
