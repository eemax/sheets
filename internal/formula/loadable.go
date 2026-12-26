package formula

import (
	"cmp"
	_ "embed"
	"errors"
	"fmt"
	"math"
	"strconv"
	"strings"
	"sync"
	"unicode"
	"unicode/utf8"
)

// Some formulas Excel cannot load: it leaves the cell as it was when one is
// typed, and calls the whole workbook damaged when a file holds one. Loadable
// finds broken expressions and calls desktop Excel was seen to refuse
// (excel_calls.txt, asked function by function; scripts/oracle/excel's
// Refusals). A name need not be known: a function of an add-in, a LAMBDA's
// name, a name the workbook defines.

// excelCalls holds what Excel takes in a call of each function it was asked
// about: see the file's head.
//
//go:embed excel_calls.txt
var excelCalls string

// callSig is what Excel takes in a call.
type callSig struct {
	min, max int
	// step: counts from min on go up by this (SUMIFS: 3, 5, 7).
	step int
	// more: max+1 was refused, and more than that not asked: they pass.
	more bool
	// not are the counts between that it refuses (SORTBY: 4, 6, 8), as bits.
	not uint32
	// value: it never gives cells, so its call cannot stand where they must.
	value bool
	// bad holds, by kind of argument and position (from 0), the number of
	// arguments from which Excel refuses that kind there (0: it takes it).
	bad [argExpr + 1][8]uint8
}

// argKind is what an argument is, as far as it matters to Excel.
type argKind uint8

const (
	argEmpty argKind = iota
	argConst         // 1, "a", TRUE
	argArray         // {1,2}
	argExpr          // computed with an operator: A1:A3*2
	argValue         // the call of a function that never gives cells: ABS(A1)
	argOther         // a reference, a call, a name: anything else
)

var argKinds = map[string]argKind{"empty": argEmpty, "const": argConst, "array": argArray, "expr": argExpr}

var callSigs = sync.OnceValue(func() map[string]*callSig {
	m := map[string]*callSig{}
	for _, l := range strings.Split(excelCalls, "\n") {
		f := strings.Fields(l)
		if len(f) < 3 || f[0] == "#" {
			continue
		}
		s := &callSig{step: 1}
		s.min, _ = strconv.Atoi(f[1])
		s.more = strings.HasSuffix(f[2], "+")
		s.max, _ = strconv.Atoi(strings.TrimSuffix(f[2], "+"))
		for _, x := range f[3:] {
			k, v, _ := strings.Cut(x, ":")
			if k == "step" {
				s.step, _ = strconv.Atoi(v)
				continue
			}
			if k == "value" {
				s.value = true
				continue
			}
			for _, p := range strings.Split(v, ",") {
				if k == "not" {
					n, _ := strconv.Atoi(p)
					s.not |= 1 << n
					continue
				}
				at, from, _ := strings.Cut(p, "/")
				i, _ := strconv.Atoi(at)
				n, _ := strconv.Atoi(from)
				if i >= 1 && i <= 8 && n > 0 {
					s.bad[argKinds[k]][i-1] = uint8(n)
				}
			}
		}
		m[f[0]] = s
	}
	// Excel spells the postfix spill operator as a one-reference call.
	m["ANCHORARRAY"] = &callSig{min: 1, max: 1, step: 1,
		bad: [argExpr + 1][8]uint8{argEmpty: {1}, argConst: {1}, argArray: {1}, argExpr: {1}}}
	return m
})

// call is an open parenthesis of a formula being read.
type call struct {
	name  string   // "" for a plain parenthesis
	sig   *callSig // nil for a plain parenthesis, or a function not asked about
	n     int      // the arguments before this one
	kind  argKind  // the argument being read
	sign  bool     // it began with a + or -
	value bool     // it began with the call of a function that gives a value
	kinds [8]argKind
	// last is what the argument's text ended with so far: a constant, or
	// cells, a name or a call, and argEmpty where an operand is due.
	last  argKind
	space bool // a blank can intersect two references
	colon bool // the right end of a range is due
}

// operand notes one, and says whether it may follow what came before: two
// constants, or a constant and cells, need an operator between them. Two
// that are cells may meet at a blank, but not without it.
func (c *call) operand(k argKind) error {
	was, space, colon := c.last, c.space, c.colon
	c.last, c.space, c.colon = k, false, false
	if colon && k != argOther {
		return errors.New("a range needs a reference after :")
	}
	if was != argEmpty && (!space || was != argOther || k != argOther) {
		return errors.New("two values follow each other with no operator or comma between them")
	}
	return nil
}

func (c *call) other() {
	c.value = false
	if c.kind != argExpr {
		c.kind = argOther
	}
}

func (c *call) constant(k argKind) {
	switch c.kind {
	case argEmpty:
		c.kind = k
	case argExpr:
	default:
		c.kind = argOther
	}
}

func (c *call) operator() {
	if c.kind == argEmpty {
		c.sign = true
	} else {
		c.kind = argExpr
	}
}

// end closes the argument being read.
func (c *call) end() {
	switch {
	case c.sign && c.kind == argOther:
		c.kind = argExpr // -A1:A3
	case c.sign && c.kind == argEmpty:
		c.kind = argOther
	case c.value && c.kind == argOther:
		c.kind = argValue
	}
	if c.n < len(c.kinds) {
		c.kinds[c.n] = c.kind
	}
	c.n++
	c.kind, c.sign, c.value, c.last = argEmpty, false, false, argEmpty
	c.space, c.colon = false, false
}

// Loadable says why Excel cannot load a formula in the form files store
// (ToFile's), and nil when nothing it was seen to refuse is there. It runs
// on every formula of a file, so it allocates nothing for most.
func Loadable(stored string) error {
	f := strings.TrimPrefix(stored, "=")
	f = spillRefsToFile(f)
	if err := tooLarge(f); err != nil {
		return err
	}
	var few [12]call
	open := append(few[:0], call{})
	top := func() *call { return &open[len(open)-1] }
	var wrong error // the first operand out of place
	other := func() {
		if err := top().operand(argOther); err != nil && wrong == nil {
			wrong = err
		}
		top().other()
	}
	constant := func(k argKind) {
		if err := top().operand(argConst); err != nil && wrong == nil {
			wrong = err
		}
		top().constant(k)
	}
	qualified := false // a sheet and ! are part of the operand that follows
	for i := 0; i < len(f); {
		c := f[i]
		sheet := qualified
		qualified = false
		if sheet && !(isWordChar(c) || c == '$' || c == '\\' || c == '#' || c == '[') {
			return errors.New("a sheet name needs a reference after !")
		}
		switch {
		case c == '"':
			i = skipQuoted(f, i, c)
			constant(argConst)
		case c == '\'':
			i = skipQuoted(f, i, c)
			if i < len(f) && f[i] == ':' { // 'First sheet':'Last sheet'!A1
				other()
				continue
			}
			if i >= len(f) || f[i] != '!' {
				return errors.New("a quoted sheet name needs ! after it")
			}
			i++
			qualified = true
		case c == '[':
			i = closeBracket(f, i)
			if i < 0 {
				return errors.New("a bracket is not closed")
			}
			// [1]Sheet!A1 or [1]!Rate is one operand, not two or three.
			j := i
			for j < len(f) && isWordChar(f[j]) {
				j++
			}
			if !sheet && j < len(f) && f[j] == '!' {
				i, qualified = j+1, true
				continue
			}
			other()
		case c == '{':
			j, err := arrayConstant(f, i)
			if err != nil {
				return err
			}
			i = j
			constant(argArray)
		case c == '#':
			j := i + 1
			for j < len(f) && (f[j] >= 'A' && f[j] <= 'Z' || f[j] >= 'a' && f[j] <= 'z' || f[j] == '_' || f[j] == '/' || f[j] == '0') {
				j++
			}
			if j < len(f) && (f[j] == '!' || f[j] == '?') {
				j++
			}
			if j >= i+4 && strings.EqualFold(f[i:i+4], "#N/A") {
				j = i + 4
			}
			if j == i+1 {
				return errors.New("a spill operator needs a reference")
			}
			if err := errorInFormula(f[i:j]); err != nil {
				return err
			}
			if strings.EqualFold(f[i:j], "#REF!") && j < len(f) && (isWordChar(f[j]) || f[j] == '$' || f[j] == '\\' || f[j] == '#') {
				// A deleted sheet leaves #REF!A1 or #REF!Name.
				i, qualified = j, true
				continue
			}
			i = j
			other()
		case isWordChar(c) || c == '$' || c == '\\':
			j := i
			for j < len(f) && (isWordChar(f[j]) || f[j] == '$' || f[j] == '\\' || f[j] == '?') {
				j++
			}
			if c >= '0' && c <= '9' || c == '.' {
				if j+1 < len(f) && (f[j-1] == 'E' || f[j-1] == 'e') && (f[j] == '+' || f[j] == '-') && f[j+1] >= '0' && f[j+1] <= '9' {
					for j++; j < len(f) && f[j] >= '0' && f[j] <= '9'; j++ {
					}
				}
			}
			word := f[i:j]
			next := byte(0)
			if j < len(f) {
				next = f[j]
			}
			end := j
			for end < len(f) && (f[end] == ' ' || f[end] == '\r' || f[end] == '\n' || f[end] == '\t') {
				end++
			}
			ranged := top().colon || end < len(f) && f[end] == ':'
			i = j
			if next == '!' {
				if sheet {
					return errors.New("a reference cannot have two sheet names")
				}
				i, qualified = j+1, true
				continue
			}
			if n := len(xlpm); len(word) > n && strings.EqualFold(word[:n], xlpm) && isDigit(word[n]) {
				return fmt.Errorf("%s cannot be a name of LET or LAMBDA: it starts with a digit", word[n:])
			}
			if rowZero(word) {
				return fmt.Errorf("%s: there is no row 0", word)
			}
			if strings.Contains(word, "$") {
				if p, ok := parseRef(word); !ok || !ranged && p.kind != cellRef {
					return fmt.Errorf("%s: a $ belongs before a column or row in a reference", word)
				}
			}
			if c >= utf8.RuneSelf {
				if r, _ := utf8.DecodeRuneInString(word); unicode.Is(unicode.Sc, r) {
					return fmt.Errorf("a name cannot begin with %q", r)
				}
			}
			switch {
			case isDigit(c) && next == '(':
				return fmt.Errorf("%s cannot be called as a function", word)
			case next == '(':
				name := bare(word)
				x := call{name: name}
				if !sheet {
					x.sig = sigOf(word, name)
				}
				first := top().kind == argEmpty
				other()
				top().value = first && x.sig != nil && x.sig.value
				open = append(open, x)
				if len(open) > maxNested && nested(open) > maxNested {
					return fmt.Errorf("its calls stand more than %d deep in each other", maxNested)
				}
				i++
			case next == '[':
				// The table name and its columns are one reference.
				i = closeBracket(f, i)
				if i < 0 {
					return errors.New("a bracket is not closed")
				}
				other()
			case ranged && trimmedEnd(word):
				return fmt.Errorf("the file has %s as typed, and Excel stores such a reference as a function, TRIMRANGE's", word)
			case sheet || ranged:
				if (isDigit(c) || c == '.') && (!ranged || !isRefWord(word)) {
					return fmt.Errorf("%s is not a row reference", word)
				}
				other()
			case c >= '0' && c <= '9' || c == '.':
				if err := loadableNumber(word); err != nil {
					return err
				}
				constant(argConst)
			case strings.EqualFold(word, "TRUE") || strings.EqualFold(word, "FALSE"):
				constant(argConst)
			default:
				other()
			}
		case c == '(':
			var x call
			if top().last == argOther && f[i-1] == ')' {
				x.name = "()" // calls what stands before it: LAMBDA(x,x)(1)
			}
			open = append(open, x)
			i++
		case c == ')':
			i++
			if len(open) == 1 {
				return errors.New("it closes a parenthesis that none opens")
			}
			x := *top()
			open = open[:len(open)-1]
			if err := x.unfinished(); err != nil {
				return err
			}
			if x.name == "" {
				if x.n == 0 && x.kind == argEmpty && !x.sign && x.last == argEmpty {
					return errors.New("a parenthesis has nothing in it")
				}
				// A parenthesis is what stands in it.
				if err := x.union(); err != nil {
					return err
				}
				kind := x.kind
				if x.sign && kind == argOther && x.n == 0 {
					kind = argExpr
				}
				if x.n > 0 || x.sign && kind == argEmpty {
					kind = argOther
				}
				switch kind {
				case argExpr:
					first := top().kind == argEmpty
					other()
					if first {
						top().kind = argExpr
					}
				case argConst, argArray:
					constant(kind)
				default:
					first := top().kind == argEmpty
					other()
					top().value = first && x.value && x.n == 0
				}
				continue
			}
			if x.n >= mostArgs {
				return fmt.Errorf("%s is given %d arguments, and %d is the most a function takes: give it ranges", cmp.Or(x.name, "a function"), x.n+1, mostArgs)
			}
			if x.sig == nil {
				continue
			}
			if x.n > 0 || x.kind != argEmpty || x.sign {
				x.end()
			}
			if err := x.check(); err != nil {
				return err
			}
		case c == ',':
			if err := top().unfinished(); err != nil {
				return err
			}
			if top().name == "" {
				if top().last == argEmpty {
					return errors.New("a comma outside a call needs cells on both sides")
				}
				if err := top().union(); err != nil {
					return err
				}
			}
			top().end()
			i++
		case strings.IndexByte("+-*/^&=<>", c) >= 0:
			if top().colon {
				return errors.New("a range needs a reference after :")
			}
			if i++; c == '<' || c == '>' {
				j := i
				for j < len(f) && f[j] == ' ' {
					j++
				}
				if j < len(f) && (f[j] == '=' || c == '<' && f[j] == '>') {
					i = j + 1
				}
			}
			if top().last == argEmpty && c != '+' && c != '-' && wrong == nil {
				wrong = fmt.Errorf("nothing stands before the operator %c", c)
			}
			top().operator()
			top().last = argEmpty
		case c == '@':
			if top().last != argEmpty {
				return errors.New("an operator must stand before @")
			}
			if rest := strings.TrimSpace(f[i+1:]); rest == "" || strings.ContainsRune(",)", rune(rest[0])) {
				return errors.New("nothing stands after @")
			}
			i++
		case c == '%':
			if top().last == argEmpty {
				return errors.New("nothing stands before %")
			}
			if top().kind != argEmpty {
				top().kind = argExpr
			}
			top().last = argConst
			i++
		case c == ':':
			if top().last != argOther {
				return errors.New("a range needs a reference before :")
			}
			top().other()
			top().last = argEmpty
			top().colon = true
			i++
		case c == '!':
			return errors.New("a sheet name must stand before !")
		case c == ';':
			return errors.New("a comma stands between arguments, not a semicolon")
		case c == ' ' || c == '\r' || c == '\n' || c == '\t':
			top().space = true
			i++
		default:
			return fmt.Errorf("unexpected %q in a formula", c)
		}
	}
	if wrong != nil {
		return wrong
	}
	if qualified {
		return errors.New("nothing stands after !")
	}
	if len(open) > 1 {
		return errors.New("a parenthesis is not closed")
	}
	if err := top().unfinished(); err != nil {
		return err
	}
	return top().union()
}

// unfinished refuses an argument that ends where an operand is due.
func (c *call) unfinished() error {
	if c.last == argEmpty && (c.kind != argEmpty || c.sign) {
		return errors.New("nothing stands after its last operator")
	}
	return nil
}

// union refuses a comma outside a call between constants: it joins cells.
func (c *call) union() error {
	if c.n > 0 && c.last == argEmpty {
		return errors.New("a comma outside a call needs cells on both sides")
	}
	if c.n > 0 && (c.kind == argConst || c.kinds[0] == argConst) {
		return errors.New("a comma outside a function's parentheses joins cells, not values")
	}
	return nil
}

// maxNested is how deep calls may stand in each other in a file: Excel
// opened 65 of ABS and refused 66. A plain parenthesis was not asked, and is not
// counted.
const maxNested = 65

func nested(open []call) int {
	n := 0
	for i := range open {
		if open[i].name != "" {
			n++
		}
	}
	return n
}

// rowZero finds $A$0: with a dollar sign it can be no name, and there is no
// such row.
func rowZero(word string) bool {
	col := strings.TrimPrefix(strings.TrimRight(word, "0"), "$")
	dollar := strings.HasSuffix(col, "$") || word[0] == '$'
	col = strings.TrimSuffix(col, "$")
	if !dollar || word[len(word)-1] != '0' || len(col) == 0 || len(col) > 3 {
		return false
	}
	for i := range len(col) {
		if c := col[i] | 0x20; c < 'a' || c > 'z' {
			return false
		}
	}
	return true
}

// trimmedEnd tells whether a word is an end of A2:.A9 or A2.:A9.
func trimmedEnd(word string) bool {
	bare := strings.Trim(word, ".")
	return len(bare) == len(word)-1 && isRefWord(bare)
}

// sigOf is what Excel takes in a call of a function, as a file stores its
// name: one newer than Excel 2007 stored without its prefix is a name
// unknown to Excel, which it loads whatever the arguments.
//
// A LET's or a LAMBDA's own name passes too, whatever function it is spelled
// like: typed, LET(rate,LAMBDA(x,x*2),rate(5)) calls the function RATE, which
// Excel refuses for its arguments; a file can have the name with its prefix.
func sigOf(word, name string) *callSig {
	if len(word) > len(xlpm) && strings.EqualFold(word[:len(xlpm)], xlpm) {
		return nil
	}
	s, ok := callSigs()[name]
	if !ok {
		name = strings.ToUpper(name)
		if s, ok = callSigs()[name]; !ok {
			return nil
		}
	}
	if _, newer := future[name]; newer && len(word) == len(name) {
		return nil
	}
	return s
}

var ordinals = [8]string{"first", "second", "third", "fourth", "fifth", "sixth", "seventh", "eighth"}

func (c *call) check() error {
	s, name := c.sig, strings.ToUpper(c.name)
	over := c.n > s.max && (!s.more || c.n == s.max+1)
	if c.n < s.min || over || (c.n-s.min)%s.step != 0 || c.n < 32 && s.not>>c.n&1 != 0 {
		return fmt.Errorf("%s takes %s, not %d", name, s.counts(), c.n)
	}
	for i := 0; i < min(c.n, len(c.kinds)); i++ {
		k := c.kinds[i]
		if k == argOther {
			continue
		}
		at := s.bad[min(k, argExpr)][i] // a value is one, calculated or given by a call
		if at == 0 || c.n < int(at) {
			continue
		}
		what := "a constant"
		switch k {
		case argEmpty:
			return fmt.Errorf("%s's %s argument is empty, which Excel does not take there: give it, or leave out its comma", name, ordinals[i])
		case argArray:
			what = "an array"
		case argExpr:
			what = "the result of a calculation"
		case argValue:
			what = "what a function calculates"
		}
		return fmt.Errorf("%s's %s argument must be cells (a reference), not %s", name, ordinals[i], what)
	}
	return nil
}

func (s *callSig) counts() string {
	args := func(n int) string {
		if n == 1 {
			return "1 argument"
		}
		return fmt.Sprintf("%d arguments", n)
	}
	switch {
	case s.not != 0:
		var ns []string
		for n := s.min; s.not>>n != 0; n++ {
			if s.not>>n&1 == 0 {
				ns = append(ns, strconv.Itoa(n))
			}
		}
		return strings.Join(ns[:len(ns)-1], ", ") + " or " + ns[len(ns)-1] + " arguments"
	case s.max == 0:
		return "no arguments"
	case s.min == s.max:
		return args(s.min)
	case s.step == 2:
		return fmt.Sprintf("%d, %d, %d or more arguments, two at a time", s.min, s.min+2, s.min+4)
	case s.max >= 250:
		return "at least " + args(s.min)
	case s.max == s.min+1:
		return fmt.Sprintf("%d or %d arguments", s.min, s.max)
	}
	return fmt.Sprintf("%d to %d arguments", s.min, s.max)
}

// loadableNumber refuses a number Excel's formulas cannot hold.
func loadableNumber(s string) error {
	if len(s) < 4 && strings.Trim(s, "0123456789") == "" {
		return nil
	}
	if strings.ContainsAny(s, "_xXpP") {
		return fmt.Errorf("%s is not a number", s)
	}
	n, err := strconv.ParseFloat(s, 64)
	if errors.Is(err, strconv.ErrSyntax) {
		return fmt.Errorf("%s is not a number", s)
	}
	if n >= 1e308 || math.IsInf(n, 0) && errors.Is(err, strconv.ErrRange) {
		return fmt.Errorf("the number %s is above 9.99999999999999E+307, the largest a formula can hold", s)
	}
	return nil
}

// errorInFormula refuses the errors newer than Excel's file format written
// into a formula: Excel has no way to store them there.
func errorInFormula(s string) error {
	switch strings.ToUpper(s) {
	case "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA":
		return nil
	case "#SPILL!", "#CALC!", "#FIELD!", "#BUSY!", "#BLOCKED!", "#CONNECT!", "#EXTERNAL!", "#PYTHON!", "#TIMEOUT!", "#UNKNOWN!":
		return fmt.Errorf("%s cannot be written into a formula: test for it with ISERROR or ERROR.TYPE", strings.ToUpper(s))
	}
	return fmt.Errorf("%s is not an Excel error", s)
}

// arrayConstant reads the array constant that opens at f[i], and gives where
// it ends: rows of one length, of constants alone.
func arrayConstant(f string, i int) (int, error) {
	from := i
	fail := func(why string) (int, error) {
		end := strings.IndexByte(f[from:], '}')
		if end < 0 {
			return len(f), nil // not closed: Check's to say
		}
		return 0, fmt.Errorf("%s: %s", f[from:from+end+1], why)
	}
	cols, col, has := 0, 0, false
	endRow := func() bool {
		col++
		ok := cols == 0 || cols == col
		cols, col = col, 0
		return ok
	}
	for i++; i < len(f); {
		c := f[i]
		switch {
		case c == '"' && !has:
			i, has = skipQuoted(f, i, c), true
			continue
		case c == '}', c == ';', c == ',':
			if !has {
				return fail("an array constant has no empty places")
			}
			has = false
			if c == ',' {
				col++
			} else if !endRow() {
				return fail("the rows of an array constant must be of one length")
			}
			if c == '}' {
				return i + 1, nil
			}
		case c == '#':
			j := i
			for j < len(f) && strings.IndexByte(",;}", f[j]) < 0 {
				j++
			}
			if err := errorInFormula(strings.TrimSpace(f[i:j])); err != nil {
				return 0, err
			}
			i, has = j, true
			continue
		case c == ' ' || c == '\n' || c == '\r' || c == '\t':
		case (c == '-' || c == '+') && !has:
		case c >= '0' && c <= '9' || c == '.':
			j := i
			for j < len(f) && (f[j] >= '0' && f[j] <= '9' || f[j] == '.' || f[j] == 'E' || f[j] == 'e' ||
				(f[j] == '+' || f[j] == '-') && (f[j-1] == 'E' || f[j-1] == 'e')) {
				j++
			}
			if has {
				return fail("an array constant holds constants alone, not calculations or cells")
			}
			if err := loadableNumber(f[i:j]); err != nil {
				return 0, err
			}
			i, has = j, true
			continue
		case !has && len(f) >= i+4 && strings.EqualFold(f[i:i+4], "TRUE"):
			i, has = i+4, true
			continue
		case !has && len(f) >= i+5 && strings.EqualFold(f[i:i+5], "FALSE"):
			i, has = i+5, true
			continue
		default:
			return fail("an array constant holds constants alone, not calculations or cells")
		}
		i++
	}
	return len(f), nil
}

// ArgCounts tells how many arguments Excel was seen to take in a call of a function,
// and by how many they go up; most is 255 for as many as any. ok is false for one it was
// not asked about.
func ArgCounts(name string) (least, most, step int, ok bool) {
	s := callSigs()[strings.ToUpper(name)]
	if s == nil {
		return 0, 0, 0, false
	}
	return s.min, s.max, s.step, true
}
