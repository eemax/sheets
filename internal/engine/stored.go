package engine

import (
	"math"
	stdslices "slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// How Excel 365 stores a formula typed into a cell: as a plain formula, or as
// a dynamic array. It goes by the formula's text, not by what the ranges
// hold: a formula is a dynamic array when several values can reach its result
// (=A2:A9*2, =UNIQUE(A2:A9), =INDEX(A2:C9,0,2)), or stand anywhere within it
// where one value is wanted (=SUM(ABS(A2:A9)), =SUMPRODUCT((A2:A9>5)*B2:B9)),
// though a plain formula may give the same. One of ranges taken whole is
// plain: =SUM(A2:A9), =SUM(UNIQUE(A2:A9)), =INDEX(B2:B9,MATCH(D1,A2:A9,0)).
//
// What each function does was asked of desktop Excel with every formula of the
// recorded cases (internal/xlsx/testdata/excel-typed.txt).

// several says what may stand in a place of a formula.
type several uint8

const (
	single several = iota
	ranged         // a reference of several cells, or one whose size is not known
	listed         // an array
)

// StoredDynamic tells whether Excel stores a formula typed into a cell as a
// dynamic array; ok is false for one the parser does not read. define gives
// what a name of the workbook stands for, and false for one it does not have.
func StoredDynamic(text string, define func(name string) (string, bool)) (dynamic, ok bool) {
	n, err := Parse(text)
	if err != nil {
		return false, false
	}
	if n.kind == nUnion {
		return false, true // =(A1,A2) is #VALUE!
	}
	s := storing{define: define}
	return s.kind(n, place{}) != single || s.dynamic, true
}

// NeededSingles tells of each @ (SINGLE) of a formula, from the left, whether
// a plain formula needs it: =SUM(@A2:A9) does, for SUM takes the range, and
// =@A2:A9*2 does not.
func NeededSingles(text string) []bool {
	n, err := Parse(text)
	if err != nil {
		return nil
	}
	s := storing{}
	s.kind(n, place{})
	return s.singles
}

// Spills tells whether a formula typed into a cell can give several values,
// which spill into the cells below and beside it. What the text does not say
// (a name, INDIRECT, INDEX at a computed place) is taken for one value.
func Spills(text string) bool {
	n, err := Parse(text)
	if err != nil || n.kind == nUnion {
		return false
	}
	s := storing{likely: true, define: func(string) (string, bool) { return "0", true }}
	return s.kind(n, place{}) != single
}

// ReadsOneOf tells whether a formula stored as a plain one, as programs that
// write files for older Excel store them, reads one cell of a range, or one
// value of an array, where all may have been meant: =SUM(IF(A2:A9>5,B2:B9)),
// =A2:A9*2. Excel 365
// shows such a formula with an @. A whole column as the result, or where it is
// found by one value (=A:A*2, =VLOOKUP(A:A,D:E,2,0)), means the cell in the
// formula's row, as written for older Excel, and does not count.
func ReadsOneOf(text string, define func(name string) (string, bool)) bool {
	n, err := Parse(text)
	if err != nil || n.kind == nUnion {
		return false
	}
	s := storing{likely: true, define: define}
	s.narrow(n, s.kind(n, place{}))
	return s.narrowed
}

type storing struct {
	// What a plain formula makes of several values, for ReadsOneOf: whether
	// all are read here by operators, and by functions of one value, and
	// within how many functions that take several (see plain.go).
	ops, fns bool
	within   int
	narrowed bool   // one cell of a range is read
	singles  []bool // of each @, from the left: whether it stands where several values may
	likely   bool   // what may be several values, and mostly is one, is one
	dynamic  bool   // several values stand where one is wanted
	spot     *node  // the first place where Excel shows an @, the innermost of those around it
	names    []storedName
	define   func(name string) (string, bool)
}

// storedName is a name LET gives.
type storedName struct {
	name string
	kind several
}

// place is where a part of a formula stands.
type place struct {
	array bool // directly in an argument that takes an array (SUMPRODUCT's)
	taken bool // in one that takes a reference or an array
	at    bool // directly behind an @
	kept  bool // directly behind one the file keeps
}

// one reads a part of which one value is wanted.
// It gives an array where there are several: a result for each.
func (s *storing) one(n *node) several {
	k := s.kind(n, place{})
	if s.narrow(n, k); k == single {
		return single
	}
	s.dynamic = true
	return listed
}

// narrow notes a range of which a plain formula reads one cell.
func (s *storing) narrow(n *node, k several) {
	s.show(n, k)
	if k == single || s.ops {
		return
	}
	if k == listed {
		// An array goes through element by element, but not what these give.
		s.narrowed = s.narrowed || handed(n) || n.kind == nName && s.gives(n.name()) || n.kind == nCall && (given(n) || firstOnly[strings.ToUpper(bareName(n.str))])
		return
	}
	if n.kind == nName && s.define != nil {
		if text, ok := s.define(n.name()); ok {
			if p, err := Parse(text); err == nil {
				n = p
			}
		}
	}
	if r, ok := refArg(n); ok && s.within == 0 && (r.Area.R1 == 1 && r.Area.R2 == maxRows || r.Area.C1 == 1 && r.Area.C2 == grid.MaxCols) {
		return
	}
	s.narrowed = true
}

// show notes where Excel shows an @ first: before a part that gives several
// values, of which a plain formula takes one. An array worked out element by
// element has it further in, or nowhere; and SORT within a function gives LEN and
// the like all its values.
func (s *storing) show(n *node, k several) {
	if s.spot != nil || k == single || s.ops || n.kind == nBinary && n.str == " " {
		return // =A1:B9 A2:G2 has no one place for it
	}
	if k == ranged || handed(n) || n.kind == nName || n.kind == nCall && (given(n) && !(s.within > 0 && strings.HasPrefix(n.str, "SORT")) || isRow(n) || firstOnly[n.str] || n.str == "XLOOKUP") {
		s.spot = n
	}
}

// gives tells whether a name, of LET or of the workbook, gives several values,
// as far as its formula says.
func (s *storing) gives(name string) bool {
	for _, n := range s.names {
		if strings.EqualFold(n.name, name) {
			return true
		}
	}
	if s.define == nil {
		return true
	}
	text, ok := s.define(name)
	if !ok {
		return true
	}
	n, err := Parse(text)
	if err != nil {
		return true
	}
	of := storing{likely: true, define: func(string) (string, bool) { return "0", true }}
	return of.kind(n, place{}) != single
}

// firstOnly are the functions that give a plain formula the first of several
// values where one is wanted.
var firstOnly = map[string]bool{"IF": true, "CHOOSE": true, "INDEX": true, "LET": true, "IFERROR": true, "IFNA": true}

// in reads a part of a formula where a plain one reads all of several values,
// or not.
func (s *storing) in(ops, fns bool, within int, read func()) {
	was := *s
	s.ops, s.fns, s.within = ops, fns, s.within+within
	read()
	s.ops, s.fns, s.within = was.ops, was.fns, was.within
}

// name is a name as written, with the sheet before it: Rates!Tax.
func (n *node) name() string {
	if n.sheet != "" {
		return n.sheet + "!" + n.str
	}
	return n.str
}

// named is what a name of the workbook gives: one value where it stands for
// a cell or a constant, and several for any other formula, whatever it gives.
func (s *storing) named(name string) several {
	if s.define == nil {
		return ranged
	}
	text, ok := s.define(name)
	if !ok {
		return ranged
	}
	n, err := Parse(text)
	if err != nil {
		return ranged
	}
	for (n.kind == nUnary || n.kind == nPercent) && n.args[0].kind == nNum {
		n = n.args[0]
	}
	switch n.kind {
	case nNum, nStr, nBool, nErr:
		return single
	case nRef, nBinary, nUnion:
		if r, ok := refArg(n); ok && r.Area.Rows() == 1 && r.Area.Cols() == 1 {
			return single
		} else if ok || n.kind == nUnion {
			return ranged
		}
	}
	return listed
}

// analysis are the functions of the former Analysis ToolPak, which take a
// range for the reference it is (and give #VALUE!), but an array for its values.
var analysis = map[string]bool{}

func init() {
	for _, f := range strings.Fields(`ACCRINT ACCRINTM AMORDEGRC AMORLINC BESSELI BESSELJ BESSELK BESSELY
		BIN2DEC BIN2HEX BIN2OCT COMPLEX CONVERT COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT CUMPRINC
		DEC2BIN DEC2HEX DEC2OCT DELTA DISC DOLLARDE DOLLARFR DURATION EDATE EFFECT EOMONTH ERF ERFC FACTDOUBLE
		FVSCHEDULE GCD GESTEP HEX2BIN HEX2DEC HEX2OCT IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMDIV IMEXP IMLN
		IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMREAL IMSIN IMSQRT IMSUB IMSUM INTRATE ISEVEN ISODD LCM MDURATION MROUND
		MULTINOMIAL NETWORKDAYS NOMINAL OCT2BIN OCT2DEC OCT2HEX ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC
		PRICEMAT QUOTIENT RANDBETWEEN NETWORKDAYS.INTL WORKDAY.INTL RECEIVED SERIESSUM SQRTPI TBILLEQ TBILLPRICE TBILLYIELD WEEKNUM WORKDAY XIRR XNPV
		YEARFRAC YIELD YIELDDISC YIELDMAT`) {
		analysis[f] = true
	}
}

// arrays give an array however little they are given.
var arrays = map[string]bool{}

func init() {
	for _, f := range strings.Fields(`BYCOL BYROW CHOOSECOLS CHOOSEROWS COPILOT DROP EXPAND FILTER FREQUENCY GROUPBY GROWTH
		HSTACK IMPORTCSV IMPORTTEXT LINEST LOGEST MAKEARRAY MAP MINVERSE MMULT MODE.MULT MUNIT PIVOTBY PY RANDARRAY REDUCE REGEXEXTRACT SCAN SEQUENCE
		SORT SORTBY STOCKHISTORY TAKE TEXTSPLIT TOCOL TOROW TRANSPOSE TREND UNIQUE VSTACK WRAPCOLS WRAPROWS`) {
		arrays[f] = true
	}
}

// kind is what a part of a formula may give.
func (s *storing) kind(n *node, p place) several {
	if n.plus {
		// =SUM(+A2:A9): the + wants one value.
		m := *n
		m.plus = false
		return s.one(&m)
	}
	switch n.kind {
	case nRef:
		if n.area.Rows() > 1 || n.area.Cols() > 1 {
			return ranged
		}
	case nUnion:
		for _, a := range n.args {
			s.kind(a, p)
		}
		return ranged
	case nArray:
		return listed
	case nName:
		for i := len(s.names) - 1; i >= 0; i-- {
			if strings.EqualFold(s.names[i].name, n.str) {
				return s.names[i].kind
			}
		}
		return s.named(n.name())
	case nUnary, nPercent:
		if n.args[0].kind != nUnion { // =-(A1,A2) is #VALUE!
			return s.one(n.args[0])
		}
	case nBinary:
		if n.str == ":" || n.str == " " {
			if r, ok := refArg(n); ok {
				if r.Area.Rows() > 1 || r.Area.Cols() > 1 {
					return ranged
				}
				return single
			}
			out := ranged
			for _, a := range n.args {
				if s.kind(a, place{taken: true}) == single && n.str == " " || a.kind == nErr {
					out = single // =Total A2: the one cell of both; #REF!:#REF!
				}
			}
			return out
		}
		out := single
		for _, a := range n.args {
			if a.kind != nUnion {
				out = max(out, s.one(a))
			}
		}
		return out
	case nInvoke: // LAMBDA(x,x+1)(2), whatever it gives
		for i, a := range n.args {
			s.kind(a, place{array: i > 0, taken: true})
		}
		return listed
	case nCall:
		if fns[strings.ToUpper(n.str)] == nil && !formula.IsFunction(n.str) || n.param {
			for _, a := range n.args { // of a name that is a LAMBDA, likewise
				s.kind(a, place{array: true, taken: true})
			}
			return listed
		}
		k := s.call(strings.ToUpper(bareName(n.str)), n.args, p)
		if isRow(n) && k == listed && !p.array && !p.at {
			s.show(n, k) // =SUM(@ROW(A2:A9)), though SUM takes several
		}
		return k
	}
	return single
}

func (s *storing) call(name string, args []*node, p place) several {
	switch name {
	case "SINGLE":
		s.singles = append(s.singles, p.taken && !(len(args) == 1 && isRow(args[0])))
		for _, a := range args {
			s.kind(a, place{taken: true, at: true, kept: p.taken})
		}
		return single
	case "ANCHORARRAY":
		return ranged
	case "TRIMRANGE", "_TRO_ALL", "_TRO_LEADING", "_TRO_TRAILING":
		for i, a := range args {
			if i > 0 {
				s.one(a)
			} else if s.kind(a, place{taken: true}) == listed {
				s.dynamic = true
			}
		}
		return ranged
	case "CELL":
		for _, a := range args {
			s.kind(a, place{taken: true})
		}
		if s.likely {
			return single
		}
		return listed
	case "LAMBDA":
		had := len(s.names)
		for i, a := range args {
			if i == len(args)-1 {
				s.kind(a, place{taken: true})
			} else if a.kind == nName {
				s.names = append(s.names, storedName{a.str, ranged})
			}
		}
		s.names = s.names[:had]
		return single
	case "INDIRECT":
		for _, a := range args {
			s.one(a)
		}
		if s.likely {
			return single
		}
		return ranged
	case "IF", "CHOOSE", "IFS", "SWITCH":
		// What they choose by is one value. An array written out goes through
		// element by element within a function that takes several.
		out := single
		for i, a := range args {
			by := i == 0
			switch name {
			case "IFS":
				by = i%2 == 0
			case "SWITCH":
				by = i == 0 || i%2 == 1 && i < len(args)-1
			}
			if !by {
				s.in(false, false, 0, func() { out = max(out, s.kind(a, place{taken: p.taken || isSingle(a)})) })
				if isSingle(a) && (name == "IFS" || name == "SWITCH") {
					out = listed // =IFS(TRUE,@A2:A9) is a dynamic array of one value
				}
				continue
			}
			var k several
			s.in(false, false, 0, func() {
				k = s.kind(a, place{taken: p.taken && !isSingle(a)})
				s.narrow(a, k)
			})
			switch k {
			case ranged:
				s.dynamic = true
			case listed:
				if !p.taken || !given(a) {
					s.dynamic = true
				}
				out = listed
			}
		}
		if out == ranged && (name == "IFS" || name == "SWITCH") {
			out = listed
		}
		return out
	case "IFERROR", "IFNA":
		out := single
		for i, a := range args {
			var k several
			s.in(false, false, 0, func() {
				// =SUM(IFERROR(@A2:A9,0)) says no more than without its @.
				k = s.kind(a, place{taken: i == 1 && isSingle(a) || p.taken && !isSingle(a)})
				if i == 0 || !p.array { // SUMPRODUCT takes the other whole
					s.narrow(a, k)
				}
			})
			if k != single && !(p.array && (i == 1 || given(a))) {
				s.dynamic = true
			}
			out = max(out, k)
		}
		return out
	case "LET":
		had := len(s.names)
		ops, fns := s.ops, s.fns
		s.ops, s.fns = false, false
		defer func() { s.names, s.ops, s.fns = s.names[:had], ops, fns }()
		out := single
		for i := 0; i < len(args); i++ {
			if i+1 < len(args) && args[i].kind == nName {
				s.names = append(s.names, storedName{args[i].str, s.kind(args[i+1], place{taken: true})})
				i++
				continue
			}
			out = s.kind(args[i], place{taken: p.taken})
		}
		return out
	case "INDEX":
		return s.index(args)
	case "OFFSET":
		out := single
		if len(args) > 0 {
			out = s.kind(args[0], place{taken: true})
		}
		one := 0
		for i, a := range args[min(1, len(args)):] {
			s.in(s.ops, s.ops, 0, func() { s.one(a) })
			if i < 2 || a.kind == nMissing {
				continue
			}
			if a.kind == nNum && a.num == 1 {
				one++
			} else {
				out = ranged
			}
		}
		if one == 2 {
			return single
		}
		return out
	case "ROW", "COLUMN":
		out := single
		for _, a := range args {
			k := s.kind(a, place{taken: true})
			if a.kind == nCall && strings.EqualFold(a.str, "INDIRECT") {
				k = ranged // ROW(INDIRECT("1:9")) counts
			}
			if k != single {
				out = listed
				s.narrowed = s.narrowed || s.within > 0 && !s.ops
				s.dynamic = s.dynamic || !p.array && !p.at
			}
		}
		return out
	case "N", "T":
		for _, a := range args {
			if s.kind(a, place{taken: true}) == listed && (!p.array || a.kind == nArray) {
				s.dynamic = true
			}
		}
		return single
	case "TYPE":
		for _, a := range args {
			if s.kind(a, place{taken: true}) != single && !given(a) && a.kind != nUnion {
				s.dynamic = true
			}
		}
		return single
	case "XLOOKUP":
		out, untold := single, false // which way an array looked through lies
		for i, a := range args {
			if i == 3 { // given back whole where nothing is found
				k := s.kind(a, place{taken: true})
				if k == listed {
					s.dynamic = true
				}
				out = max(out, k)
				continue
			}
			if i != 1 && i != 2 {
				s.in(false, false, 0, func() { s.one(a) })
				continue
			}
			var k several
			s.in(true, true, 1, func() { k = s.kind(a, place{array: true, taken: true}) })
			untold = untold || i == 1 && k == listed
			if r, ok := refArg(a); i == 2 && (!ok || r.Area.Rows() > 1 && r.Area.Cols() > 1) {
				out = max(out, k)
			}
		}
		if untold && out == single {
			return listed
		}
		return out
	case "VLOOKUP", "HLOOKUP":
		out := single
		for i, a := range args {
			switch i {
			case 1:
				s.in(s.ops, false, 1, func() { s.kind(a, place{taken: true}) })
			case 2: // several columns
				if k := s.kind(a, place{taken: true}); k != single {
					s.narrow(a, k)
					if out = listed; !p.array {
						s.dynamic = true
					}
				}
			default:
				s.in(false, false, 0, func() { s.one(a) })
			}
		}
		return out
	case "TRANSPOSE":
		// It was for array formulas alone.
		for _, a := range args {
			s.in(false, false, 1, func() {
				if k := s.kind(a, place{array: true, taken: p.kept || !isSingle(a)}); k != single && !given(a) {
					s.narrow(a, k)
					s.dynamic = true
				}
			})
		}
		return listed
	case "ISREF":
		for _, a := range args {
			s.kind(a, place{taken: true})
		}
		return single
	}
	spec, out := fns[name], single
	for i, a := range args {
		k := aVal
		if spec != nil {
			k = spec.kind(i)
		}
		if spec == nil && takesRanges(name, i) {
			k = aRef
		}
		if name == "ISFORMULA" || name == "AGGREGATE" && i == 3 && args[0].kind == nNum && args[0].num >= 14 || oneAsked[name] && isCriterion(name, i) {
			k = aVal
		}
		switch {
		case oneAsked[name] && strings.HasPrefix(name, "TEXT") && isCriterion(name, i), i > 0 && (name == "CHOOSEROWS" || name == "CHOOSECOLS"):
			// Several delimiters or columns are taken as they are written out.
			s.in(false, false, 1, func() {
				if k := s.kind(a, place{taken: !isSingle(a)}); k != single && !given(a) {
					s.dynamic = true
					s.narrow(a, k)
				}
			})
		case k == aArr:
			s.in(true, true, 1, func() { s.kind(a, place{array: true, taken: true}) })
		case k == aRef:
			s.in(s.ops, false, 1, func() {
				if s.kind(a, place{taken: true}) == listed && cells[name] {
					s.dynamic = true
				}
			})
		case analysis[name]:
			if s.kind(a, place{taken: true}) == listed {
				s.dynamic = true
				out = listed
			}
		default:
			s.in(s.fns, s.fns, 0, func() { out = max(out, s.one(a)) })
		}
	}
	if arrays[name] {
		return listed
	}
	return out
}

// handed tells whether a part calls a LAMBDA with several values, which it may
// well give back: LAMBDA(x,x*2)(A2:A9).
func handed(n *node) bool {
	args := n.args
	switch {
	case n.kind == nInvoke:
		args = args[1:]
	case n.kind != nCall || !n.param && (fns[n.str] != nil || formula.IsFunction(n.str)):
		return false
	}
	return stdslices.ContainsFunc(args, wide)
}

// wide tells whether a part is of several values, as far as its text says.
func wide(n *node) bool {
	switch n.kind {
	case nRef:
		return n.area.Rows() > 1 || n.area.Cols() > 1
	case nUnary, nPercent, nBinary:
		return stdslices.ContainsFunc(n.args, wide)
	}
	return given(n) || handed(n)
}

// oneAsked are the functions whose criteria are one value each.
var oneAsked = map[string]bool{"COUNTIF": true, "SUMIF": true, "AVERAGEIF": true, "COUNTIFS": true, "SUMIFS": true,
	"AVERAGEIFS": true, "MAXIFS": true, "MINIFS": true, "TEXTBEFORE": true, "TEXTAFTER": true, "TEXTSPLIT": true}

// isSingle tells whether a part of a formula is one behind an @.
func isSingle(n *node) bool { return n.kind == nCall && strings.EqualFold(bareName(n.str), "SINGLE") }

// isRow tells whether a part is ROW or COLUMN, which give a plain formula one
// value whatever takes it.
func isRow(n *node) bool { return n.kind == nCall && (n.str == "ROW" || n.str == "COLUMN") }

// given tells whether a part of a formula is an array whatever stands around
// it: one written out, or what a function that gives arrays gives.
func given(n *node) bool {
	return n.kind == nArray || n.kind == nCall && (arrays[strings.ToUpper(bareName(n.str))] || n.str == "IFS" || n.str == "SWITCH")
}

// cells are the functions that take a reference alone, not an
// array: =COUNTIF(TAKE(A2:A9,3),1).
var cells = map[string]bool{"COUNTIF": true, "SUMIF": true, "AVERAGEIF": true, "COUNTIFS": true, "SUMIFS": true,
	"AVERAGEIFS": true, "MAXIFS": true, "MINIFS": true, "SUBTOTAL": true, "AREAS": true, "COUNTBLANK": true,
	"RANK": true, "RANK.EQ": true, "RANK.AVG": true}

// index is INDEX: one cell where a row and a column, or a place in a line,
// are written out.
func (s *storing) index(args []*node) several {
	if len(args) == 0 {
		return single
	}
	of := single
	s.in(true, true, 1, func() { of = s.kind(args[0], place{array: true, taken: true}) })
	for _, a := range args[1:] {
		s.in(false, false, 0, func() { s.one(a) })
	}
	if of == single {
		return single
	}
	whole, exact := len(args) == 1, true
	for _, a := range args[1:] {
		if a.kind == nMissing || a.kind == nNum && a.num < 1 {
			whole = true
		}
		if (a.kind != nNum || a.num != math.Trunc(a.num)) && !(a.kind == nCall && a.str == "MATCH") {
			exact = false // MATCH is known to give a place, or an error
		}
	}
	if whole || !exact && !s.likely || of == listed && len(args) == 2 {
		return of
	}
	return single
}

// takesRanges tells whether a function the engine does not have takes
// argument i whole.
func takesRanges(name string, i int) bool {
	from, ok := wholeArgs[name]
	return ok && (from == all || i < from)
}

// wholeArgs says how many of the first arguments of a function the engine
// does not have are taken whole.
const all = -1

var wholeArgs = map[string]int{
	"KURT": all, "SKEW": all, "SKEW.P": all, "STEYX": all, "PROB": 2, "TRIMMEAN": 1,
	"TTEST": 2, "T.TEST": 2, "FTEST": all, "F.TEST": all, "ZTEST": 1, "Z.TEST": 1, "CHITEST": all, "CHISQ.TEST": all,
	"PERCENTRANK": 1, "PERCENTRANK.INC": 1, "PERCENTRANK.EXC": 1, "MODE.MULT": all, "PERCENTOF": all,
	"MDETERM": all, "MINVERSE": all, "LINEST": 2, "LOGEST": 2, "TREND": 3, "GROWTH": 3,
	"AREAS": all, "DSUM": all, "DAVERAGE": all, "DCOUNT": all, "DCOUNTA": all, "DGET": all, "DMAX": all, "DMIN": all,
	"DPRODUCT": all, "DSTDEV": all, "DSTDEVP": all, "DVAR": all, "DVARP": all, "GETPIVOTDATA": all,
	"FORECAST.ETS": 3, "FORECAST.ETS.CONFINT": 3, "FORECAST.ETS.SEASONALITY": 2, "FORECAST.ETS.STAT": 3,
	"ARRAYTOTEXT": 1, "EXPAND": 1, "WRAPROWS": 1, "WRAPCOLS": 1, "TRIMRANGE": 1, "SHEET": 1, "SHEETS": 1, "PHONETIC": 1,
	"BYROW": all, "BYCOL": all, "MAP": all, "SCAN": all, "REDUCE": all, "MAKEARRAY": all, "GROUPBY": all, "PIVOTBY": all,
	"CUBESET": all, "CUBEVALUE": all, "CUBEMEMBER": all,
}
