package engine

import (
	"math"
	"strings"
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

type storing struct {
	singles []bool // of each @, from the left: whether it stands where several values may
	likely  bool   // what may be several values, and mostly is one, is one
	dynamic bool   // several values stand where one is wanted
	names   []storedName
	define  func(name string) (string, bool)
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
}

// one reads a part of which one value is wanted.
// It gives an array where there are several: a result for each.
func (s *storing) one(n *node) several {
	if s.kind(n, place{}) == single {
		return single
	}
	s.dynamic = true
	return listed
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
	for _, f := range strings.Fields(`BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER FREQUENCY GROUPBY GROWTH
		HSTACK LINEST LOGEST MAKEARRAY MAP MINVERSE MMULT MODE.MULT MUNIT PIVOTBY RANDARRAY REDUCE REGEXEXTRACT SCAN SEQUENCE
		SORT SORTBY TAKE TEXTSPLIT TOCOL TOROW TRANSPOSE TREND TRIMRANGE UNIQUE VSTACK WRAPCOLS WRAPROWS`) {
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
		return s.named(n.str)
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
	case nCall:
		return s.call(strings.ToUpper(bareName(n.str)), n.args, p)
	}
	return single
}

func (s *storing) call(name string, args []*node, p place) several {
	switch name {
	case "SINGLE":
		s.singles = append(s.singles, p.taken)
		for _, a := range args {
			s.kind(a, place{taken: true})
		}
		return single
	case "ANCHORARRAY":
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
				out = max(out, s.kind(a, place{taken: p.taken}))
				continue
			}
			switch s.kind(a, place{taken: p.taken}) {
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
			k := s.kind(a, place{taken: p.taken})
			if k != single && !(p.array && (i == 1 || given(a))) {
				s.dynamic = true
			}
			out = max(out, k)
		}
		return out
	case "LET":
		had := len(s.names)
		defer func() { s.names = s.names[:had] }()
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
			s.one(a)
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
			if s.kind(a, place{taken: true}) != single {
				out = listed
				s.dynamic = s.dynamic || !p.array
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
		out := single
		for i, a := range args {
			if i == 3 { // given back whole where nothing is found
				k := s.kind(a, place{taken: true})
				s.dynamic = s.dynamic || k == listed
				out = max(out, k)
				continue
			}
			if i != 1 && i != 2 {
				s.one(a)
				continue
			}
			k := s.kind(a, place{array: true, taken: true})
			if r, ok := refArg(a); i == 2 && (!ok || r.Area.Rows() > 1 && r.Area.Cols() > 1) {
				out = max(out, k)
			}
		}
		return out
	case "VLOOKUP", "HLOOKUP":
		out := single
		for i, a := range args {
			switch i {
			case 1:
				s.kind(a, place{taken: true})
			case 2: // several columns
				if s.kind(a, place{taken: true}) != single {
					out = listed
					s.dynamic = s.dynamic || !p.array
				}
			default:
				s.one(a)
			}
		}
		return out
	case "TRANSPOSE":
		// It was for array formulas alone.
		for _, a := range args {
			if s.kind(a, place{array: true, taken: true}) != single && !given(a) {
				s.dynamic = true
			}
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
			if s.kind(a, place{taken: true}) != single && !given(a) {
				s.dynamic = true
			}
		case k == aArr:
			s.kind(a, place{array: true, taken: true})
		case k == aRef:
			if s.kind(a, place{taken: true}) == listed && cells[name] {
				s.dynamic = true
			}
		case analysis[name]:
			if s.kind(a, place{taken: true}) == listed {
				s.dynamic, out = true, listed
			}
		default:
			out = max(out, s.one(a))
		}
	}
	if arrays[name] {
		return listed
	}
	return out
}

// oneAsked are the functions whose criteria are one value each.
var oneAsked = map[string]bool{"COUNTIF": true, "SUMIF": true, "AVERAGEIF": true, "COUNTIFS": true, "SUMIFS": true,
	"AVERAGEIFS": true, "MAXIFS": true, "MINIFS": true, "TEXTBEFORE": true, "TEXTAFTER": true, "TEXTSPLIT": true}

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
	of := s.kind(args[0], place{array: true, taken: true})
	for _, a := range args[1:] {
		s.one(a)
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
	"DSUM": all, "DAVERAGE": all, "DCOUNT": all, "DCOUNTA": all, "DGET": all, "DMAX": all, "DMIN": all,
	"DPRODUCT": all, "DSTDEV": all, "DSTDEVP": all, "DVAR": all, "DVARP": all, "GETPIVOTDATA": all,
	"FORECAST.ETS": 3, "FORECAST.ETS.CONFINT": 3, "FORECAST.ETS.SEASONALITY": 2, "FORECAST.ETS.STAT": 3,
	"ARRAYTOTEXT": 1, "EXPAND": 1, "WRAPROWS": 1, "WRAPCOLS": 1, "TRIMRANGE": 1, "SHEET": 1, "SHEETS": 1, "PHONETIC": 1,
	"BYROW": all, "BYCOL": all, "MAP": all, "SCAN": all, "REDUCE": all, "MAKEARRAY": all, "GROUPBY": all, "PIVOTBY": all,
	"CUBESET": all, "CUBEVALUE": all, "CUBEMEMBER": all,
}
