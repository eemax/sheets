package engine

// How Excel reads arguments, where a group of functions shares a rule.

type argRules uint16

const (
	// emptyIsDefault: an argument left empty after a comma takes the
	// function's default, as one not written at all.
	emptyIsDefault argRules = 1 << iota
	// toolpak: a function of the old Analysis ToolPak (see below).
	toolpak
	// errorsWhole: an error given as an argument, not one in a cell or an
	// array, is the result: VSTACK(1/0,1) is #DIV/0!, VSTACK(C3,1) keeps it.
	errorsWhole
	// crossesPlain: in a plain formula a range is the cell in the formula's
	// row or column, even inside SUMPRODUCT, which makes arrays of ranges for
	// others: =SUM(TRANSPOSE(A1:A3)) is #VALUE!.
	crossesPlain
	// offsets: takes OFFSET(A1,,{1,2,3}), several references at once, one by
	// one.
	offsets
	// emptyRefused: where it wants an array, an argument left empty is #VALUE!.
	emptyRefused
	// Rules of formulas that are no array formulas: see plain.go.
	oneGiven     // gives one value where one is wanted (IF)
	spreads      // gives a range whole where one value is wanted (IFS)
	seeksOne     // looks for one value, whatever it is given (VLOOKUP)
	oneValueSlot // takes one value, though it can tell an array (TYPE)
	criteria     // takes one value in a place where an array is several
	// wantsTable: its table must be a reference or an array.
	wantsTable
)

// omitted is the value of an argument left empty after a comma, or the error
// it makes of the call. Excel has three rules:
//
//   - An empty argument is a blank: 0, FALSE or "". AVERAGE(,4) is 2,
//     LEFT("abc",) is "", CEILING(5,) is 0, WEEKDAY(45322,) is #NUM!, as with
//     0 for its type.
//   - Some functions, most of the newer ones, take their default:
//     XLOOKUP(20,G1:G8,A1:A8,,) finds, SEQUENCE(,3) has a row, ADDRESS(1,1,)
//     is $A$1, FIXED(1234.567,) has two decimals.
//   - The functions of the old Analysis ToolPak want every argument they
//     must have: EDATE(45322,) is #N/A. What they can do without takes its
//     default: YEARFRAC(45292,45657,) is 1.
//
// And SUMPRODUCT and MODE, which want arrays, refuse one: SUMPRODUCT(,2) is
// #VALUE!. IF, CHOOSE and the like, which return an argument, have their own (see
// branch).
func (s *fnSpec) omitted(i int) Value {
	switch {
	case s.rules&emptyRefused != 0 && s.kind(i) != aVal:
		return errv(ErrValue)
	case s.rules&toolpak != 0 && i < s.min:
		return errv(ErrNA)
	case s.rules&(emptyIsDefault|toolpak) != 0:
		return Value{Kind: Empty, Str: missing}
	}
	return Value{}
}

// apply calls the function on single values, once those of the ToolPak have
// been looked at: they take no TRUE or FALSE, and no text that is no number,
// wherever it comes from: EDATE(45322,TRUE), GCD(TRUE,3) and MROUND(B3,2) with
// TRUE in B3 are #VALUE!. Nor do they take a range where one value goes, in
// a formula of any kind: =EDATE(A1:A4,1) is #VALUE! and does not spill, while
// =EDATE(+A1:A4,1), an array, does.
func (s *fnSpec) apply(c *ctx, a []Value) Value {
	if s.packed == 0 {
		return s.f(c, a)
	}
	for i, v := range a {
		if s.packed&(1<<min(i, 7)) == 0 {
			continue
		}
		bad := false
		check := func(x Value, _ bool) bool {
			switch x.Kind {
			case Bool:
				bad = true
			case Text:
				_, ok, dependent := readNumberOf(x.Str, false)
				bad = !ok && !dependent
			}
			return !bad
		}
		c.each(v, check)
		if bad {
			return errv(ErrValue)
		}
	}
	return s.f(c, a)
}

func init() {
	set := func(r argRules, names ...string) {
		for _, n := range names {
			fns[n].rules |= r
		}
	}
	set(emptyIsDefault, "XLOOKUP", "XMATCH", "SORT", "SORTBY", "SEQUENCE", "UNIQUE", "FILTER", "TAKE", "DROP", "TOCOL", "TOROW",
		"ADDRESS", "OFFSET", "INDEX", "TEXTBEFORE", "TEXTAFTER", "TEXTSPLIT", "TEXTJOIN", "FIXED",
		"PRODUCT", "CEILING.MATH", "FLOOR.MATH", "CEILING.PRECISE", "FLOOR.PRECISE", "ISO.CEILING",
		"NETWORKDAYS.INTL", "WORKDAY.INTL", "ROW", "COLUMN")
	set(errorsWhole, "VSTACK", "HSTACK", "TOCOL", "TOROW", "TAKE", "DROP", "SORT", "SORTBY", "UNIQUE", "CHOOSECOLS", "CHOOSEROWS")
	set(emptyRefused, "SUMPRODUCT", "MODE", "MODE.SNGL", "CORREL", "PEARSON", "RSQ", "SLOPE", "INTERCEPT",
		"COVAR", "COVARIANCE.P", "COVARIANCE.S", "SUMXMY2", "SUMX2PY2", "SUMX2MY2")
	set(emptyRefused, "FREQUENCY", "IRR", "MIRR", "ROWS", "COLUMNS", "LOOKUP")
	set(toolpak, "XNPV", "XIRR")
	set(crossesPlain, "TRANSPOSE")
	set(oneGiven, "IF", "CHOOSE", "LET", "INDEX")
	set(seeksOne, "VLOOKUP", "HLOOKUP", "XLOOKUP", "INDEX")
	set(spreads, "IFS", "SWITCH", "TAKE", "DROP")
	set(criteria, "COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS",
		"TEXTSPLIT", "TEXTBEFORE", "TEXTAFTER", "OFFSET")
	set(wantsTable, "VLOOKUP", "HLOOKUP", "MATCH")
	set(offsets, "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS", "SUBTOTAL", "N", "T")
	for _, n := range []string{"EDATE", "EOMONTH", "WEEKNUM", "YEARFRAC", "NETWORKDAYS", "WORKDAY", "MROUND", "QUOTIENT", "GCD", "LCM",
		"ISEVEN", "ISODD", "SQRTPI", "EFFECT", "NOMINAL", "RANDBETWEEN"} {
		set(toolpak, n)
		fns[n].packed = 0xff
	}
	// The newer two are as strict, but for the weekend, which may be a text.
	fns["NETWORKDAYS.INTL"].packed, fns["WORKDAY.INTL"].packed = 0b1011, 0b1011
	fns["XNPV"].packed, fns["XIRR"].packed = 0b001, 0b100 // the rate; the guess
}
