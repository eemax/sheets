package engine

// How Excel evaluates a formula that is no array formula (typed without
// Ctrl+Shift+Enter in the Excel of old, and what openpyxl and the like
// write). Each argument stands in one of three places:
//
//   - One value is wanted (an operand, ABS's number). A range is its cell in
//     the formula's row or column. An array written out goes through element
//     by element all the same: =SUM(ABS({1;-2})) is 3.
//   - A reference is wanted (SUM's numbers, MATCH's list): ranges are whole,
//     and within, one value is wanted: =SUM(A1:A3*2) is #VALUE! below row 3.
//   - An array is wanted (SUMPRODUCT, INDEX, LOOKUP, ROWS): ranges are whole
//     however deep within operators and functions of one value:
//     =SUMPRODUCT(ABS(A1:A3*2)). A function that takes a reference ends that
//     for the functions within it, not for the operators:
//     =SUMPRODUCT(MAX(A1:A3*2)) is 8, =SUMPRODUCT(MAX(ABS(A1:A3))) is #VALUE!.
//
// Some functions break that, all alike in both Excels:
//
//   - What IF, IFS, CHOOSE, SWITCH, IFERROR and IFNA choose by is one value,
//     even in SUMPRODUCT: =SUMPRODUCT(IF(A1:A3>2,1,0)) is #VALUE!, and
//     =SUMPRODUCT(IFERROR(A1:A3,0)) is 0. What they choose from, and all of
//     LET, is as in SUM: =SUMPRODUCT(IF(TRUE,A1:A3*2)) is #VALUE!.
//   - IF, CHOOSE, INDEX and LET, and a name LET gave an array, give the first
//     of several values where one is wanted: =SUM(ABS(IF({1;1;1},{1;2;3}))) is
//     1, =SUM(IF({1;1;1},{1;2;3})) is 6. IFERROR and IFNA do unless an array
//     is wanted: =SUM(IFERROR({1;2;3},0)) is 1.
//   - IFS, SWITCH, TAKE and DROP give them all, a range too: =SUM(1*TAKE(
//     A1:A8,3)) is =SUM(A1:A3), though =1*TAKE(A1:A8,3), within no other
//     function, is #VALUE!.
//   - VLOOKUP, HLOOKUP, XLOOKUP and INDEX look for the first of several
//     values, wherever they stand: =SUMPRODUCT(VLOOKUP({1;2;4},A1:G8,7,FALSE))
//     finds the 1 alone. MATCH and LOOKUP look for each. The old way round it,
//     VLOOKUP(N(IF(1,{1;2;4})),…), finds all three (and is #VALUE! within no
//     other function).
//
// A name's formula is read in a way of its own, which was not asked.

// plain tells whether the formula is one of these.
func (c *ctx) plain() bool { return !c.array && !c.named }

// operand evaluates a formula where one value is wanted.
func (c *ctx) operand(n *node) Value {
	if c.direct {
		d := *c
		d.direct = false
		c = &d
	}
	return c.eval(n)
}

// at is this place with others marks.
func (c *ctx) at(arr, direct bool) *ctx {
	if c.arr == arr && c.direct == direct && c.within && !c.over {
		return c
	}
	d := *c
	d.arr, d.direct, d.within, d.over = arr, direct, true, false
	return &d
}

// taken is where the argument of a function that takes a reference stands.
func (c *ctx) taken(name string, n *node) *ctx {
	if !c.plain() || n.kind == nRef {
		return c
	}
	d := c.at(c.arr, true)
	if c.arr && name != "N" && name != "T" { // SUMPRODUCT(N(ABS(A1:A3))) is all three
		over := *d
		over.over = true
		return &over
	}
	return d
}

// tested evaluates what IF and the others choose by.
func (c *ctx) tested(n *node) Value {
	if !c.plain() {
		return c.eval(n)
	}
	d := c.at(false, false)
	v := d.eval(n)
	if v.Kind == Ref {
		return d.scalar(v)
	}
	return v
}

// chosen is where what they choose from stands; whole is for IFS and SWITCH.
func (c *ctx) chosen(whole bool) *ctx {
	if !c.plain() {
		return c
	}
	return c.at(false, c.arr || c.direct || whole)
}

// isCriterion tells whether an argument is one value, though several make an
// array of results: =SUM(COUNTIF(A1:A8,IF({1;1},{1;4}))) counts the 1 alone,
// =SUM(COUNTIF(A1:A8,{1;4})) both.
func isCriterion(name string, i int) bool {
	switch name {
	case "COUNTIF", "SUMIF", "AVERAGEIF", "TEXTBEFORE", "TEXTAFTER":
		return i == 1
	case "TEXTSPLIT":
		return i == 1 || i == 2
	case "COUNTIFS":
		return i%2 == 1
	case "OFFSET":
		return i > 0
	}
	return i > 0 && i%2 == 0 // SUMIFS, after what it sums
}

// criterion evaluates such an argument. TEXTSPLIT's is the cell beside the
// formula for a range, =SUMPRODUCT(LEN(TEXTSPLIT("1b2",A1:A3))), and within a
// function TEXTBEFORE's and TEXTAFTER's too, TEXTBEFORE("1b2",ROUND(A1:A3,0)).
func (c *ctx) criterion(name string, n *node) Value {
	split := name == "TEXTSPLIT"
	if c.plain() && (split || n.kind == nCall && (name == "TEXTBEFORE" || name == "TEXTAFTER")) {
		d := c.at(false, false)
		v := d.eval(n)
		if v.Kind == Ref {
			return d.scalar(v)
		}
		return v
	}
	if name == "TYPE" && c.plain() {
		// TYPE(TAKE(A1:A8,2)) is 64, SUMPRODUCT(TYPE(ABS(A1:A3))) is 16.
		return c.at(c.arr && (n.kind != nCall || n.str == "ROW" || n.str == "COLUMN"), false).eval(n)
	}
	return c.operand(n)
}

// columns looks at the several columns VLOOKUP is given, or the rows of
// HLOOKUP. In any formula, a list of values looked for takes the first alone,
// VLOOKUP({2;1},A1:G8,{1,7},FALSE) being VLOOKUP({2;1},A1:G8,1,FALSE). For one
// value it is one error where the value is not found or a column is not in the
// table: VLOOKUP(2,A1:G8,{1,99},FALSE) is #REF!. That is the result where one.
func (c *ctx) columns(s *fnSpec, vals []Value, listed, vertical bool) (v Value, one bool) {
	if !isMulti(vals[2]) {
		return v, false
	}
	at := c.toArr(vals[2])
	if len(at.V) == 0 {
		return v, false
	}
	if listed || vals[0].Kind == Array || c.lifts(vals[0]) {
		vals[2] = at.V[0]
		return v, false
	}
	rows, width := shapeOf(vals[1])
	if !vertical {
		width = rows
	}
	args := append([]Value(nil), vals...)
	for i, k := range at.V {
		n, err := toNumber(k)
		if i > 0 && err == nil && n >= 1 && int(whole(n)) <= width {
			continue
		}
		if args[2] = k; len(args) > 3 && isMulti(args[3]) {
			return v, false
		}
		if v = s.apply(c, args); v.Kind == Error && (v.Str == ErrNA || i > 0 || err != nil || n < 1 || int(whole(n)) > width) {
			return v, true
		}
	}
	return v, false
}

// narrowed is the result of a function, cut to its first value where Excel
// does so.
func (c *ctx) narrowed(s *fnSpec, v Value) Value {
	switch {
	case s.rules&oneGiven != 0:
		return c.first(v)
	case s.rules&spreads != 0 && v.Kind == Ref && isMulti(v) && c.plain() && c.within && !c.arr && !c.direct:
		return arrOf(c.spread(v))
	}
	return v
}

// first is the first value of an array where one value is wanted.
func (c *ctx) first(v Value) Value {
	if v.Kind == Array && c.plain() && !c.arr && !c.direct {
		return c.scalar(v)
	}
	return v
}

// sought evaluates argument i of a function that looks for one value.
func (c *ctx) sought(name string, i int, n *node) Value {
	d := c.child(false)
	if i == 2 && (name == "VLOOKUP" || name == "HLOOKUP") {
		// Which column: =SUMPRODUCT(VLOOKUP(1,A1:G8,{1,7},FALSE)) adds two,
		// and SUM the first alone.
		d = c.child(c.arr)
		if v := d.eval(n); d.arr && d.lifts(v) {
			return arrOf(d.spread(v))
		} else {
			return d.scalar(v)
		}
	}
	if n.kind == nCall && (n.str == "TAKE" || n.str == "DROP") {
		// Of a range the cell beside the formula: VLOOKUP(TAKE(A1:C1,1),…).
		one := *d
		one.within = false
		d = &one
	}
	v := d.eval(n)
	if v.Kind != Array || len(v.Arr.V) < 2 {
		return d.scalar(v)
	}
	switch {
	case i != 0 && name != "INDEX" || i > 2:
		return c.fail(unsupported("how Excel reads several values as argument " + string(rune('1'+i)) + " of " + name + " in a formula that is no array formula is not known"))
	case dereferenced(n):
		return v
	}
	return d.scalar(v)
}

// dereferenced tells whether a formula holds N(IF(…)) or T(IF(…)).
func dereferenced(n *node) bool {
	if n.kind == nCall && (n.str == "N" || n.str == "T") && len(n.args) == 1 && n.args[0].kind == nCall && n.args[0].str == "IF" {
		return true
	}
	for _, a := range n.args {
		if dereferenced(a) {
			return true
		}
	}
	return false
}

// noTable is what a lookup gives for a table that is neither a reference nor
// an array: =MATCH(1,1,0) and =MATCH(3,A1+0,0) are #N/A, =MATCH("a","a",0) is
// #VALUE!. An array of one value is a table still, which the engine does not
// always tell from the value.
func (c *ctx) noTable(v Value, n *node) (Value, bool) {
	if v.Kind == Ref || v.Kind == Array || v.Kind == Error {
		return v, false
	}
	given := n
	if c.plain() && !c.arr {
		for n.kind == nCall && (n.str == "IFERROR" || n.str == "IFNA") {
			n = &node{kind: nNum}
		}
	}
	if !oneValue(n) {
		return c.fail(unsupported("whether " + given.str + " gives a lookup one value or an array of one is not known")), true
	}
	if _, err := toNumber(v); err != nil {
		return c.known(*err), true
	}
	return errv(ErrNA), true
}

// has tells whether an array holds a value that is so.
func (a *Arr) has(is func(Value) bool) bool {
	for _, x := range a.V {
		if is(x) {
			return true
		}
	}
	return false
}
