package engine

import (
	"maps"
	"math"
	stdslices "slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
)

// argKind is how a function takes an argument.
type argKind uint8

const (
	// aVal is one value: a reference reads its cell (outside array
	// evaluation, a range gives the cell in the formula's row or column);
	// in array evaluation an array here makes the function apply to each
	// element.
	aVal argKind = iota
	// aRef is a reference or array as given (SUM's numbers, COUNTIF's
	// range).
	aRef
	// aArr is aRef evaluated as an array even in a normal formula
	// (SUMPRODUCT's arrays, INDEX's array).
	aArr
)

type fnSpec struct {
	min, max int       // max < 0: no limit
	args     []argKind // per argument; the last one repeats
	f        func(c *ctx, a []Value) Value
	lazy     func(c *ctx, a []*node) Value // gets the argument nodes instead
	noLift   bool                          // takes arrays in aVal places itself
	rules    argRules                      // how Excel reads its arguments, where that is not the usual (see rules.go)
	packed   uint8                         // toolpak: the arguments it is strict about, a bit each
}

func (s *fnSpec) kind(i int) argKind {
	if len(s.args) == 0 {
		return aVal
	}
	if i < len(s.args) {
		return s.args[i]
	}
	return s.args[len(s.args)-1]
}

var fns = map[string]*fnSpec{}

func reg(names string, s *fnSpec) {
	for _, n := range strings.Fields(names) {
		fns[n] = s
	}
}

// Has reports whether the engine computes a function.
func Has(name string) bool {
	_, ok := fns[strings.ToUpper(name)]
	return ok
}

// call is a function's result. A span it leaves where one value is read goes
// no further, whichever function it is.
func (c *ctx) call(n *node) Value {
	v := c.called(n)
	if c.weigh(v); c.stopped() && c.depth > 0 {
		return c.halted()
	}
	if c.whole != nil && c.whole.spans && strays(v) {
		return c.unfollowed()
	}
	return v
}

func (c *ctx) called(n *node) Value {
	// LET(sum,5,SUM(1,2)) is 3: a function of Excel goes before a name of LET.
	if v, ok := c.locals[n.str]; ok && (n.param || !formula.IsFunction(n.str)) {
		return c.invoke(v, n.args)
	}
	s := fns[n.str]
	if s == nil {
		switch {
		case formula.IsFunction(n.str):
			return c.fail(unsupported(n.str + " is not supported by the sheets calculator"))
		case c.hasName(n.str):
			return c.invoke(c.name(&node{kind: nName, str: n.str}), n.args)
		}
		// A function Excel does not have: #NAME?, as there.
		return errv(ErrName)
	}
	if len(n.args) < s.min || s.max >= 0 && len(n.args) > s.max {
		return errv(ErrValue)
	}
	if s.lazy != nil {
		return c.narrowed(s, s.lazy(c, n.args))
	}
	if n.str == "SUMPRODUCT" || n.str == "SUM" {
		if v, ok := c.product(n); ok {
			return v
		}
	}
	if v, ok := c.narrowly(n); ok {
		return c.known(v)
	}
	place := c // where the result goes
	if c.over && n.str != "ROW" && n.str != "COLUMN" {
		c = c.at(false, false) // see plain.go
	}
	vals := make([]Value, len(n.args))
	lift := false
	listed := false // the first is an array, if of one value
	for i, a := range n.args {
		if a.kind == nMissing {
			if vals[i] = s.omitted(i); vals[i].Kind == Error {
				return vals[i]
			}
			continue
		}
		if s.rules&offsets != 0 && a.excels("OFFSET") {
			if v := c.offsets(a); v.Kind == Array {
				vals[i], lift = v, true
				continue
			}
		}
		switch s.kind(i) {
		case aArr:
			if s.rules&crossesPlain != 0 && !c.array {
				if a.excels("IF") || a.excels("CHOOSE") || a.excels("IFERROR") || a.excels("IFNA") {
					// SUM(IF({1;1;1},A1:A3)) reads the range whole, and
					// SUM(TRANSPOSE(IF({1;1;1},A1:A3))) does not.
					return c.fail(unsupported("how Excel reads " + a.str + " inside TRANSPOSE in a formula that is no array formula is not known"))
				}
				d := c.at(false, false)
				if vals[i] = d.eval(a); vals[i].Kind == Ref {
					vals[i] = d.scalar(vals[i])
				}
				continue
			}
			vals[i] = c.child(true).eval(a)
		case aRef:
			if s.rules&oneValueSlot != 0 || s.rules&criteria != 0 && isCriterion(n.str, i) {
				vals[i] = c.criterion(n.str, a)
			} else {
				vals[i] = c.taken(n.str, a).eval(a)
			}
			if s.rules&wantsTable != 0 {
				if v, bad := c.noTable(vals[i], a); bad {
					if vals[0].Kind == Error {
						return vals[0]
					}
					if vals[0].Kind == Array && v.Kind == Error && v.Str != ErrUnsupported {
						out := c.newArr(vals[0].Arr.Rows, vals[0].Arr.Cols)
						for k, x := range vals[0].Arr.V {
							if out.V[k] = v; x.Kind == Error {
								out.V[k] = x
							}
						}
						return arrOf(out)
					}
					return v
				}
			}
		default:
			if s.rules&seeksOne != 0 && c.plain() {
				if v := c.child(false).eval(a); n.str == "XLOOKUP" && i == 3 && isMulti(v) && v.Kind == Ref && c.within {
					// TEXTJOIN(",",TRUE,XLOOKUP(9,A1:A8,B1:B8,C1:C3)) is not
					// #VALUE!; what it is was not asked further.
					vals[i] = unsupported("a range for XLOOKUP to give where it finds nothing is not supported within a formula that is no array formula")
					continue
				}
				if vals[i] = c.sought(n.str, i, a); isMulti(vals[i]) {
					lift = true
				}
				continue
			}
			v := c.operand(a)
			listed = listed || i == 0 && v.Kind == Array
			if s.packed&(1<<i) != 0 && v.Kind == Ref {
				if isMulti(v) {
					return errv(ErrValue) // =EDATE(A1:A4,1): see toolpak
				}
			}
			if !s.noLift && c.lifts(v) {
				// XLOOKUP(5,A1:A8,B1:B8,C1:C3) gives one value, or C1:C3.
				lift = lift || n.str != "XLOOKUP" || i != 3
				vals[i] = v
			} else {
				vals[i] = c.scalar(v)
			}
		}
		// What IF leaves out counts as left out: PRODUCT(IF(TRUE,,1),5) is 5,
		// and SUMPRODUCT(IF(TRUE,,1),5) is #VALUE!.
		if vals[i].Kind == Empty && (s.rules&emptyRefused != 0 || n.str == "PRODUCT") {
			if vals[i] = s.omitted(i); vals[i].Kind == Error {
				return vals[i]
			}
		}
	}
	for i, v := range vals {
		if n.str == "XLOOKUP" && i == 3 {
			continue // it counts only where nothing is found
		}
		if v.Kind == Error && (v.Str == ErrUnsupported || v.Str == ErrCycle) {
			return c.fail(v)
		}
		if v.Kind == Error && s.rules&errorsWhole != 0 {
			return v
		}
	}
	c.weigh(vals...)
	if setFns[n.str] && stdslices.ContainsFunc(vals, func(v Value) bool { return v.Kind == Func }) {
		return errv(ErrValue) // SUM(LAMBDA(x,x))
	}
	if c.plain() && !place.within && (n.str == "N" || n.str == "T") && vals[0].Kind == Array && dereferenced(n) {
		return errv(ErrValue) // see plain.go
	}
	if v, done := c.severalAreas(s, n.str, &vals); done {
		return place.narrowed(s, c.known(v))
	}
	if v, done := c.externalCall(n.str, vals, lift); done {
		return v
	}
	if v, done := c.settle(s, n.str, vals); done {
		return place.narrowed(s, c.known(v))
	}
	if lift && c.plain() && (n.str == "TAKE" || n.str == "DROP") {
		return c.fail(unsupported("how " + n.str + " reads several sizes in a formula that is no array formula is not known"))
	}
	if lift && (n.str == "VLOOKUP" || n.str == "HLOOKUP") {
		if v, one := c.columns(s, vals, listed, n.str == "VLOOKUP"); one {
			return c.known(v)
		}
		lift = c.lifts(vals[0]) || c.lifts(vals[2]) || len(vals) > 3 && c.lifts(vals[3])
	}
	if lift {
		v := c.liftCall(s, n, vals)
		if s.rules&seeksOne != 0 && c.plain() && !v.Arr.has(func(x Value) bool { return x.Kind != Error || x.Str != ErrNA }) {
			v = errv(ErrNA) // not found, so no columns either: COLUMNS(VLOOKUP(99,A1:G8,{1,7},FALSE))
		}
		return place.narrowed(s, v)
	}
	v := c.known(c.applied(s, n.str, vals))
	if n.str == "OFFSET" && v.Kind != Error && stdslices.ContainsFunc(n.args[1:], c.oneArray) {
		// SUM(1*OFFSET(A1,SORT(2),0)) is #VALUE!, and in a plain formula
		// SUMPRODUCT(OFFSET(A1,TAKE({1;2},1),0,2)) is 0: an array of one counts.
		return c.fail(unsupported("OFFSET by an array of one value is not supported"))
	}
	return place.narrowed(s, v)
}

// known passes a function's result on, noting it when it is unknown.
func (c *ctx) known(v Value) Value {
	if v.Kind == Text {
		c.e.space.addText(len(v.Str))
	}
	if v.Kind == Error && v.Str == ErrUnsupported {
		return c.fail(v)
	}
	return v
}

// liftCall applies a function element by element over the arrays given
// in its single-value places.
func (c *ctx) liftCall(s *fnSpec, n *node, vals []Value) Value {
	arrs := make([]*Arr, len(vals))
	ends := make([]**Arr, len(vals))
	rows, cols := 1, 1
	for i, v := range vals {
		if ends[i] = &arrs[i]; s.kind(i) == aVal && c.lifts(v) || v.Kind == Array && s.rules&offsets != 0 && refs(v.Arr) {
			arrs[i] = c.spread(v)
		}
	}
	full, ok := c.align(ends...)
	if !ok {
		return c.unfollowed()
	}
	for _, a := range arrs {
		if a != nil {
			rows, cols = max(rows, a.Rows), max(cols, a.Cols)
		}
	}
	out := c.newArr(rows, cols)
	args := make([]Value, len(vals))
	for i := 0; i < rows; i++ {
		for j := 0; j < cols; j++ {
			for k, v := range vals {
				if arrs[k] != nil {
					args[k] = pick(arrs[k], i, j)
				} else {
					args[k] = v
				}
			}
			if stdslices.ContainsFunc(args, isSpan) {
				out.V[i*cols+j] = spanCall(n.str, args)
				continue
			}
			r := c.known(s.apply(c, args))
			if r.Kind == Array && len(r.Arr.V) > 0 {
				r = r.Arr.V[0] // an array in an array is its first value
			}
			if r.Kind == Ref && (n.str == "XLOOKUP" || n.str == "TAKE" || n.str == "DROP" || n.str == "INDEX" && !c.plain()) {
				// Of each row found, its first cell.
				a := r.Ref.Areas[0]
				r = c.cell(r.Ref.Sheet, a.R1, a.C1)
			}
			if n.str == "INDEX" && c.plain() && r.Kind == Ref {
				r = c.child(false).scalar(r)
			}
			out.V[i*cols+j] = r
		}
	}
	return arrOf(tailed(out, full))
}

// fail records that the formula met something the engine cannot compute;
// the formula's result is then unknown, whatever wraps it.
func (c *ctx) fail(v Value) Value {
	if c.failed != nil && *c.failed == nil {
		x := v
		*c.failed = &x
	}
	return v
}

// ---- argument helpers ----

func opt(a []Value, i int) (Value, bool) {
	if i >= len(a) || isMissing(a[i]) {
		return Value{}, false
	}
	return a[i], true
}

// numArg reads argument i as a number; def when left out.
func numArg(a []Value, i int, def float64) (float64, *Value) {
	v, ok := opt(a, i)
	if !ok {
		return def, nil
	}
	return toNumber(v)
}

func textArg(a []Value, i int, def string) (string, *Value) {
	v, ok := opt(a, i)
	if !ok {
		return def, nil
	}
	return toText(v)
}

func boolArg(a []Value, i int, def bool) (bool, *Value) {
	v, ok := opt(a, i)
	if !ok {
		return def, nil
	}
	return toBool(v)
}

// fn1 makes a function of one number.
func fn1(f func(x float64) Value) *fnSpec {
	return &fnSpec{min: 1, max: 1, f: func(c *ctx, a []Value) Value {
		x, err := toNumber(a[0])
		if err != nil {
			return *err
		}
		return f(x)
	}}
}

// fn2 makes a function of two numbers, the second optional (def).
func fn2(min int, def float64, f func(x, y float64) Value) *fnSpec {
	return &fnSpec{min: min, max: 2, f: func(c *ctx, a []Value) Value {
		x, err := toNumber(a[0])
		if err != nil {
			return *err
		}
		y, err := numArg(a, 1, def)
		if err != nil {
			return *err
		}
		return f(x, y)
	}}
}

// ---- logical and information functions ----

func init() {
	reg("IF", &fnSpec{min: 1, max: 3, lazy: lazyIf})
	reg("IFERROR", &fnSpec{min: 2, max: 2, lazy: func(c *ctx, a []*node) Value { return lazyIfError(c, a, false) }})
	reg("IFNA", &fnSpec{min: 2, max: 2, lazy: func(c *ctx, a []*node) Value { return lazyIfError(c, a, true) }})
	reg("IFS", &fnSpec{min: 2, max: -1, lazy: lazyIfs})
	reg("CHOOSE", &fnSpec{min: 2, max: -1, lazy: lazyChoose})
	reg("SWITCH", &fnSpec{min: 3, max: -1, lazy: lazySwitch})
	reg("LET", &fnSpec{min: 3, max: -1, lazy: lazyLet})
	reg("AND", &fnSpec{min: 1, max: -1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value { return logic(c, a, "and") }})
	reg("OR", &fnSpec{min: 1, max: -1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value { return logic(c, a, "or") }})
	reg("XOR", &fnSpec{min: 1, max: -1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value { return logic(c, a, "xor") }})
	reg("NOT", &fnSpec{min: 1, max: 1, f: func(c *ctx, a []Value) Value {
		b, err := toBool(a[0])
		if err != nil {
			return *err
		}
		return boolean(!b)
	}})
	reg("TRUE", &fnSpec{min: 0, max: 0, f: func(*ctx, []Value) Value { return boolean(true) }})
	reg("FALSE", &fnSpec{min: 0, max: 0, f: func(*ctx, []Value) Value { return boolean(false) }})
	reg("NA", &fnSpec{min: 0, max: 0, f: func(*ctx, []Value) Value { return errv(ErrNA) }})
	is := func(test func(v Value) bool) *fnSpec {
		return &fnSpec{min: 1, max: 1, f: func(c *ctx, a []Value) Value { return boolean(test(a[0])) }}
	}
	reg("ISBLANK", is(func(v Value) bool { return v.Kind == Empty }))
	reg("ISNUMBER", is(func(v Value) bool { return v.Kind == Number }))
	reg("ISTEXT", is(func(v Value) bool { return v.Kind == Text }))
	reg("ISNONTEXT", is(func(v Value) bool { return v.Kind != Text }))
	reg("ISLOGICAL", is(func(v Value) bool { return v.Kind == Bool }))
	reg("ISERROR", is(func(v Value) bool { return v.Kind == Error }))
	reg("ISERR", is(func(v Value) bool { return v.Kind == Error && v.Str != ErrNA }))
	reg("ISNA", is(func(v Value) bool { return v.Kind == Error && v.Str == ErrNA }))
	reg("ISEVEN", &fnSpec{min: 1, max: 1, f: func(c *ctx, a []Value) Value { return parity(a[0], 0) }})
	reg("ISODD", &fnSpec{min: 1, max: 1, f: func(c *ctx, a []Value) Value { return parity(a[0], 1) }})
	reg("ISREF", &fnSpec{min: 1, max: 1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value { return boolean(a[0].Kind == Ref) }})
	reg("ISFORMULA", &fnSpec{min: 1, max: 1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value {
		if a[0].Kind != Ref {
			return errv(ErrValue)
		}
		ar := a[0].Ref.Areas[0]
		if c.arr && len(a[0].Ref.Areas) > 1 && a[0].Ref.Areas[0] != (Area{R1: ar.R1, C1: ar.C1, R2: ar.R1, C2: ar.C1}) {
			// Excel answers {FALSE;FALSE;FALSE} for (A1:A3,G1:G3): of which
			// area is not known.
			return c.fail(unsupported("ISFORMULA of several areas in an array formula is not supported"))
		}
		has := func(r, col int) Value {
			return boolean(c.e.formulaIn(a[0].Ref.Sheet, r, col) != "")
		}
		if c.arr && len(a[0].Ref.Areas) == 1 && isMulti(a[0]) {
			x := c.spread(a[0])
			out := c.newArr(x.Rows, x.Cols)
			for i := range out.V {
				out.V[i] = has(ar.R1+i/out.Cols, ar.C1+i%out.Cols)
			}
			return arrOf(tailed(out, x.Full))
		}
		return has(ar.R1, ar.C1)
	}})
	reg("ERROR.TYPE", &fnSpec{min: 1, max: 1, f: func(c *ctx, a []Value) Value {
		if a[0].Kind != Error {
			return errv(ErrNA)
		}
		for i, code := range []string{ErrNull, ErrDiv0, ErrValue, ErrRef, ErrName, ErrNum, ErrNA, "#GETTING_DATA", ErrSpill} {
			if a[0].Str == code {
				return num(float64(i + 1))
			}
		}
		if a[0].Str == ErrCalc {
			return num(14)
		}
		return errv(ErrNA)
	}})
	// N and T of a range take its first cell, in a formula of any kind:
	// N(B1:B8) is N(B1). An array they go through.
	first := func(f func(v Value) Value) *fnSpec {
		return &fnSpec{min: 1, max: 1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value {
			v := a[0]
			switch v.Kind {
			case Ref:
				ar := v.Ref.Areas[0]
				return f(c.cell(v.Ref.Sheet, ar.R1, ar.C1))
			case Array:
				out := c.newArr(v.Arr.Rows, v.Arr.Cols)
				for i, x := range v.Arr.V {
					out.V[i] = f(x)
				}
				return arrOf(tailed(out, v.Arr.Full))
			}
			return f(v)
		}}
	}
	reg("N", first(func(v Value) Value {
		switch v.Kind {
		case Number, Error:
			return v
		case Bool:
			return num(b2f(v.Bool))
		}
		return num(0)
	}))
	reg("T", first(func(v Value) Value {
		switch v.Kind {
		case Text, Error:
			return v
		}
		return str("")
	}))
	// TYPE of a range is 64 in an array formula. In a plain one the range
	// is the cell beside the formula, or #VALUE!, whose type is 16.
	reg("TYPE", &fnSpec{min: 1, max: 1, noLift: true, args: []argKind{aRef}, rules: oneValueSlot, f: func(c *ctx, a []Value) Value {
		v := a[0]
		if v.Kind == Func {
			return num(128)
		}
		if v.Kind == Array && c.within || c.lifts(v) && (v.Kind == Array || len(v.Ref.Areas) == 1) {
			return num(64)
		}
		v = c.child(false).scalar(v)
		switch v.Kind {
		case Text:
			return num(2)
		case Bool:
			return num(4)
		case Error:
			return num(16)
		}
		return num(1)
	}})
	// ANCHORARRAY(D2), written D2#: the range D2's dynamic array fills.
	reg("ANCHORARRAY", &fnSpec{min: 1, max: 1, lazy: func(c *ctx, a []*node) Value {
		return c.spillOf(c.own(c.eval(a[0])))
	}})
	reg("SINGLE", &fnSpec{min: 1, max: 1, lazy: func(c *ctx, a []*node) Value {
		return c.child(false).scalar(c.eval(a[0]))
	}})
	reg("ROW", &fnSpec{min: 0, max: 1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value { return rowCol(c, a, true) }})
	reg("COLUMN", &fnSpec{min: 0, max: 1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value { return rowCol(c, a, false) }})
	reg("ROWS", &fnSpec{min: 1, max: 1, args: []argKind{aArr}, f: func(c *ctx, a []Value) Value { return dims(c, a[0], true) }})
	reg("COLUMNS", &fnSpec{min: 1, max: 1, args: []argKind{aArr}, f: func(c *ctx, a []Value) Value { return dims(c, a[0], false) }})
}

// spillOf is the range the dynamic array in a cell fills.
func (c *ctx) spillOf(v Value) Value {
	if v.Kind != Ref || len(v.Ref.Areas) != 1 {
		return errv(ErrRef)
	}
	at := v.Ref.Areas[0]
	ab, ok := c.e.book.(ArrayBook)
	if !ok {
		return errv(ErrRef)
	}
	ar, ac, fill, ok := ab.ArrayAt(v.Ref.Sheet, at.R1, at.C1)
	if !ok || ar != at.R1 || ac != at.C1 {
		return errv(ErrRef) // not a dynamic array's cell
	}
	c.e.Compute(v.Ref.Sheet, ar, ac)
	return Value{Kind: Ref, Ref: &RefV{Sheet: v.Ref.Sheet, Areas: []Area{fill}}}
}

func parity(v Value, want int) Value {
	x, err := toNumber(v)
	if err != nil {
		return *err
	}
	return boolean(math.Abs(math.Mod(math.Trunc(x), 2)) == float64(want))
}

func rowCol(c *ctx, a []Value, row bool) Value {
	if len(a) == 0 || isMissing(a[0]) {
		r, col := c.here()
		if row {
			return num(float64(r))
		}
		return num(float64(col))
	}
	v := a[0]
	if v.Kind == Error {
		return v
	}
	if v.Kind == Array {
		// Values, not references (IF over a range in an array formula):
		// element by element, an error stays itself and anything else is
		// #VALUE!, as Excel gives (MATCH(3,ERROR.TYPE(COLUMN(IF(...))),0)
		// finds the first cell the IF kept).
		out := c.newArr(v.Arr.Rows, v.Arr.Cols)
		for i, x := range v.Arr.V {
			switch {
			case x.Kind == Error:
				out.V[i] = x
			case x.Kind == Ref && len(x.Ref.Areas) == 1 && row:
				out.V[i] = num(float64(x.Ref.Areas[0].R1))
			case x.Kind == Ref && len(x.Ref.Areas) == 1:
				out.V[i] = num(float64(x.Ref.Areas[0].C1))
			default:
				out.V[i] = errv(ErrValue)
			}
		}
		return arrOf(tailed(out, v.Arr.Full))
	}
	if v.Kind != Ref {
		return errv(ErrValue)
	}
	ar := v.Ref.Areas[0]
	n := ar.Rows()
	if !row {
		n = ar.Cols()
	}
	if c.arr && n > 1 {
		// ROW(A1:A5) evaluated as an array: each row's number.
		var out *Arr
		if row && c.wholeRef(v) {
			// From the last filled row on, a span.
			rows := max(c.lastRow(v.Ref.Sheet)+2-ar.R1, 1)
			out = tailed(c.newArr(rows, 1), n)
			c.whole.spans = true
			out.V[rows-1] = span2(float64(ar.R1+rows-1), float64(ar.R2))
			n = rows - 1
		} else if row {
			out = c.newArr(n, 1)
		} else {
			out = c.newArr(1, n)
		}
		for i := 0; i < n; i++ {
			if row {
				out.V[i] = num(float64(ar.R1 + i))
			} else {
				out.V[i] = num(float64(ar.C1 + i))
			}
		}
		return arrOf(out)
	}
	if row {
		return num(float64(ar.R1))
	}
	return num(float64(ar.C1))
}

func dims(c *ctx, v Value, rows bool) Value {
	switch v.Kind {
	case Error:
		return v
	case Ref:
		if len(v.Ref.Areas) != 1 {
			return errv(ErrRef)
		}
		if rows {
			return num(float64(v.Ref.Areas[0].Rows()))
		}
		return num(float64(v.Ref.Areas[0].Cols()))
	case Array:
		if rows {
			return num(float64(v.Arr.height()))
		}
		return num(float64(v.Arr.Cols))
	}
	return num(1)
}

func lazyIf(c *ctx, a []*node) Value {
	cond := c.tested(a[0])
	if c.lifts(cond) {
		ca := c.spread(cond)
		var ta, fa choice
		if len(a) > 1 {
			ta = c.choice(a[1], false)
		}
		if len(a) > 2 {
			fa = c.choice(a[2], false)
		}
		full, ok := c.align(&ca, &ta.Arr, &fa.Arr)
		if !ok {
			return c.unfollowed()
		}
		rows, cols := ca.Rows, ca.Cols
		for _, x := range []*Arr{ta.Arr, fa.Arr} {
			if x != nil {
				rows, cols = max(rows, x.Rows), max(cols, x.Cols)
			}
		}
		out := c.newArr(rows, cols)
		for i := 0; i < rows; i++ {
			for j := 0; j < cols; j++ {
				cv := c.noSpan(pick(ca, i, j))
				var r Value
				if cv.Kind == Error {
					r = cv
				} else if b, err := toBool(cv); err != nil {
					r = *err
				} else if b {
					r = num(0)
					if ta.Arr != nil {
						r = ta.pick(c, i, j)
					}
				} else {
					r = boolean(false)
					if fa.Arr != nil {
						r = fa.pick(c, i, j)
					}
				}
				out.V[i*cols+j] = blankZero(r) // =IF({1;0},D1:D2)&"|" is "0|" for a blank
			}
		}
		return arrOf(tailed(out, full))
	}
	cv := c.scalar(cond)
	if cv.Kind == Error {
		return cv
	}
	b, err := toBool(cv)
	if err != nil {
		return *err
	}
	if b {
		if len(a) < 2 {
			return boolean(true)
		}
		return c.branch(a[1])
	}
	if len(a) < 3 {
		return boolean(false)
	}
	return c.branch(a[2])
}

// branch evaluates an argument that a function returns as is. One left out
// is a blank (IF(TRUE,,1)&"|" is "|", and it shows as 0), but in IFS and
// SWITCH it is 0 (IFS(TRUE,)&"|" is "0|"): see branchZero.
func (c *ctx) branch(n *node) Value {
	if n.kind == nMissing {
		return Value{}
	}
	return c.chosen(false).eval(n)
}

func (c *ctx) branchZero(n *node) Value {
	if n.kind == nMissing {
		return num(0)
	}
	return c.chosen(true).eval(n)
}

func lazyIfError(c *ctx, a []*node, onlyNA bool) Value {
	v := c.tested(a[0])
	catches := func(x Value) bool {
		return x.Kind == Error && x.Str != ErrUnsupported && x.Str != ErrCycle && (!onlyNA || x.Str == ErrNA)
	}
	if c.plain() && !c.arr {
		if v = c.scalar(v); catches(v) { // one value: see plain.go
			v = c.scalar(c.branch(a[1]))
		}
		return v
	}
	if c.lifts(v) {
		// Both spread: IFERROR(C1:C3,{1,2}) has two columns.
		va, alt := c.spread(v), c.choice(a[1], false)
		full, ok := c.align(&va, &alt.Arr)
		if !ok {
			return c.unfollowed()
		}
		rows, cols := max(va.Rows, alt.Rows), max(va.Cols, alt.Cols)
		out := c.newArr(rows, cols)
		for i := range out.V {
			x := pick(va, i/cols, i%cols)
			if _, _, ok := x.bounds(); isSpan(x) && !ok {
				x = c.unfollowed() // it may be an error in places
			}
			if !isSpan(x) && catches(x) {
				x = alt.pick(c, i/cols, i%cols)
			}
			out.V[i] = blankZero(x)
		}
		return arrOf(tailed(out, full))
	}
	s := c.scalar(v)
	if catches(s) {
		return c.branch(a[1])
	}
	if c.array && s.Kind != Error && c.oneArray(a[0]) && !oneValue(a[1]) && isMulti(c.child(true).eval(a[1])) {
		// An array of one spreads over what stands in for an error, and one
		// value does not: IFERROR(INDEX({1;2;3},2),G1:G3) is three values.
		return c.fail(unsupported("whether the first value of IFERROR or IFNA is an array of one is not known"))
	}
	return s // a blank stays one: IFERROR(D1,"none")&"|" is "|"
}

// choice is an argument a function gives back for some elements of an array:
// IFERROR's second, the values of IF, IFS, CHOOSE and SWITCH. All are worked
// out, since the largest gives the result its size; one that cannot be known
// counts only where an element takes it, if at least its size is.
type choice struct {
	*Arr
	failed *Value
}

func (c *ctx) choice(n *node, zero bool) choice {
	d, ch := *c.chosen(zero), choice{}
	d.failed = &ch.failed
	v := Value{}
	if zero {
		v = d.branchZero(n)
	} else {
		v = d.branch(n)
	}
	if v.Kind == Ref && c.plain() && !d.direct {
		v = d.scalar(v)
	}
	ch.Arr = d.spread(v)
	if ch.failed != nil {
		if !oneValue(n) {
			c.fail(*ch.failed)
		}
		ch.Arr = c.newArr(1, 1)
	}
	return choice{ch.Arr, ch.failed}
}

func (ch choice) pick(c *ctx, i, j int) Value {
	if ch.failed != nil {
		return c.fail(*ch.failed)
	}
	return pick(ch.Arr, i, j)
}

// oneValue tells whether a formula is sure to give a single value, whatever
// that is.
func oneValue(n *node) bool {
	args := n.args
	switch n.kind {
	case nValue:
		return n.val.Kind != Array && n.val.Kind != Ref
	case nNum, nStr, nBool, nErr, nMissing:
		return true
	case nRef:
		return n.area.R1 == n.area.R2 && n.area.C1 == n.area.C2
	case nUnary, nPercent:
	case nBinary:
		if n.str == ":" || n.str == " " {
			return false
		}
	case nCall:
		s := fns[n.str]
		switch n.str {
		case "SUM", "SUMPRODUCT", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX", "CONCAT", "MATCH", "VLOOKUP", "HLOOKUP":
			// Their ranges they reduce to one value.
			args = nil
			for i, a := range n.args {
				if s.kind(i) == aVal {
					args = append(args, a)
				}
			}
		case "INDEX", "SEQUENCE", "TEXTSPLIT", "INDIRECT", "OFFSET", "LET", "ANCHORARRAY", "HSTACK", "VSTACK", "CHOOSECOLS", "CHOOSEROWS", "FREQUENCY":
			return false
		}
		if s == nil {
			return false
		}
	default:
		return false
	}
	return !stdslices.ContainsFunc(args, func(a *node) bool { return !oneValue(a) })
}

// oneArray tells whether a formula that gives one value may give it as an
// array of one, which spreads over what stands beside it and which OFFSET takes
// for several offsets: INDEX({1;2;3},2), SORT(2), {5}.
func (c *ctx) oneArray(n *node) bool {
	switch n.kind {
	case nName:
		return c.ones[strings.ToUpper(n.str)]
	case nArray:
		return n.arr.Rows == 1 && n.arr.Cols == 1
	case nCall:
		s := fns[n.str]
		switch n.str {
		case "INDEX":
			// Of a range a cell, and of an array of one its value.
			return len(n.args) > 0 && n.args[0].kind != nRef && !(n.args[0].kind == nName && c.ones[strings.ToUpper(n.args[0].str)])
		case "TAKE", "DROP", "CHOOSEROWS", "CHOOSECOLS", "TOCOL", "TOROW", "EXPAND":
			return len(n.args) > 0 && n.args[0].kind != nRef // of a range, a cell
		case "SORT", "SORTBY", "UNIQUE", "FILTER", "SEQUENCE", "TRANSPOSE", "TEXTSPLIT", "HSTACK", "VSTACK", "WRAPROWS", "WRAPCOLS":
			return true
		case "XLOOKUP", "XMATCH", "MATCH", "VLOOKUP", "HLOOKUP":
			return len(n.args) > 0 && c.oneArray(n.args[0])
		case "LET":
			d := *c
			d.ones = maps.Clone(c.ones)
			for i := 0; i+1 < len(n.args); i += 2 {
				d.bindOne(n.args[i], n.args[i+1])
			}
			return len(n.args) > 0 && d.oneArray(n.args[len(n.args)-1])
		}
		for i, a := range n.args {
			if (s == nil || s.kind(i) == aVal) && c.oneArray(a) {
				return true // elsewhere it is read whole, as SUM reads it
			}
		}
		return false
	}
	return stdslices.ContainsFunc(n.args, c.oneArray)
}

// bindOne notes whether what LET names may be an array of one.
func (c *ctx) bindOne(name, value *node) {
	one := c.oneArray(value)
	if c.ones == nil {
		c.ones = map[string]bool{}
	}
	c.ones[strings.ToUpper(name.str)] = one
}

func lazyIfs(c *ctx, a []*node) Value {
	if len(a)%2 != 0 {
		return errv(ErrValue)
	}
	for i := 0; i < len(a); i += 2 {
		v := c.tested(a[i])
		if c.lifts(v) {
			// Over an array, condition by condition for each element,
			// as Excel lifts IFS.
			return ifsArray(c, a)
		}
		cv := c.scalar(v)
		if cv.Kind == Error {
			return cv
		}
		b, err := toBool(cv)
		if err != nil {
			return *err
		}
		if b {
			return c.branchZero(a[i+1])
		}
	}
	return errv(ErrNA)
}

// ifsArray is IFS where a condition is an array: each element takes the
// value of the first condition true there.
func ifsArray(c *ctx, a []*node) Value {
	conds, vals := make([]*Arr, len(a)/2), make([]choice, len(a)/2)
	rows, cols := 1, 1
	var ends []**Arr
	for k := range conds {
		conds[k] = c.spread(c.tested(a[2*k]))
		vals[k] = c.choice(a[2*k+1], true)
		ends = append(ends, &conds[k], &vals[k].Arr)
	}
	full, ok := c.align(ends...)
	if !ok {
		return c.unfollowed()
	}
	for k := range conds {
		for _, x := range []*Arr{conds[k], vals[k].Arr} {
			rows, cols = max(rows, x.Rows), max(cols, x.Cols)
		}
	}
	out := c.newArr(rows, cols)
	for i := 0; i < rows; i++ {
		for j := 0; j < cols; j++ {
			r := errv(ErrNA)
			for k := range conds {
				cv := c.noSpan(pick(conds[k], i, j))
				if cv.Kind == Error {
					r = cv
					break
				}
				b, err := toBool(cv)
				if err != nil {
					r = *err
					break
				}
				if b {
					r = vals[k].pick(c, i, j)
					break
				}
			}
			out.V[i*cols+j] = blankZero(r)
		}
	}
	return arrOf(tailed(out, full))
}

func lazyChoose(c *ctx, a []*node) Value {
	iv := c.tested(a[0])
	if c.lifts(iv) {
		// Every choice spreads with the index: CHOOSE({1,2},A1:A3,G1:G3)
		// is the two columns side by side.
		ia := c.spread(iv)
		choices := make([]choice, len(a))
		ends := []**Arr{&ia}
		for i := range a[1:] {
			choices[i+1] = c.choice(a[i+1], false)
			ends = append(ends, &choices[i+1].Arr)
		}
		full, ok := c.align(ends...)
		if !ok {
			return c.unfollowed()
		}
		rows, cols := ia.Rows, ia.Cols
		for i := range a[1:] {
			rows, cols = max(rows, choices[i+1].Rows), max(cols, choices[i+1].Cols)
		}
		out := c.newArr(rows, cols)
		for k := range out.V {
			n, err := toNumber(c.noSpan(pick(ia, k/cols, k%cols)))
			if err != nil {
				out.V[k] = *err
			} else if i := int(n); i < 1 || i >= len(a) {
				out.V[k] = errv(ErrValue)
			} else {
				out.V[k] = blankZero(choices[i].pick(c, k/cols, k%cols))
			}
		}
		return arrOf(tailed(out, full))
	}
	n, err := toNumber(c.scalar(iv))
	if err != nil {
		return *err
	}
	i := int(n)
	if i < 1 || i >= len(a) {
		return errv(ErrValue)
	}
	return c.branch(a[i])
}

func lazySwitch(c *ctx, a []*node) Value {
	xv := c.tested(a[0])
	if c.lifts(xv) {
		return switchArray(c, a, xv)
	}
	x := c.scalar(xv)
	if x.Kind == Error {
		return x
	}
	rest := a[1:]
	for len(rest) >= 2 {
		vv := c.tested(rest[0])
		if c.lifts(vv) {
			return switchArray(c, a, xv)
		}
		v := c.scalar(vv)
		if v.Kind == Error {
			return v
		}
		switch r, sure := c.e.texts.compare(x, v); {
		case sure == uncertain:
			return c.fail(languageOrder(x.Str, v.Str))
		case r == 0:
			return c.branchZero(rest[1])
		}
		rest = rest[2:]
	}
	if len(rest) == 1 {
		return c.branchZero(rest[0])
	}
	return errv(ErrNA)
}

// switchArray is SWITCH over arrays: each element of the expression is
// matched on its own, as Excel lifts SWITCH.
func switchArray(c *ctx, a []*node, xv Value) Value {
	xa := c.spread(xv)
	var cases []*Arr
	var results []choice
	var other choice
	rest := a[1:]
	for len(rest) >= 2 {
		cases = append(cases, c.spread(c.tested(rest[0])))
		results = append(results, c.choice(rest[1], true))
		rest = rest[2:]
	}
	if len(rest) == 1 {
		other = c.choice(rest[0], true)
	}
	ends := []**Arr{&xa, &other.Arr}
	for k := range cases {
		ends = append(ends, &cases[k], &results[k].Arr)
	}
	full, ok := c.align(ends...)
	if !ok {
		return c.unfollowed()
	}
	rows, cols := xa.Rows, xa.Cols
	if other.Arr != nil {
		rows, cols = max(rows, other.Rows), max(cols, other.Cols)
	}
	for k := range cases {
		for _, x := range []*Arr{cases[k], results[k].Arr} {
			rows, cols = max(rows, x.Rows), max(cols, x.Cols)
		}
	}
	out := c.newArr(rows, cols)
	for i := 0; i < rows; i++ {
		for j := 0; j < cols; j++ {
			x := c.noSpan(pick(xa, i, j))
			r := errv(ErrNA)
			if x.Kind == Error {
				r = x
			} else {
				matched := false
				for k := range cases {
					v := c.noSpan(pick(cases[k], i, j))
					if v.Kind == Error {
						r, matched = v, true
						break
					}
					same, sure := c.e.texts.compare(x, v)
					if sure == uncertain {
						c.fail(languageOrder(x.Str, v.Str))
					}
					if same == 0 {
						r, matched = results[k].pick(c, i, j), true
						break
					}
				}
				if !matched && other.Arr != nil {
					r = other.pick(c, i, j)
				}
			}
			out.V[i*cols+j] = blankZero(r)
		}
	}
	return arrOf(tailed(out, full))
}

func lazyLet(c *ctx, a []*node) Value {
	if len(a)%2 == 0 {
		return errv(ErrValue)
	}
	d := *c.chosen(false)
	d.locals, d.ones = map[string]Value{}, maps.Clone(c.ones)
	for k, v := range c.locals {
		d.locals[k] = v
	}
	d.stack += len(a) / 2
	// A file can supply a formula that could not be typed. Do not
	// silently take the last binding, or count a surrounding LET's.
	seen := map[string]bool{}
	for i := 0; i+1 < len(a); i += 2 {
		if a[i].kind != nName {
			return errv(ErrValue)
		}
		name := strings.ToUpper(a[i].str)
		if seen[name] {
			return c.fail(unsupported("LET defines " + a[i].str + " twice"))
		}
		seen[name] = true
		d.bindOne(a[i], a[i+1])
		d.locals[name] = d.eval(a[i+1])
	}
	return d.eval(a[len(a)-1])
}

// logic is AND, OR and XOR over values and references: logical values
// and numbers count; text and blanks in references are skipped.
func logic(c *ctx, a []Value, op string) Value {
	seen := false
	acc := op == "and"
	trues := 0
	var bad *Value
	for _, v := range a {
		if isMissing(v) {
			continue
		}
		c.each(v, func(x Value, fromRef bool) bool {
			var b bool
			switch x.Kind {
			case Error:
				bad = &x
				return false
			case Bool:
				b = x.Bool
			case Number:
				b = x.Num != 0
			case Text:
				if fromRef {
					return true
				}
				// AND("x",TRUE) is TRUE: a text that says neither is
				// passed over, given directly too.
				t, err := toBool(x)
				if err != nil {
					return true
				}
				b = t
			default:
				if fromRef {
					return true
				}
				b = false
			}
			seen = true
			switch op {
			case "and":
				acc = acc && b
			case "or":
				acc = acc || b
			default:
				if b {
					trues++
				}
			}
			return true
		})
		if bad != nil {
			return *bad
		}
	}
	if !seen {
		return errv(ErrValue)
	}
	if op == "xor" {
		return boolean(trues%2 == 1)
	}
	return boolean(acc)
}

// hasName tells whether the workbook defines a name.
func (c *ctx) hasName(name string) bool {
	_, ok := c.e.book.Name(name, c.sheet)
	return ok
}
