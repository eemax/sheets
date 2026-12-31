package engine

import (
	"maps"
	stdslices "slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Functions as values: LAMBDA, called in place, through a name of LET or
// through one of the workbook, a function given by its name (BYROW(A1:B9,SUM)),
// and the functions that call them: MAP, REDUCE, SCAN, BYROW, BYCOL and
// MAKEARRAY. A cell that ends up with a function shows #CALC!.

// function is what a value of kind Func holds.
type function struct {
	name   string // a function by its name
	params []param
	body   *node
	env    *ctx // where a LAMBDA was written: its cell, and the names it sees
}

type param struct {
	name string
	opt  bool
}

// omitted marks a parameter of a LAMBDA that was left out. It is a blank to
// all but ISOMITTED.
const omitted = "\x00omitted"

// effort is what the LAMBDAs of a formula have done so far.
type effort struct {
	work int
	near bool // they went about as deep as Excel goes
	here int  // how often the formula's own row or column was asked for
}

// here is the formula's row and column, for what hangs on them (see constant).
func (c *ctx) here() (row, col int) {
	if c.calls != nil {
		c.calls.here++
	}
	return c.row, c.col
}

// A LAMBDA may call itself without end, or go through more than fits in memory.
const (
	// stackMost is what Excel holds of the LAMBDAs at work, one within the
	// other: each its parameters and two values more, and each name of a LET.
	// Beyond, the whole formula is #NUM!, whatever would catch the error:
	// IFERROR(CountTo(6000),0). To within a hundred, that is: which of the names
	// around a call count was not asked.
	stackMost, stackNear = 16384, 100
	// helpersMost is how many of MAP and its like may be at work one within the
	// other. In a 21st Excel gives #VALUE!.
	helpersMost = 20
	// nestedMost is how deep formulas may be within each other in all, for the
	// memory it takes.
	nestedMost = 100_000
	// workMost is how many steps the LAMBDAs of one formula take: a part of a
	// formula worked out, or eight values read. It is a few seconds. Where a
	// workbook has several formulas that go beyond, the next get fewer each,
	// down to workLeast, for a column of them not to take hours.
	workMost, workLeast = 4_000_000, 20_000
	// valuesMost is how many values an array made by one holds.
	valuesMost = 1 << 21
)

// spend counts steps, and tells whether the formula may go on.
func (c *ctx) spend(n int) bool {
	if c.stopped() {
		return false
	}
	c.e.tick(1) // even a LAMBDA that reads no cells can take time
	if c.calls.work += n; c.calls.work > max(workLeast, workMost/(1+c.e.runaways*c.e.runaways)) {
		c.e.runaways++
		c.fail(unsupported("it takes more steps than the sheets calculator goes through"))
		return false
	}
	return true
}

// stopped tells whether the formula is unknown already.
func (c *ctx) stopped() bool { return c.failed != nil && *c.failed != nil }

// halted is the value of what was not worked out, for the formula was stopped.
func (c *ctx) halted() Value { return **c.failed }

// counted evaluates a part of a formula in a LAMBDA, counting it.
func (c *ctx) counted(n *node) Value {
	if !c.spend(1) {
		return c.halted()
	}
	if c.e.nested++; c.e.nested > nestedMost {
		c.e.nested--
		return c.fail(unsupported("its LAMBDAs call each other deeper than the sheets calculator goes"))
	}
	v := c.evalNode(n)
	c.e.nested--
	return v
}

// weigh counts the values a function was given or gives.
func (c *ctx) weigh(vals ...Value) {
	if c.depth == 0 && c.calls.work == 0 {
		return
	}
	for _, v := range vals {
		switch v.Kind {
		case Array:
			c.spend(len(v.Arr.V) / 8)
			if len(v.Arr.V) > valuesMost {
				c.fail(unsupported("its LAMBDAs make an array of more values than the sheets calculator holds"))
			}
		case Ref:
			for _, a := range v.Ref.Areas {
				if a.R1 != a.R2 || a.C1 != a.C2 {
					a = c.bounded(v.Ref.Sheet, a)
					c.spend(a.Rows() * a.Cols() / 8)
				}
			}
		}
	}
}

// invoke calls a value with arguments as a formula gives them. One left empty
// counts as left out.
func (c *ctx) invoke(f Value, args []*node) Value {
	before := c.e.space
	d := c.child(!c.plain())
	vals := make([]Value, len(args))
	for i, a := range args {
		if a.kind == nMissing {
			vals[i] = Value{Kind: Empty, Str: omitted}
			continue
		}
		vals[i] = d.eval(a)
	}
	return c.e.afterLambda(before, c.runLambda(f, vals...))
}

// apply calls a function with values. Its body is of the kind of the formula it
// was written in: in a plain one =LAMBDA(x,x*2)(A1:A3) takes the cell of the
// range beside the formula.
func (c *ctx) apply(f Value, args ...Value) Value {
	before := c.e.space
	return c.e.afterLambda(before, c.runLambda(f, args...))
}

func (c *ctx) runLambda(f Value, args ...Value) Value {
	if f.Kind == Ref || f.Kind == Array {
		f = c.child(true).scalar(f)
	}
	switch {
	case f.Kind == Error:
		return f
	case f.Kind != Func || !f.Fn.takes(len(args)):
		return errv(ErrValue)
	case !c.spend(1):
		return c.halted()
	}
	if f.Fn.name != "" {
		n := &node{kind: nCall, str: f.Fn.name, args: make([]*node, len(args))}
		for i, v := range args {
			if n.args[i] = (&node{kind: nValue, val: v}); v.Kind == Empty && v.Str == omitted {
				n.args[i] = &node{kind: nMissing}
			}
		}
		d := *c
		d.arr, d.direct, d.over, d.locals, d.ones = !d.plain(), false, false, nil, nil
		return d.call(n)
	}
	stack := c.stack + len(f.Fn.params) + 2
	switch {
	case stack > stackMost+stackNear:
		return c.fail(errv(ErrNum))
	case stack > stackMost-stackNear:
		c.calls.near = true // unknown, unless it goes on beyond
	}
	d := *f.Fn.env
	d.arr, d.direct, d.within, d.over = !d.plain(), false, true, false
	d.failed, d.calls, d.whole, d.depth = c.failed, c.calls, c.whole, c.depth+1
	d.stack, d.helpers = stack, c.helpers
	d.locals, d.ones = make(map[string]Value, len(f.Fn.env.locals)+len(args)), maps.Clone(f.Fn.env.ones)
	maps.Copy(d.locals, f.Fn.env.locals)
	for i, p := range f.Fn.params {
		v := Value{Kind: Empty, Str: omitted}
		if i < len(args) {
			v = args[i]
		}
		d.locals[p.name] = v
		if d.ones == nil {
			d.ones = map[string]bool{}
		}
		d.ones[p.name] = v.Kind == Array && v.Arr.one()
	}
	return d.eval(f.Fn.body)
}

// takes tells whether a function can be called with n arguments.
func (f *function) takes(n int) bool {
	if f.name != "" {
		s := fns[f.name]
		return s == nil || n >= s.min && (s.max < 0 || n <= s.max)
	}
	least := 0
	for i, p := range f.params {
		if !p.opt {
			least = i + 1
		}
	}
	return n >= least && n <= len(f.params)
}

// source is what MAP and its like go through: the cells of a range, each
// handed on as a reference, or the values of an array.
type source struct {
	rows, cols int
	v          Value
}

// source evaluates an argument to go through; ok is false where the function
// is done, with bad for its result.
func (c *ctx) source(n *node) (s source, bad Value, ok bool) {
	if n.kind == nMissing {
		return s, errv(ErrValue), false
	}
	v := c.child(true).eval(n)
	switch v.Kind {
	case Error:
		return s, v, false
	case Func:
		return s, errv(ErrValue), false
	case Array:
		if v.Arr.Full != 0 {
			return s, c.unfollowed(), false
		}
		return source{v.Arr.Rows, v.Arr.Cols, v}, v, true
	case Ref:
		if len(v.Ref.Areas) != 1 {
			return s, errv(ErrValue), false
		}
		if c.wholeRef(v) {
			return s, c.unfollowed(), false
		}
		return source{v.Ref.Areas[0].Rows(), v.Ref.Areas[0].Cols(), v}, v, true
	}
	return source{1, 1, v}, v, true
}

// at is one element.
func (s source) at(c *ctx, r, col int) Value {
	switch s.v.Kind {
	case Array:
		return s.v.Arr.At(r, col)
	case Ref:
		return s.part(c, r, col, r, col)
	}
	return s.v
}

// part is some of its rows or columns.
func (s source) part(c *ctx, r1, c1, r2, c2 int) Value {
	switch s.v.Kind {
	case Array:
		out := c.newArr(r2-r1+1, c2-c1+1)
		for i := range out.V {
			out.V[i] = s.v.Arr.At(r1+i/out.Cols, c1+i%out.Cols)
		}
		return arrOf(out)
	case Ref:
		a := s.v.Ref.Areas[0]
		return Value{Kind: Ref, Ref: &RefV{Sheet: s.v.Ref.Sheet, Areas: []Area{{a.R1 + r1, a.C1 + c1, a.R1 + r2, a.C1 + c2}}}}
	}
	return s.v
}

// element is what a LAMBDA gave where one value goes; ok is false for several,
// which make the whole result #CALC!.
func (c *ctx) element(v Value) (Value, bool) {
	switch v.Kind {
	case Ref:
		if isMulti(v) {
			return v, false
		}
		x := c.child(true).scalar(v)
		if a := v.Ref.Areas[0]; x.Kind == Empty && c.handing && c.e.beyond(v.Ref.Sheet, a.R1, a.C1) {
			c.fail(unsupported("a LAMBDA that gives a blank cell beyond what its sheet uses, for another function to read, is not supported"))
		}
		return x, true
	case Array:
		if !v.Arr.one() {
			return v, false
		}
		return c.element(v.Arr.V[0])
	}
	return v, true
}

// oneResult keeps only the value going into the output array.
func (c *ctx) oneResult(before formulaSpace, f Value, args ...Value) (Value, bool) {
	v, ok := c.element(c.runLambda(f, args...))
	return c.e.afterLambda(before, v), ok
}

// beyond tells whether a cell lies outside the rows and columns its sheet uses. A blank
// one there, given by a LAMBDA of MAP and its like, makes SUM or MAX over the
// result #N/A in Excel, where one between filled cells is a blank as any. Where
// Excel's used range ends hangs on looks and on what was there once.
func (e *Engine) beyond(sheet string, row, col int) bool {
	if isExternal(sheet) {
		return false
	}
	rows, cols, ok := e.book.Extent(sheet)
	if !ok || row > rows || col > cols {
		return ok
	}
	first := [2]int{1, 1}
	if b, ok := e.book.(StartBook); ok {
		first[0], first[1] = b.Start(sheet)
	}
	return row < first[0] || col < first[1]
}

// callable evaluates the function given to MAP and its like, to be called with
// n arguments; ok is false where it is none, with bad for the result.
func (c *ctx) callable(a *node, n int) (f, bad Value, ok bool) {
	f = c.child(true).eval(a)
	if f.Kind == Error {
		return f, f, false
	}
	if f.Kind != Func || !f.Fn.takes(n) {
		return f, errv(ErrValue), false
	}
	return f, f, true
}

func init() {
	reg("LAMBDA", &fnSpec{min: 1, max: -1, lazy: lazyLambda})
	reg("ISOMITTED", &fnSpec{min: 1, max: 1, lazy: func(c *ctx, a []*node) Value {
		v := c.eval(a[0])
		if v.Kind == Error && v.Str == ErrName {
			return v
		}
		return boolean(v.Kind == Empty && (v.Str == omitted || v.Str == missing))
	}})
	helper := func(name string, min, max int, f func(c *ctx, a []*node) Value) {
		reg(name, &fnSpec{min: min, max: max, args: []argKind{aArr}, lazy: func(c *ctx, a []*node) Value {
			d := *c
			if d.helpers++; d.helpers > helpersMost {
				return c.fail(unsupported("more than 20 of MAP, REDUCE and their like stand one within the other, which Excel refuses"))
			}
			d.handing = c.root == nil || len(c.root.args) == 0 || &c.root.args[0] != &a[0]
			return f(&d, a)
		}})
	}
	helper("MAP", 1, -1, lazyMap)
	helper("REDUCE", 2, 3, func(c *ctx, a []*node) Value { return lazyReduce(c, a, false) })
	helper("SCAN", 2, 3, func(c *ctx, a []*node) Value { return lazyReduce(c, a, true) })
	helper("BYROW", 1, 2, func(c *ctx, a []*node) Value { return lazyBy(c, a, true) })
	helper("BYCOL", 1, 2, func(c *ctx, a []*node) Value { return lazyBy(c, a, false) })
	helper("MAKEARRAY", 3, 3, lazyMakeArray)
}

func lazyLambda(c *ctx, a []*node) Value {
	// It sees the names LET gave before it, not its own.
	env := *c
	env.locals, env.ones = maps.Clone(c.locals), maps.Clone(c.ones)
	f := &function{body: a[len(a)-1], env: &env}
	for _, p := range a[:len(a)-1] {
		if p.kind != nName || p.sheet != "" {
			return errv(ErrValue)
		}
		name := strings.ToUpper(p.str)
		if stdslices.ContainsFunc(f.params, func(q param) bool { return q.name == name }) {
			return errv(ErrValue)
		}
		f.params = append(f.params, param{name, p.opt})
	}
	return Value{Kind: Func, Fn: f}
}

func lazyMap(c *ctx, a []*node) Value {
	n := len(a) - 1
	if n == 0 {
		return errv(ErrValue)
	}
	from, rows, cols := make([]source, n), 0, 0
	for i := range from {
		s, bad, ok := c.source(a[i])
		if !ok {
			return bad
		}
		from[i], rows, cols = s, max(rows, s.rows), max(cols, s.cols)
	}
	f, bad, ok := c.callable(a[n], n)
	if !ok {
		return bad
	}
	out, args := c.sheetful(rows, cols), make([]Value, n)
	if out == nil {
		return c.halted()
	}
	for i := range out.V {
		r, col, short := i/cols, i%cols, false
		for k, s := range from {
			if short = short || r >= s.rows || col >= s.cols; !short {
				args[k] = s.at(c, r, col)
			}
		}
		if out.V[i] = errv(ErrNA); short {
			continue
		}
		if out.V[i], ok = c.oneResult(c.e.space, f, args...); !ok {
			return errv(ErrCalc)
		}
		if c.stopped() {
			return c.halted()
		}
	}
	return arrOf(out)
}

// sheetful makes an array for a function that calls another for each value, or
// nil where it would not fit.
func (c *ctx) sheetful(rows, cols int) *Arr {
	if rows*cols > valuesMost {
		c.fail(unsupported("it makes more values than the sheets calculator holds"))
		return nil
	}
	return c.newArr(rows, cols)
}

// lazyReduce is REDUCE, and SCAN, which gives each step. With no value to
// start from, the first element is it.
func lazyReduce(c *ctx, a []*node, steps bool) Value {
	if len(a) == 2 {
		a = append([]*node{{kind: nMissing}}, a...)
	}
	s, bad, ok := c.source(a[1])
	if !ok {
		return bad
	}
	f, bad, ok := c.callable(a[2], 2)
	if !ok {
		return bad
	}
	var out *Arr
	if steps {
		if out = c.sheetful(s.rows, s.cols); out == nil {
			return c.halted()
		}
	}
	var acc Value
	before := c.e.space
	first := a[0].kind == nMissing
	if !first {
		acc = c.child(true).eval(a[0])
	}
	for i := range s.rows * s.cols {
		x := s.at(c, i/s.cols, i%s.cols)
		if i == 0 && first {
			acc = x
		} else {
			acc = c.e.afterLambda(before, c.runLambda(f, acc, x))
		}
		if c.stopped() {
			return c.halted()
		}
		if steps {
			if out.V[i], ok = c.element(acc); !ok {
				return errv(ErrCalc)
			}
			before = c.e.space // SCAN keeps each step
		}
	}
	if steps {
		return arrOf(out)
	}
	return acc
}

func lazyBy(c *ctx, a []*node, byRow bool) Value {
	s, bad, ok := c.source(a[0])
	if !ok {
		return bad
	}
	if len(a) == 1 {
		return errv(ErrCalc)
	}
	f, bad, ok := c.callable(a[1], 1)
	if !ok {
		return bad
	}
	var out *Arr
	if byRow {
		out = c.newArr(s.rows, 1)
	} else {
		out = c.newArr(1, s.cols)
	}
	for i := range out.V {
		before := c.e.space
		var x Value
		if byRow {
			x = s.part(c, i, 0, i, s.cols-1)
		} else {
			x = s.part(c, 0, i, s.rows-1, i)
		}
		if out.V[i], ok = c.oneResult(before, f, x); !ok {
			return errv(ErrCalc)
		}
		if c.stopped() {
			return c.halted()
		}
	}
	return arrOf(out)
}

func lazyMakeArray(c *ctx, a []*node) Value {
	var size [2]int
	for i := range size {
		size[i] = 1
		if a[i].kind == nMissing {
			continue
		}
		v := c.child(true).eval(a[i])
		if isMulti(v) || v.Kind == Array {
			// MAKEARRAY(A1:A2,2,…) gives two rows of one column.
			return c.fail(unsupported("a size of MAKEARRAY that is several values is not supported"))
		}
		if v.Kind == Ref {
			v = c.child(true).scalar(v)
		}
		n, err := toNumber(v)
		if err != nil {
			return c.known(*err)
		}
		if size[i] = int(n); n < 1 || n != float64(size[i]) {
			return errv(ErrValue)
		}
	}
	if size[0] > maxRows || size[1] > grid.MaxCols {
		return c.fail(unsupported("MAKEARRAY of more rows or columns than a sheet has is not supported"))
	}
	f, bad, ok := c.callable(a[2], 2)
	if !ok {
		return bad
	}
	out := c.sheetful(size[0], size[1])
	if out == nil {
		return c.halted()
	}
	for i := range out.V {
		if out.V[i], ok = c.oneResult(c.e.space, f, num(float64(i/out.Cols+1)), num(float64(i%out.Cols+1))); !ok {
			return errv(ErrCalc)
		}
		if c.stopped() {
			return c.halted()
		}
	}
	return arrOf(out)
}
