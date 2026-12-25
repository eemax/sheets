package engine

import (
	"math"
	stdslices "slices"
	"sort"
	"strconv"
	"strings"
)

// GROUPBY, PIVOTBY and PERCENTOF. Every rule here is one desktop Excel showed in
// the recorded cases (testdata/excel/groupby.txt and pivotby.txt); what was not
// asked is unknown rather than guessed.

// sameness tells which rows of values are one, as UNIQUE and GROUPBY do: a
// blank is a value of its own, beside 0 and "" (it shows as 0), and so is each
// error, and a number to its last bit. Texts are the same as = finds them.
type sameness struct {
	c     *ctx
	maybe map[string]string
}

func (s *sameness) key(vs ...Value) string {
	var b, m strings.Builder
	for _, v := range vs {
		b.WriteByte(byte(v.Kind))
		m.WriteByte(byte(v.Kind))
		switch v.Kind {
		case Number:
			t := strconv.FormatFloat(v.Num+0, 'g', -1, 64)
			b.WriteString(t)
			m.WriteString(t)
		case Text:
			k, l := textKeys(v.Str)
			b.WriteString(k)
			m.WriteString(l)
		default:
			t, _ := toText(v)
			b.WriteString(t + v.Str)
			m.WriteString(t + v.Str)
		}
		b.WriteByte(0)
		m.WriteByte(0)
	}
	k := b.String()
	if was, ok := s.maybe[m.String()]; ok && was != k {
		s.c.fail(unsupported("whether two of its texts are the same depends on the system Excel runs on"))
	}
	if s.maybe == nil {
		s.maybe = map[string]string{}
	}
	s.maybe[m.String()] = k
	return k
}

func init() {
	reg("GROUPBY", &fnSpec{min: 3, max: 8, args: []argKind{aArr}, lazy: lazyGroupBy})
	reg("PIVOTBY", &fnSpec{min: 4, max: 11, args: []argKind{aArr}, lazy: lazyPivotBy})
	reg("PERCENTOF", &fnSpec{min: 2, max: 2, args: []argKind{aRef}, f: percentOf})
}

// percentOf is SUM of the one over SUM of the other. An error among cells or in
// an array is #NUM!, whichever it is.
func percentOf(c *ctx, a []Value) Value {
	var sums [2]float64
	for i, v := range a {
		n, stop := c.sumFor(v)
		if stop != nil {
			return *stop
		}
		sums[i] = n
	}
	if sums[1] == 0 {
		return errv(ErrDiv0)
	}
	return num(flush(sums[0] / sums[1]))
}

// sumFor is one of the sums of PERCENTOF; stop is what it gives instead.
func (c *ctx) sumFor(v Value) (n float64, stop *Value) {
	if v.Kind != Ref && v.Kind != Array {
		return toNumber(v)
	}
	r := c.applied(fns["SUM"], "SUM", []Value{v})
	if v.Kind == Array && v.Arr.Full != 0 {
		if s, done := c.settle(fns["SUM"], "SUM", []Value{v}); done {
			r = s
		}
	}
	if r.Kind == Error {
		if !unknownValue(r) && r.Str != ErrCycle {
			r = errv(ErrNum)
		}
		return 0, &r
	}
	return r.Num, nil
}

// pivot is a GROUPBY or a PIVOTBY being worked out.
type pivot struct {
	c      *ctx
	vals   *Arr
	length int // the rows of data, its headers and those filtered out too
	full   int // how many there truly are, the last standing for the rest (see whole.go); 0 for as many
	kept   []int
	has    bool // the first row is a header
	show   bool // headers are shown

	calls []aggregation
	names []Value // what the functions are called, where they are several or named
	down  bool    // they stand below each other, not side by side

	rows, cols side
	relative   int

	// wholes are the sums PERCENTOF is relative to, by the rows they are of and
	// the column: many groups share one.
	wholes map[part]Value

	within bool // a function gave an array for a group, which the result keeps (see ends)
}

// part is some rows, by where their list is, and a column of the values.
type part struct {
	rows   *int
	n, col int
}

// wholeOf is what PERCENTOF takes a part of, as its sum where it has one.
func (p *pivot) wholeOf(rows []int, col int) Value {
	if len(rows) == 0 {
		return p.column(rows, col)
	}
	key := part{&rows[0], len(rows), col}
	v, ok := p.wholes[key]
	if !ok {
		v = p.column(rows, col)
		p.c.weigh(v)
		if n, stop := p.c.sumFor(v); stop == nil {
			v = num(n)
		}
		if p.wholes == nil {
			p.wholes = map[part]Value{}
		}
		p.wholes[key] = v
	}
	return v
}

// aggregation is a function and the column of the values it is of.
type aggregation struct {
	f   Value
	col int
	two bool // it takes the values this is relative to as well
}

// side is the fields along one side of the result, and the groups they make.
type side struct {
	none   bool // not given
	fields *Arr
	depth  int   // 1 for a grand total, 2 for totals of the first field too, below 0 before what they are of
	order  []int // the columns sorted by, from 1, those of the values after the fields
	table  bool  // the rows are sorted whole, not each field within the one before
	groups []*group
}

func (s *side) width() int {
	if s.none {
		return 0
	}
	return s.fields.Cols
}

// group is a line of the result: the rows of data that are of it.
type group struct {
	labels []Value
	rows   []int
	parent []int // the rows of the group it is part of
	total  bool
}

func lazyGroupBy(c *ctx, a []*node) Value {
	p := &pivot{c: c}
	arg := func(i int) *node {
		if i < len(a) {
			return a[i]
		}
		return &node{kind: nMissing}
	}
	if bad, ok := p.read(arg(0), nil, arg(1), arg(2), arg(3), arg(6)); !ok {
		return bad
	}
	table, _, bad, ok := p.whole(arg(7), 0)
	if !ok {
		return bad
	}
	if table != 0 && table != 1 {
		return errv(ErrValue)
	}
	p.rows.table = table == 1
	if bad, ok = p.options(&p.rows, arg(4), arg(5)); !ok {
		return bad
	}
	p.cols.none = true
	return p.ends(a)
}

func lazyPivotBy(c *ctx, a []*node) Value {
	p := &pivot{c: c}
	arg := func(i int) *node {
		if i < len(a) {
			return a[i]
		}
		return &node{kind: nMissing}
	}
	if bad, ok := p.read(arg(0), arg(1), arg(2), arg(3), arg(4), arg(9)); !ok {
		return bad
	}
	if bad, ok := p.options(&p.rows, arg(5), arg(6)); !ok {
		return bad
	}
	if bad, ok := p.options(&p.cols, arg(7), arg(8)); !ok {
		return bad
	}
	relative, _, bad, ok := p.whole(arg(10), 0)
	if !ok {
		return bad
	}
	if relative < 0 || relative > 4 {
		return errv(ErrValue)
	}
	p.relative = relative
	return p.ends(a)
}

// whole reads an option that is a whole number; given is false where it is left
// out, and ok where the result is bad.
func (p *pivot) whole(n *node, def int) (v int, given bool, bad Value, ok bool) {
	if n.kind == nMissing {
		return def, false, bad, true
	}
	x := p.c.child(true).eval(n)
	if x.Kind == Ref && !isMulti(x) {
		x = p.c.child(true).scalar(x)
	}
	switch x.Kind {
	case Error:
		return 0, true, x, false
	case Array, Ref, Empty:
		return 0, true, p.c.fail(unsupported("an option of GROUPBY or PIVOTBY that is an array or a blank is not supported")), false
	}
	f, err := toNumber(x)
	if err != nil {
		return 0, true, p.c.known(*err), false
	}
	if f != math.Trunc(f) || math.Abs(f) > 1<<20 {
		return 0, true, errv(ErrValue), false
	}
	return int(f), true, bad, true
}

// read takes in the fields, the values, the function, the headers and the
// filter.
func (p *pivot) read(rows, cols, vals, f, headers, filter *node) (bad Value, ok bool) {
	c := p.c.child(true)
	var given []Value
	at := func(n *node) (int, Value) {
		if n == nil || n.kind == nMissing {
			return -1, Value{}
		}
		v := c.eval(n)
		switch {
		case v.Kind == Func, v.Kind == Ref && len(v.Ref.Areas) != 1:
			v = errv(ErrValue)
		}
		given = append(given, v)
		return len(given) - 1, v
	}
	row, v := at(rows)
	if v.Kind == Error {
		return v, false
	}
	col, v := at(cols)
	if v.Kind == Error {
		return v, false
	}
	val, v := at(vals)
	if v.Kind == Error {
		return v, false
	}
	if val < 0 {
		return errv(ErrValue), false
	}
	if bad, ok = p.functions(f); !ok {
		return bad, false
	}
	head, told, bad, ok := p.whole(headers, 0)
	if !ok {
		return bad, false
	}
	if head < 0 || head > 3 {
		return errv(ErrValue), false
	}
	pick, v := at(filter)
	if v.Kind == Error {
		return v, false
	}
	sides, full := given, 0
	if pick >= 0 && !isMulti(v) {
		sides = given[:pick] // one value for all rows
	}
	arrs, full, ok := c.sideBySide(sides)
	if !ok || c.stopped() {
		return c.unfollowed(), false
	}
	for i, a := range arrs {
		switch {
		case a == nil: // columns of unequal length come before it
			return errv(ErrValue), false
		case full == 0 && a.Full != 0 && i != pick:
			return c.unfollowed(), false
		}
	}
	p.vals, p.full = arrs[val], full
	p.length = p.vals.Rows
	read := func(s *side, i int) bool {
		if s.none = i < 0; s.none {
			return true
		}
		s.fields = arrs[i]
		return s.fields.height() == p.vals.height()
	}
	if !read(&p.rows, row) || !read(&p.cols, col) {
		return errv(ErrValue), false
	}
	if p.has, p.show = head == 1 || head == 3, head >= 2; !told {
		if p.has, ok = p.headed(); p.c.stopped() {
			return p.c.halted(), false
		} else if !ok {
			return errv(ErrValue), false
		}
	}
	// The functions, each with its column: several of one column, one of
	// several, or as many as there are columns.
	switch k, m := len(p.calls), p.vals.Cols; {
	case k == 1:
		one := p.calls[0]
		p.calls = nil
		for j := range m {
			one.col = j
			p.calls = append(p.calls, one)
		}
		if len(p.names) > 0 && m > 1 {
			if p.down {
				return c.fail(unsupported("one function with a name beside it, for several columns of values, is not supported")), false
			}
			for len(p.names) < m {
				p.names = append(p.names, p.names[0])
			}
		}
	case m == k:
		for j := range p.calls {
			p.calls[j].col = j
		}
	case m != 1:
		return errv(ErrValue), false
	}
	first := 0
	if p.has {
		if first = 1; p.full != 0 && p.length == 1 {
			return c.unfollowed(), false
		}
	}
	keep := func(int) (bool, bool) { return true, true }
	if pick >= 0 {
		x := c.toArr(given[pick])
		if pick < len(arrs) {
			x = arrs[pick]
		}
		at := 0 // where the filter's first row stands
		switch {
		case !isMulti(given[pick]):
			at = -1
		case x.Cols != 1:
			return errv(ErrValue), false
		case x.height() == p.vals.height():
		case p.has && x.height() == p.vals.height()-1 && full == 0:
			at = 1
		default:
			return errv(ErrValue), false
		}
		keep = func(i int) (yes, ok bool) {
			v := x.V[0]
			if at >= 0 {
				v = x.V[i-at]
			}
			switch v.Kind {
			case Number:
				return v.Num != 0, true
			case Bool:
				return v.Bool, true
			case Empty:
				c.fail(unsupported("a filter of GROUPBY or PIVOTBY with a blank in it is not supported"))
			}
			return false, false
		}
	}
	for i := first; i < p.length; i++ {
		yes, ok := keep(i)
		if !ok {
			return errv(ErrValue), false
		}
		if yes {
			p.kept = append(p.kept, i)
		}
	}
	if len(p.kept) == 0 {
		return errv(ErrValue), false
	}
	return bad, true
}

// headed tells whether the first row is a header, where the formula does not
// say: the first column of values starts with a text, and no other is below it.
// ok is false where some are, with other values.
func (p *pivot) headed() (yes, ok bool) {
	if p.full != 0 && p.vals.has(func(v Value) bool { return isSpan(v) && math.IsNaN(v.Num) }) {
		p.c.unfollowed() // a text or not, who knows
		return false, false
	}
	if p.vals.At(0, 0).Kind != Text {
		return false, true
	}
	text, other := p.full != 0 && p.vals.Rows == 1, false // the one row stands for all below it too
	for i := 1; i < p.vals.Rows; i++ {
		if p.vals.At(i, 0).Kind == Text {
			text = true
		} else {
			other = true
		}
	}
	if text == other { // some of each, or one row alone
		return false, false
	}
	return !text, true
}

// functions reads the function, or an array of them, with names beside or below.
func (p *pivot) functions(n *node) (bad Value, ok bool) {
	if n.kind == nMissing {
		return errv(ErrValue), false
	}
	v := p.c.child(true).eval(n)
	if v.Kind == Error {
		return v, false
	}
	if v.Kind == Func {
		v = arrOf(&Arr{Rows: 1, Cols: 1, V: []Value{v}})
	}
	if v.Kind != Array || v.Arr.Full != 0 {
		return errv(ErrValue), false
	}
	a := v.Arr
	all := func(from, step, n int, fn bool) bool {
		for i := range n {
			if x := a.V[from+i*step]; (x.Kind == Func) != fn {
				return false
			}
		}
		return true
	}
	var fs, names []Value
	switch {
	case (a.Rows == 1 || a.Cols == 1) && all(0, 1, len(a.V), true):
		fs, p.down = a.V, a.Cols == 1 && a.Rows > 1
	case a.Rows == 2 && all(0, 1, a.Cols, true) && all(a.Cols, 1, a.Cols, false):
		fs, names = a.V[:a.Cols], a.V[a.Cols:]
	case a.Cols == 2 && all(0, 2, a.Rows, true) && all(1, 2, a.Rows, false):
		p.down = true
		for i := range a.Rows {
			fs, names = append(fs, a.V[2*i]), append(names, a.V[2*i+1])
		}
	default:
		return errv(ErrValue), false
	}
	customs := 0
	for _, f := range fs {
		if f.Fn.name == "" {
			customs++
		}
	}
	custom := 0
	for _, f := range fs {
		call := aggregation{f: f}
		name := f.Fn.name
		switch s := fns[f.Fn.name]; {
		case f.Fn.name == "":
			if name = "CUSTOM"; customs > 1 {
				custom++
				name += strconv.Itoa(custom)
			}
			if !f.Fn.takes(1) {
				if call.two = f.Fn.takes(2); !call.two {
					return errv(ErrValue), false
				}
			}
		case s == nil:
			return p.c.known(p.c.apply(f, Value{})), false
		case s.min > 2 || s.max == 0:
			return errv(ErrValue), false
		default:
			call.two = s.min == 2
		}
		p.calls = append(p.calls, call)
		if len(fs) > 1 && len(names) == 0 {
			p.names = append(p.names, str(name))
		}
	}
	if len(names) > 0 {
		p.names = names
	}
	return bad, true
}

// options reads the totals and the order of a side.
func (p *pivot) options(s *side, depth, order *node) (bad Value, ok bool) {
	c := p.c
	if s.none {
		d, given, bad, ok := p.whole(depth, 1)
		if !ok {
			return bad, false
		}
		if d == 0 && s == &p.rows {
			return errv(ErrValue), false // no row at all
		}
		if given && d != 1 || order.kind != nMissing {
			return c.fail(unsupported("totals or an order for fields that are not given are not supported")), false
		}
		return bad, true
	}
	n := s.fields.Cols
	d, told, bad, ok := p.whole(depth, 1)
	if !ok {
		return bad, false
	}
	if s.depth = d; d > n || -d > n || s.table && (d > 1 || d < -1) {
		return errv(ErrValue), false
	}
	if order.kind == nMissing {
		return bad, true
	}
	v := c.child(true).eval(order)
	if v.Kind == Error {
		return v, false
	}
	x := c.child(true).toArr(v)
	if x.Rows > 1 && x.Cols > 1 || x.Full != 0 {
		return c.fail(unsupported("an order of GROUPBY or PIVOTBY of several rows and columns is not supported")), false
	}
	most := n
	if len(x.V) == 1 {
		if most++; !p.down {
			most = n + len(p.calls)
		}
	}
	seen := map[int]bool{}
	for _, y := range x.V {
		if y.Kind == Error && !unknownValue(y) && x != v.Arr {
			return y, false
		}
		k := int(y.Num)
		if y.Kind != Number || float64(k) != y.Num || k == 0 || k > most || -k > most || seen[max(k, -k)] {
			return errv(ErrValue), false
		}
		seen[max(k, -k)] = true
		s.order = append(s.order, k)
		if !told && !s.table && max(k, -k) > n {
			s.depth = n // sorted by what they come to, every field has its totals
		}
	}
	return bad, true
}

// result works the whole out.
func (p *pivot) result() Value {
	c := p.c
	p.group(&p.rows, func(rows []int, call int) Value { return p.valueOf(rows, rows, p.kept, p.kept, p.kept, call, true) })
	if c.stopped() {
		return c.halted()
	}
	pivots := !p.cols.none
	p.group(&p.cols, func(rows []int, call int) Value { return p.valueOf(rows, p.kept, p.kept, rows, p.kept, call, true) })
	if c.stopped() {
		return c.halted()
	}
	valued := p.down && p.show && p.vals.Cols > 1 // a column that names the values
	lefts := p.rows.width()
	if p.down {
		lefts++
	}
	if valued {
		lefts++
	}
	across := len(p.calls) // for each column group
	if p.down {
		across = 1
	}
	if len(p.rows.groups)*len(p.calls)*len(p.cols.groups) > valuesMost {
		return c.fail(unsupported("it makes more values than the sheets calculator holds"))
	}
	var lines [][]Value
	line := func(left ...Value) []Value {
		l := make([]Value, lefts, lefts+across*len(p.cols.groups))
		for i := range l {
			l[i] = str("")
		}
		copy(l, left)
		return l
	}
	rowNames, colNames := p.fieldNames(&p.rows, "Row Field "), p.fieldNames(&p.cols, "Column Field ")
	if pivots && p.show {
		var all []string
		for _, v := range colNames {
			t, err := toText(v)
			if err != nil {
				return c.fail(unsupported("a header of PIVOTBY that is an error is not supported"))
			}
			all = append(all, t)
		}
		l := line()
		for i := range across * len(p.cols.groups) {
			if i == 0 {
				l = append(l, str(strings.Join(all, ", ")))
			} else {
				l = append(l, str(""))
			}
		}
		lines = append(lines, l)
	}
	for k := range p.cols.width() {
		l := line()
		if valued && k == p.cols.width()-1 {
			l = line(rowNames...)
		}
		for _, g := range p.cols.groups {
			for range across {
				l = append(l, g.labels[k])
			}
		}
		lines = append(lines, l)
	}
	if len(p.names) > 0 && !p.down {
		l := line()
		for range p.cols.groups {
			l = append(l, p.names...)
		}
		lines = append(lines, l)
	}
	if p.show && !(valued && pivots) {
		l := line(rowNames...)
		for range p.cols.groups {
			for j := range across {
				if valued {
					l = append(l, str(""))
				} else {
					l = append(l, p.valueName(p.calls[j].col))
				}
			}
		}
		lines = append(lines, l)
	}
	of := make([][]int, p.length) // the column groups each row of data is of
	for k, g := range p.cols.groups {
		for _, i := range g.rows {
			of[i] = append(of[i], k)
		}
	}
	single := len(p.calls) > 1 && len(p.names) == 0 // one function for several columns
	for _, g := range p.rows.groups {
		cells := make([][]int, len(p.cols.groups))
		for _, i := range g.rows {
			for _, k := range of[i] {
				cells[k] = append(cells[k], i)
			}
		}
		cell := func(k, call int) Value {
			if len(cells[k]) == 0 {
				return str("")
			}
			if by := p.cols.groups[k]; !pivots || !single || !by.total {
				return p.valueOf(cells[k], g.rows, g.parent, by.rows, by.parent, call, false)
			}
			return str("") // Excel leaves the totals of each row empty then
		}
		if !p.down {
			l := line(g.labels...)
			for k := range p.cols.groups {
				for j := range p.calls {
					l = append(l, cell(k, j))
				}
			}
			lines = append(lines, l)
		} else {
			for j, call := range p.calls {
				l := line(append(stdslices.Clone(g.labels), p.names[j])...)
				if valued {
					l[lefts-1] = p.valueName(call.col)
				}
				for k := range p.cols.groups {
					l = append(l, cell(k, j))
				}
				lines = append(lines, l)
			}
		}
		if c.stopped() {
			return c.halted()
		}
	}
	return arrOf(&Arr{Rows: len(lines), Cols: len(lines[0]), V: stdslices.Concat(lines...)})
}

// fieldNames are the headers of a side.
func (p *pivot) fieldNames(s *side, word string) []Value {
	var out []Value
	for j := range s.width() {
		if p.has {
			out = append(out, s.fields.At(0, j))
		} else {
			out = append(out, str(word+strconv.Itoa(j+1)))
		}
	}
	return out
}

func (p *pivot) valueName(col int) Value {
	if p.has {
		return p.vals.At(0, col)
	}
	return str("Value " + strconv.Itoa(col+1))
}

// valueOf is what a function gives for the rows of data a row and a column
// share; raw as it is sorted by, which is not always as it shows.
func (p *pivot) valueOf(both, row, rowParent, col, colParent []int, call int, raw bool) Value {
	a := p.calls[call]
	args := []Value{p.column(both, a.col)}
	if a.two {
		of := p.kept
		if !p.cols.none {
			switch p.relative {
			case 0:
				of = col
			case 1:
				of = row
			case 3:
				of = shared(row, colParent)
			case 4:
				of = shared(col, rowParent)
			}
		}
		if a.f.Fn.name == "PERCENTOF" {
			args = append(args, p.wholeOf(of, a.col))
		} else {
			args = append(args, p.column(of, a.col))
		}
	}
	v := p.c.apply(a.f, args...)
	if raw {
		if unknownValue(v) {
			return p.c.fail(v)
		}
		v, _ = p.c.element(v)
		return v
	}
	switch {
	case unknownValue(v):
		return p.c.fail(v)
	case v.Kind == Array || v.Kind == Ref || v.Kind != Error && p.arrayElsewhere(a.f, args):
		p.within = true
		return errv(ErrValue)
	case v.Kind == Func:
		return errv(ErrCalc)
	case v.Kind == Error:
	case a.f.Fn.name != "" && len(both) == 1 && oneByOne(a.f.Fn.name), a.f.Fn.name == "" && p.arrayOfOne(a.f.Fn, len(both) == 1):
		p.within = true
		return errv(ErrValue)
	}
	return v
}

// arrayElsewhere tells whether a LAMBDA that gives one value in a plain formula
// gives an array in a dynamic one. GROUPBY keeps the array in both.
func (p *pivot) arrayElsewhere(f Value, args []Value) bool {
	if !p.c.plain() || f.Kind != Func || f.Fn.name != "" {
		return false
	}
	g, env := *f.Fn, *f.Fn.env
	env.array, g.env = true, &env
	v := p.c.apply(Value{Kind: Func, Fn: &g}, args...)
	return v.Kind == Array || v.Kind == Ref
}

// ends is the result of GROUPBY or PIVOTBY with the arguments a. Where the
// function gave an array for a group, Excel keeps the array: a cell shows
// #VALUE!, and INDEX has the array again. SUM and COUNTA over the result go through
// every value of the array on the desktop, and on the web are #N/A and count
// one. So it is known only where it is the formula's whole result.
func (p *pivot) ends(a []*node) Value {
	v := p.result()
	if root := p.c.root; p.within && (root == nil || len(root.args) == 0 || &root.args[0] != &a[0]) {
		return p.c.fail(unsupported("a function that gives an array for a group, in a result another function reads, is not supported"))
	}
	return v
}

// oneByOne tells whether a function goes through an array one by one, and so
// gives an array for the array of one row: ABS, LEN.
func oneByOne(name string) bool {
	s := fns[name]
	return s != nil && s.lazy == nil && !s.noLift && s.kind(0) == aVal
}

// arrayOfOne tells whether a LAMBDA given an array, of one value or of several,
// gives an array of one: x+1 is #VALUE! for one row as it is for several, and
// INDEX(x,1) is not.
func (p *pivot) arrayOfOne(f *function, one bool) bool {
	b := f.body
	if b.kind == nCall && (b.str == "INDEX" || b.str == "SINGLE") {
		return false
	}
	d := *f.env
	d.ones = map[string]bool{}
	for _, q := range f.params {
		d.ones[q.name] = one
	}
	if b.plus || b.kind != nCall {
		return d.oneArray(b)
	}
	if s := fns[b.str]; s != nil && s.lazy == nil && !s.noLift && d.oneArray(b) {
		return true
	}
	if d.oneArray(b) {
		p.c.fail(unsupported("whether " + b.str + " gives one value or an array of one is not known"))
	}
	return false
}

// column is the values of some rows, an array however few.
func (p *pivot) column(rows []int, col int) Value {
	out := newArr(len(rows), 1)
	for i, r := range rows {
		out.V[i] = p.vals.At(r, col)
	}
	if p.full != 0 && len(rows) > 0 && rows[len(rows)-1] == p.length-1 {
		out.Full = len(rows) + p.full - p.length
	}
	return arrOf(out)
}

// shared are the rows two lists in order have in common.
func shared(a, b []int) []int {
	var out []int
	for i, j := 0, 0; i < len(a) && j < len(b); {
		switch {
		case a[i] < b[j]:
			i++
		case a[i] > b[j]:
			j++
		default:
			out = append(out, a[i])
			i++
			j++
		}
	}
	return out
}

// group makes the groups of a side in their order, with the totals. of is what
// a function gives for some rows of data, to sort by.
func (p *pivot) group(s *side, of func(rows []int, call int) Value) {
	if s.none {
		s.groups = []*group{{rows: p.kept, parent: p.kept, total: true}}
		return
	}
	n := s.fields.Cols
	ways := make([]float64, n)
	for i := range ways {
		ways[i] = 1
	}
	byValue, way := -1, 1.0
	// The rows of a PIVOTBY are sorted by its column of totals, and without
	// one by their labels.
	unsorted := s == &p.rows && !p.cols.none && p.cols.depth == 0
	for _, k := range s.order {
		w := 1.0
		if k < 0 {
			k, w = -k, -1
		}
		if k > n {
			if !unsorted {
				byValue, way = k-n-1, w
			}
		} else {
			ways[k-1] = w
		}
	}
	same := &sameness{c: p.c}
	var part func(level int, labels []Value, rows, parent []int)
	split := func(rows []int, level int) []*group {
		var out []*group
		at := map[string]*group{}
		for _, i := range rows {
			v := s.fields.At(i, level)
			k := same.key(v)
			g := at[k]
			if g == nil {
				g = &group{labels: []Value{v}}
				at[k] = g
				out = append(out, g)
			}
			g.rows = append(g.rows, i)
		}
		return out
	}
	// order sorts groups by what they come to, if asked, then by their labels
	// from first on, in the order of fields.
	order := func(groups []*group, fields []int, way1 func(field int) float64) {
		keys := make([]sortKey, 0, len(fields)+1)
		if byValue >= 0 {
			k := sortKey{order: way}
			for _, g := range groups {
				k.vals = append(k.vals, of(g.rows, byValue))
			}
			keys = append(keys, k)
		}
		for i, f := range fields {
			k := sortKey{order: way1(f)}
			if s.table && k.order < 0 {
				// Turned round, a table's blanks come first.
				blank := sortKey{order: 1}
				for _, g := range groups {
					blank.vals = append(blank.vals, num(b2f(g.labels[i].Kind != Empty)))
				}
				keys = append(keys, blank)
			}
			for _, g := range groups {
				k.vals = append(k.vals, g.labels[i])
			}
			keys = append(keys, k)
		}
		p.c.sortGroups(groups, keys)
	}
	total := func(level int, labels []Value, rows, parent []int) {
		all := make([]Value, n)
		for i := range all {
			all[i] = str("")
		}
		copy(all, labels)
		if level == 0 {
			if all[0] = str("Total"); s.depth > 1 || s.depth < -1 {
				all[0] = str("Grand Total")
			}
		}
		s.groups = append(s.groups, &group{labels: all, rows: rows, parent: parent, total: true})
	}
	part = func(level int, labels []Value, rows, parent []int) {
		if p.c.stopped() {
			return
		}
		if level == n {
			s.groups = append(s.groups, &group{labels: labels, rows: rows, parent: parent})
			return
		}
		totals := level < max(s.depth, -s.depth)
		if totals && s.depth < 0 {
			total(level, labels, rows, parent)
		}
		groups := split(rows, level)
		order(groups, []int{level}, func(f int) float64 { return ways[f] })
		for _, g := range groups {
			part(level+1, append(stdslices.Clone(labels), g.labels[0]), g.rows, rows)
		}
		if totals && s.depth > 0 {
			total(level, labels, rows, parent)
		}
	}
	if !s.table {
		part(0, nil, p.kept, p.kept)
		return
	}
	depth := s.depth
	s.depth = 0
	by := byValue
	byValue = -1
	part(0, nil, p.kept, p.kept)
	s.depth, byValue = depth, by
	// The rows as a table: sorted by the fields named first, then the others.
	var fields []int
	for _, k := range s.order {
		if k = max(k, -k); k <= n {
			fields = append(fields, k-1)
		}
	}
	for f := range n {
		if !stdslices.Contains(fields, f) {
			fields = append(fields, f)
		}
	}
	leaves := s.groups
	s.groups = nil
	turned := make([]*group, len(leaves))
	back := map[*group]*group{}
	for i, g := range leaves {
		t := &group{rows: g.rows}
		for _, f := range fields {
			t.labels = append(t.labels, g.labels[f])
		}
		turned[i], back[t] = t, g
	}
	order(turned, fields, func(f int) float64 { return ways[f] })
	if depth < 0 {
		total(0, nil, p.kept, p.kept)
	}
	for _, t := range turned {
		s.groups = append(s.groups, back[t])
	}
	if depth > 0 {
		total(0, nil, p.kept, p.kept)
	}
}

// sortGroups sorts groups by keys as SORT does.
func (c *ctx) sortGroups(groups []*group, keys []sortKey) {
	at := c.sortOrder(len(groups), keys)
	was := stdslices.Clone(groups)
	for i, k := range at {
		groups[i] = was[k]
	}
}

// sortOrder is the order keys put n things in, those alike as they came. Where
// Excel's systems order two texts apart it is unknown.
func (c *ctx) sortOrder(n int, keys []sortKey) []int {
	order := make([]int, n)
	for i := range order {
		order[i] = i
	}
	sort.SliceStable(order, func(i, j int) bool {
		p, q := order[i], order[j]
		for k := range keys {
			if p >= len(keys[k].vals) || q >= len(keys[k].vals) {
				continue
			}
			if r, _ := c.e.texts.sortCompare(keys[k].vals[p], keys[k].vals[q], keys[k].order < 0); r != 0 {
				return r < 0
			}
		}
		return false
	})
	// Where the systems order texts apart, some two that ended up side by
	// side stand the other way round in one of them. So these alone say
	// whether the order is known: {"co-op","apple","well-known"} is.
	for i := 1; i < len(order); i++ {
		p, q := order[i-1], order[i]
		for j := range keys {
			k := &keys[j]
			if p >= len(k.vals) || q >= len(k.vals) {
				break
			}
			r, sure := c.e.texts.sortCompare(k.vals[p], k.vals[q], k.order < 0)
			if sure != certain {
				c.fail(languageOrder(k.vals[p].Str, k.vals[q].Str))
				return order
			}
			if r != 0 {
				break
			}
		}
	}
	return order
}
