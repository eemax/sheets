package engine

import (
	"fmt"
	stdslices "slices"
	"strings"
)

// Calls that ask only about the rows where a condition holds: MAX(IF(A$2:A$9=A2,B$2:B$9)),
// FILTER(B$2:B$9,A$2:A$9=A2), LOOKUP(2,1/(A$2:A$9=A2),B$2:B$9), and XLOOKUP(1,(..)*(..),..)
// and AGGREGATE(14,6,B$2:B$9/(..),1), which people wrote before there were functions for it.
// All other rows are nothing to such a call: FALSE to MAX, an error to one told to leave
// errors out. So where a condition is that a column equals something, the call is made with
// the rows where it holds, found by the column's index, and is otherwise what it was: the
// function itself works it out, in all its ways. Where some row might make a difference (an
// error in it, a text where a number is reckoned with) it goes the plain way.

// ignoring are the functions that pass over FALSE and texts in an array.
var ignoring = map[string]bool{"SUM": true, "MAX": true, "MIN": true, "AVERAGE": true, "COUNT": true, "MEDIAN": true, "PRODUCT": true, "LARGE": true, "SMALL": true,
	"STDEV": true, "STDEV.S": true, "STDEV.P": true, "STDEVP": true, "VAR": true, "VAR.S": true, "VAR.P": true, "VARP": true,
	"PERCENTILE": true, "PERCENTILE.INC": true, "PERCENTILE.EXC": true, "QUARTILE": true, "QUARTILE.INC": true, "QUARTILE.EXC": true}

// narrowly gives a call over the rows where its condition holds; ok is false where it is to
// be worked out as any other.
func (c *ctx) narrowly(n *node) (v Value, ok bool) {
	if c.e.Plain || n.param || c.depth > 0 || c.over || c.stopped() {
		return Value{}, false
	}
	switch n.str {
	case "FILTER":
		return c.filtered(n)
	case "LOOKUP":
		return c.lastWhere(n)
	case "MATCH", "XMATCH", "XLOOKUP":
		if c.array {
			return c.matchWhere(n)
		}
	case "AGGREGATE":
		return c.aggregated(n)
	case "TEXTJOIN":
		if c.array && len(n.args) == 3 && n.args[1].kind == nBool && n.args[1].b {
			return c.ifWhere(n, 2, true)
		}
	case "CONCAT":
		if c.array && len(n.args) == 1 {
			return c.ifWhere(n, 0, true)
		}
	default:
		if c.array && ignoring[n.str] && len(n.args) <= 2 {
			return c.ifWhere(n, 0, false)
		}
	}
	return Value{}, false
}

// where is where some conditions all hold, by rows of their ranges from 0; ok is false
// where no index tells that.
func (c *ctx) where(conds []*node, firstMatch bool) (f *factors, rows []int32, ok bool) {
	for _, x := range conds {
		if x.kind != nBinary {
			return nil, nil, false // told at a glance for nearly all there are
		}
	}
	f = &factors{c: c.child(true), firstMatch: firstMatch, cols: map[*node]standing{}, ones: map[*node]Value{}, firsts: map[*node]int{}}
	for _, x := range conds {
		if !f.reads(x, true) {
			return nil, nil, false
		}
	}
	some, ok := f.lead()
	if !ok {
		return nil, nil, false
	}
	c.e.tick(len(some)*(len(f.cols)+1) + 1)
	rows = make([]int32, 0, len(some))
rows:
	for _, r := range some {
		for _, x := range conds {
			b, err := toBool(f.at(x, int(r)))
			if err != nil {
				return nil, nil, false
			}
			if !b {
				continue rows
			}
		}
		rows = append(rows, r)
	}
	return f, rows, true
}

// again is a call with other arguments in some places.
func (c *ctx) again(n *node, args map[int]*node) (Value, bool) {
	m := *n
	m.args = append([]*node{}, n.args...)
	for i, a := range args {
		m.args[i] = a
	}
	if c.root == n {
		d := *c
		d.root = &m
		c = &d
	}
	return c.called(&m), true
}

// column is an argument of some values one below the other.
func listOf(vals []Value) *node {
	return &node{kind: nValue, val: arrOf(&Arr{Rows: len(vals), Cols: 1, V: vals})}
}

// ifWhere is a function over IF(condition,values), or IF within IF. texts: it takes what is
// left out for text, so that "" has to stand for it.
func (c *ctx) ifWhere(n *node, i int, texts bool) (Value, bool) {
	var conds []*node
	x, none := n.args[i], boolean(false)
	for x.excels("IF") && !x.plus {
		if len(x.args) < 2 || len(x.args) > 3 || texts && len(x.args) != 3 {
			return Value{}, false
		}
		if len(x.args) == 3 {
			if x.args[2].kind != nStr || texts && x.args[2].str != "" {
				return Value{}, false
			}
			none = str(x.args[2].str)
		}
		conds, x = append(conds, x.args[0]), x.args[1]
	}
	if len(conds) == 0 {
		return Value{}, false
	}
	f, rows, ok := c.where(conds, false)
	if !ok || !f.value(x, false) {
		return Value{}, false
	}
	key := ""
	if len(rows) > fewRows {
		if key = f.key(n); key != "" {
			if v, ok := c.e.kept.calls[key]; ok {
				return v, true
			}
		}
	}
	c.e.space.reserve(1, len(rows)+1)
	vals := make([]Value, 0, len(rows)+1)
	for _, r := range rows {
		v := f.at(x, int(r))
		if v.Kind == Empty {
			v = num(0) // as IF gives a blank
		}
		vals = append(vals, v)
	}
	if len(rows) < f.rows {
		vals = append(vals, none) // one for all that are left out
	}
	v, ok := c.again(n, map[int]*node{i: listOf(vals)})
	if key != "" && ok && !c.stopped() {
		f.hold(key, v)
	}
	return v, ok
}

// filtered is FILTER by a condition.
func (c *ctx) filtered(n *node) (Value, bool) {
	from := n.args[0]
	if from.kind != nRef || from.plus || isExternal(from.sheet) || from.area.Rows() < keptFrom || from.area.R2 == maxRows {
		return Value{}, false
	}
	f, rows, ok := c.where(n.args[1:2], false)
	if !ok || from.area.Rows() != f.rows {
		return Value{}, false
	}
	sheet := from.sheet
	if sheet == "" {
		sheet = c.sheet
	} else if !c.e.hasSheet(sheet) {
		return Value{}, false
	}
	ks := c.e.columnsOf(sheet, from.area, true)
	if ks == nil {
		return Value{}, false
	}
	if r, _ := oddest(ks, from.area); r > 0 {
		return Value{}, false
	}
	keep := boolean(len(rows) > 0)
	if len(rows) == 0 {
		rows = []int32{0}
	}
	c.e.space.reserve(1, len(rows))
	out, tests := c.newArr(len(rows), len(ks)), make([]Value, len(rows))
	for i, r := range rows {
		tests[i] = keep
		for j, k := range ks {
			out.V[i*len(ks)+j] = k.v[from.area.R1-k.r1+int(r)]
		}
	}
	c.e.tick(len(out.V))
	return c.again(n, map[int]*node{0: {kind: nValue, val: arrOf(out)}, 1: listOf(tests)})
}

// divided takes x/(a)/(b) apart: what is divided, and by what.
func divided(n *node) (x *node, by []*node) {
	for n.kind == nBinary && n.str == "/" && !n.plus {
		n, by = n.args[0], append(by, n.args[1])
	}
	return n, by
}

// lastWhere is LOOKUP(2,1/(condition),values): the last row where it holds.
func (c *ctx) lastWhere(n *node) (Value, bool) {
	if len(n.args) != 3 || n.args[0].kind != nNum || n.args[0].num < 2 {
		return Value{}, false
	}
	x, by := divided(n.args[1])
	if x.kind != nNum || x.num != 1 || len(by) == 0 {
		return Value{}, false
	}
	f, rows, ok := c.where(by, false)
	if !ok || !f.value(n.args[2], false) || !f.column(n.args[2]) {
		return Value{}, false // one cell to take the result from is not as long as the condition
	}
	if len(rows) == 0 {
		return errv(ErrNA), true
	}
	for _, r := range rows { // each is 1, or which is the last is not so plain
		for _, x := range by {
			if v := f.at(x, int(r)); v.Kind == Number && v.Num != 1 {
				return Value{}, false
			}
		}
	}
	return f.at(n.args[2], int(rows[len(rows)-1])), true
}

// matchWhere is MATCH(1,(condition)*(condition),0), and XMATCH and XLOOKUP of the kind.
func (c *ctx) matchWhere(n *node) (Value, bool) {
	x := n.args[0]
	var want Value
	switch {
	case x.kind == nNum && x.num != 0 && !x.plus:
		want = num(x.num)
	case x.kind == nBool && x.b && !x.plus:
		want = boolean(true)
	default:
		return Value{}, false
	}
	mode, search := map[string]int{"MATCH": 2, "XMATCH": 2, "XLOOKUP": 4}[n.str], 0
	last := false
	for i, a := range n.args {
		if i == mode && a.kind != nMissing && (a.kind != nNum || a.num != 0) || n.str == "MATCH" && len(n.args) != 3 {
			return Value{}, false
		}
		if search = mode + 1; i == search && a.kind != nMissing {
			s, minus := a, false
			if a.kind == nUnary {
				s, minus = a.args[0], true
			}
			if s.kind != nNum || s.num != 1 {
				return Value{}, false
			}
			last = minus
		}
	}
	if n.str == "MATCH" && n.args[2].kind != nNum {
		return Value{}, false
	}
	var back *node
	if n.str == "XLOOKUP" {
		if back = n.args[2]; back.kind != nRef || back.plus || isExternal(back.sheet) || back.area.R2 == maxRows {
			return Value{}, false
		}
	}
	f, rows, ok := c.where(n.args[1:2], back == nil && !last)
	if !ok || back != nil && back.area.Rows() != f.rows {
		return Value{}, false
	}
	at := -1
	for _, r := range rows {
		if lookupEq(want, f.at(n.args[1], int(r)), false) {
			if at = int(r); !last {
				break
			}
		}
	}
	if back == nil {
		if at < 0 {
			return errv(ErrNA), true
		}
		return num(float64(at + 1)), true
	}
	// The same asked of one row: the one found, or one that is not.
	one, row := *back, max(at, 0)
	one.area.R1, one.area.R2 = back.area.R1+row, back.area.R1+row
	return c.again(n, map[int]*node{0: {kind: nNum, num: b2f(at >= 0)}, 1: listOf([]Value{num(1)}), 2: &one})
}

// aggregated is AGGREGATE(14,6,values/(condition),1) and its like, told to leave errors out.
func (c *ctx) aggregated(n *node) (Value, bool) {
	a := n.args
	if len(a) != 4 || a[0].kind != nNum || a[0].num < 14 || a[0].num > 19 || a[1].kind != nNum || a[1].num != 6 && a[1].num != 7 && a[1].num != 2 && a[1].num != 3 {
		return Value{}, false
	}
	x, by := divided(a[2])
	if len(by) == 0 {
		return Value{}, false
	}
	f, rows, ok := c.where(by, false)
	if !ok || !f.value(x, true) {
		return Value{}, false
	}
	c.e.space.reserve(1, len(rows)+1)
	vals := make([]Value, 0, len(rows)+1)
	for _, r := range rows {
		v := f.at(x, int(r))
		for i := len(by) - 1; i >= 0; i-- {
			v = f.c.binop("/", v, f.at(by[i], int(r)))
		}
		vals = append(vals, v)
	}
	if len(rows) < f.rows {
		vals = append(vals, errv(ErrDiv0))
	}
	return c.again(n, map[int]*node{2: listOf(vals)})
}

// lead is the condition that leaves the fewest rows; ok is false where there is none.
func (f *factors) lead() (rows []int32, ok bool) {
	if len(f.leads) == 0 {
		return nil, false
	}
	rows = f.leads[0]
	for _, l := range f.leads[1:] {
		if len(l) < len(rows) {
			rows = l
		}
	}
	return rows, true
}

// value takes what is given for each row: a column, whatever it holds but what is
// unknown, or numbers reckoned with. number: it is one of these.
func (f *factors) value(n *node, number bool) bool {
	if n.plus {
		return false
	}
	switch n.kind {
	case nNum, nStr, nBool:
		return f.single(n) && (!number || n.kind == nNum)
	case nRef, nName:
		if n.kind == nRef && f.single(n) {
			v := f.ones[n]
			return !unknownValue(v) && !(v.Kind == Error && v.Str == ErrCycle) && (!number || v.Kind == Number)
		}
		if number {
			return f.reads(n, true)
		}
		_, one, ok := f.ref(n)
		return ok && !one
	case nUnary:
		return f.value(n.args[0], true)
	case nCall:
		// ROW(A$2:A$9)-ROW(A$2)+1
		if !n.excels("ROW") || len(n.args) != 1 || n.args[0].kind != nRef || n.args[0].plus {
			return false
		}
		a := n.args[0]
		if isExternal(a.sheet) || a.sheet != "" && !f.c.e.hasSheet(a.sheet) || a.area.R2 == maxRows {
			return false
		}
		if a.area.R1 == a.area.R2 {
			f.ones[n] = num(float64(a.area.R1))
			return true
		}
		f.firsts[n] = a.area.R1
		return a.area.Rows() == f.rows
	case nBinary:
		switch n.str {
		case "+", "-", "*", "/":
			return f.value(n.args[0], true) && f.value(n.args[1], true)
		}
	}
	return false
}

// column tells whether what value took has a value of its own for each row.
func (f *factors) column(n *node) bool {
	if _, one := f.ones[n]; one {
		return false
	}
	_, col := f.cols[n]
	_, rows := f.firsts[n]
	return col || rows || stdslices.ContainsFunc(n.args, f.column)
}

// ---- the same for every row ----

// moody are functions that give something else from cell to cell, or from moment to moment,
// for the same arguments, or hang on more than those.
var moody = map[string]bool{}

func init() {
	for _, f := range strings.Fields(`NOW TODAY RAND RANDBETWEEN RANDARRAY INDIRECT OFFSET CELL INFO SHEET SHEETS FORMULATEXT ISFORMULA ISREF AREAS
		LAMBDA LET ISOMITTED BYROW BYCOL MAP REDUCE SCAN MAKEARRAY GROUPBY PIVOTBY SUBTOTAL AGGREGATE ANCHORARRAY SINGLE HYPERLINK`) {
		moody[f] = true
	}
}

// constant gives what a part of a formula comes to that names whole ranges and constants
// alone, and so is the same in every row: A$2:A$9&B$2:B$9 in XMATCH(A2&B2,..), SORTBY(..) in
// INDEX(SORTBY(..),ROW()). It is kept once it was asked for a second time.
func (c *ctx) constant(n *node) (Value, bool) {
	if c.e.Plain || c.calls == nil || c.depth > 0 || c.stopped() || n == c.root && n.kind == nBinary || n.plus {
		return Value{}, false
	}
	var b strings.Builder
	var areas []blockKey
	if !c.written(&b, n, &areas, true) || len(areas) == 0 {
		return Value{}, false
	}
	for _, on := range []bool{c.arr, c.array, c.named, c.direct, c.within, c.over, c.whole != nil && c.whole.spans} {
		b.WriteByte('0' + byte(b2f(on)))
	}
	writeInts(&b, int(c.e.texts.system))
	key := b.String()
	k := &c.e.kept
	if v, ok := k.made[key]; ok {
		return v, true
	}
	if !k.asked[key] {
		if k.asked == nil || len(k.asked) >= 1<<12 {
			k.asked = map[string]bool{}
		}
		k.asked[key] = true
		return Value{}, false
	}
	was := c.calls.here
	v := c.evalNode(n)
	if c.calls.here != was { // a range crossed at the formula's row
		return v, true
	}
	if c.stopped() || unknownValue(v) || v.Kind == Ref || v.Kind == Func || v.Kind == Array && len(v.Arr.V) > 1<<20 {
		return v, true
	}
	size := 1
	if v.Kind == Array {
		size = len(v.Arr.V)
	}
	if k.madeSize+size > 1<<21 || len(k.made) >= 1<<10 {
		k.made, k.madeOf, k.madeSize = nil, nil, 0
	}
	c.stand(areas)
	if k.made == nil {
		k.made, k.madeOf = map[string]Value{}, map[*Value]*column{}
	}
	k.made[key] = v
	k.madeSize += size
	if v.Kind == Array && v.Arr.Cols == 1 && size >= keptFrom {
		// Index the same rows a lookup scans. In A:A&B:B the last one
		// is the first of the repeated tail, so MATCH can find "" there.
		col := &column{r1: 1, v: v.Arr.V}
		for i, x := range col.v {
			if unknownValue(x) {
				col.odd = append(col.odd, int32(i))
			}
		}
		k.madeOf[&v.Arr.V[0]] = col
	}
	return v, true
}

// madeColumn is the column of an array that constant keeps.
func (c *ctx) madeColumn(v Value) *column {
	if v.Kind != Array || len(v.Arr.V) == 0 || v.Arr.Cols != 1 || c.e.Plain {
		return nil
	}
	if k := c.e.kept.madeOf[&v.Arr.V[0]]; k != nil && len(k.v) == len(v.Arr.V) {
		return k
	}
	return nil
}

// written writes a part of a formula that is the same in every row; false for one that
// is not. Through joins and text functions applied element by element, each
// row of a whole column's tail gives the same value. Not so for e.g. ROW(A:A),
// which sets whole.spans.
func (c *ctx) written(b *strings.Builder, n *node, areas *[]blockKey, joining bool) bool {
	b.WriteByte('a' + byte(n.kind))
	if n.plus {
		b.WriteByte('+')
	}
	if n.paren {
		b.WriteByte('(')
	}
	switch n.kind {
	case nNum:
		writeValue(b, num(n.num))
		return true
	case nStr:
		writeValue(b, str(n.str))
		return true
	case nBool:
		writeValue(b, boolean(n.b))
		return true
	case nMissing:
		return true
	case nRef:
		a := n.area
		if a.R2 == maxRows && (!joining || a.C1 != a.C2) {
			return false
		}
		if a.Rows() < keptFrom || isExternal(n.sheet) || n.sheet != "" && !c.e.hasSheet(n.sheet) {
			return false
		}
		sheet := n.sheet
		if sheet == "" {
			sheet = c.sheet
		}
		k := blockKey{c.e.lower(sheet), a}
		*areas = append(*areas, k)
		writeValue(b, str(k.sheet))
		writeInts(b, a.R1, a.C1, a.R2, a.C2)
		if a.R2 == maxRows {
			// Other whole columns in the formula can move the start of the tail.
			writeInts(b, c.lastRow(sheet))
		}
		return true
	case nCall:
		if n.param || moody[n.str] || fns[n.str] == nil || len(n.args) == 0 {
			return false
		}
		switch n.str {
		case "TRIM", "CLEAN", "UPPER", "LOWER", "PROPER", "LEFT", "RIGHT", "MID", "LEN", "SUBSTITUTE", "REPLACE", "CONCATENATE":
			joining = joining && c.arr && !c.over // otherwise the call reads the formula's own row
		default:
			joining = false
		}
	case nBinary:
		if n.str == ":" {
			return false // it reads cells between its two sides, which no part of it names
		}
		joining = joining && n.str == "&"
	case nUnary, nPercent:
		joining = false
	default:
		return false
	}
	fmt.Fprintf(b, "%s/%d;", n.str, len(n.args))
	for _, a := range n.args {
		if !c.written(b, a, areas, joining) {
			return false
		}
	}
	return true
}
