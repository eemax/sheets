package engine

import (
	"fmt"
	stdslices "slices"
	"sort"
	"strings"
)

// Calls over the same cells. =B2/SUM($B$2:$B$20000) in every row asks for one sum
// 20,000 times, and =SUM($B$2:B9) for one that grows. The first is kept by what the
// function was given, the second goes on from the row it stopped at.

// fewRows are gone through again for each formula rather than keeping what they come to;
// tests keep it for fewer.
var fewRows = 16

// samely are the functions that give the same for the same references and values,
// wherever the formula stands, and look at all or most of the cells they are given.
var samely = map[string]bool{}

// running are those that go through one range from its top and can go on from there.
var running = map[string]bool{"SUM": true, "AVERAGE": true, "MIN": true, "MAX": true, "COUNT": true, "COUNTA": true}

// glancing are those that look at a few values of an array, or at none.
var glancing = map[string]bool{"INDEX": true, "ROWS": true, "COLUMNS": true, "ISREF": true, "MATCH": true, "XMATCH": true, "XLOOKUP": true, "LOOKUP": true, "VLOOKUP": true}

func init() {
	for f := range numeric {
		samely[f] = true
	}
	for _, f := range strings.Fields(`MAX MIN MAXA MINA AVERAGEA VARA VARPA STDEVA STDEVPA COUNT COUNTA COUNTBLANK AND OR XOR
		SUBTOTAL AGGREGATE GCD LCM CONCAT TEXTJOIN SUMPRODUCT TRIMMEAN KURT SKEW SKEW.P STEYX MODE.MULT
		CORREL PEARSON RSQ SLOPE INTERCEPT COVAR COVARIANCE.P COVARIANCE.S SUMXMY2 SUMX2MY2 SUMX2PY2 LINEST LOGEST XNPV XIRR
		UNIQUE SORT TRANSPOSE TOCOL TOROW`) {
		samely[f] = true
	}
}

// applied is a function's result, for a function that is not called element by element.
func (c *ctx) applied(s *fnSpec, name string, vals []Value) Value {
	if !glancing[name] {
		for _, v := range vals {
			if v.Kind == Array {
				c.e.tick(len(v.Arr.V) / 8)
			}
		}
	}
	if c.e.Plain || !samely[name] || c.stopped() {
		return s.apply(c, vals)
	}
	if running[name] && len(vals) == 1 {
		if v, ok := c.ran(name, vals[0]); ok {
			return v
		}
	}
	key, areas := c.callKey(name, vals)
	if key == "" {
		return s.apply(c, vals)
	}
	if v, ok := c.e.kept.calls[key]; ok {
		return v
	}
	v := s.apply(c, vals)
	if c.stopped() || unknownValue(v) || v.Kind == Ref || v.Kind == Array && len(v.Arr.V) > 1<<16 {
		return v
	}
	if c.e.kept.calls == nil || len(c.e.kept.calls) >= 1<<14 {
		c.e.kept.calls = map[string]Value{}
	}
	c.stand(areas)
	if c.e.kept.calls == nil { // standsOn began again
		c.e.kept.calls = map[string]Value{}
	}
	c.e.kept.calls[key] = v
	return v
}

func (c *ctx) stand(areas []blockKey) {
	for _, a := range areas {
		c.e.kept.standsOn(a)
	}
}

// callKey names a call by all that its result hangs on; "" for one not worth keeping.
func (c *ctx) callKey(name string, vals []Value) (string, []blockKey) {
	var b strings.Builder
	var areas []blockKey
	cells, wholly := 0, false
	b.WriteString(name)
	for _, on := range []bool{c.arr, c.array, c.named, c.direct, c.within, c.over} {
		b.WriteByte('0' + byte(b2f(on)))
	}
	for _, v := range vals {
		if v.Kind != Ref {
			if !writeValue(&b, v) {
				return "", nil
			}
			continue
		}
		if isExternal(v.Ref.Sheet) {
			return "", nil
		}
		sheet := c.e.lower(v.Ref.Sheet)
		b.WriteByte('r')
		b.WriteString(sheet)
		b.WriteByte(0)
		for _, a := range v.Ref.Areas {
			writeInts(&b, a.R1, a.C1, a.R2, a.C2)
			cells += a.Rows() * a.Cols()
			wholly = wholly || a.R2 == maxRows
			areas = append(areas, blockKey{sheet, a})
		}
	}
	if cells < keptFrom {
		return "", nil
	}
	if wholly && len(areas) > 0 {
		writeInts(&b, c.lastRow(areas[0].sheet))
	}
	writeInts(&b, int(c.e.texts.system))
	return b.String(), areas
}

// scan is a range gone through from its top to row upto.
type scan struct {
	total
	filled int
}

// ran is SUM, AVERAGE, MIN, MAX, COUNT or COUNTA of one range; ok is false where it is to
// be worked out as any other.
func (c *ctx) ran(name string, v Value) (Value, bool) {
	if v.Kind != Ref || len(v.Ref.Areas) != 1 || isExternal(v.Ref.Sheet) {
		return Value{}, false
	}
	a := c.bounded(v.Ref.Sheet, v.Ref.Areas[0])
	if a.Rows()*a.Cols() < keptFrom || a.Cols() < 1 || a.Rows() < 1 {
		return Value{}, false
	}
	counts := name == "COUNT" || name == "COUNTA" // which pass over errors, and the others end there
	key := blockKey{c.e.lower(v.Ref.Sheet), Area{a.R1, a.C1, -int(b2f(counts)), a.C2}}
	t := c.e.kept.scans[key]
	if t == nil || t.upto > a.R2 {
		// Do not ask for a dense column first when the book can
		// walk just the cells of a whole column that are there.
		_, sparse := c.e.book.(PresentBook)
		if (!sparse || v.Ref.Areas[0].R2 != maxRows) && (name == "SUM" || name == "AVERAGE" || name == "COUNT") {
			if v, ok := c.plainSum(name, v.Ref.Sheet, a); ok {
				return v, true
			}
		}
		t = &scan{total: total{upto: a.R1 - 1}}
	}
	if t.upto < a.R2 && t.err == nil {
		next := *t
		t = &next
		part := Area{t.upto + 1, a.C1, a.R2, a.C2}
		c.eachValue(Value{Kind: Ref, Ref: &RefV{Sheet: v.Ref.Sheet, Areas: []Area{part}}}, true, func(x Value, _ bool) bool {
			if x.Kind != Empty {
				t.filled++
			}
			switch {
			case x.Kind == Number:
				t.add(x.Num)
			case x.Kind == Error && !counts:
				t.err = &x
				return false
			}
			return true
		})
		if c.stopped() {
			return Value{}, true // what was met is the result
		}
		t.upto = a.R2
		if c.e.kept.scans == nil || len(c.e.kept.scans) >= 1<<14 {
			c.e.kept.scans = map[blockKey]*scan{}
		}
		c.e.kept.standsOn(blockKey{key.sheet, Area{a.R1, a.C1, maxRows, a.C2}})
		if c.e.kept.scans == nil {
			c.e.kept.scans = map[blockKey]*scan{}
		}
		c.e.kept.scans[key] = t
	}
	return t.of(name), true
}

// ranLeft is ran for SUBTOTAL and AGGREGATE, without the cells they leave out.
func (c *ctx) ranLeft(name string, v Value, without leaving) (Value, bool) {
	if c.e.Plain || !running[name] || v.Kind != Ref || len(v.Ref.Areas) != 1 || isExternal(v.Ref.Sheet) {
		return Value{}, false
	}
	a := c.bounded(v.Ref.Sheet, v.Ref.Areas[0])
	if a.Rows()*a.Cols() < keptFrom || a.Cols() < 1 || a.Rows() < 1 {
		return Value{}, false
	}
	counts := name == "COUNT" || name == "COUNTA"
	sheet := c.e.lower(v.Ref.Sheet)
	key := blockKey{fmt.Sprintf("%s\x00%v", sheet, without), Area{a.R1, a.C1, -int(b2f(counts)), a.C2}}
	t := &scan{total: total{upto: a.R1 - 1}}
	if was := c.e.kept.scans[key]; was != nil && was.upto <= a.R2 {
		*t = *was
	}
	if t.upto < a.R2 {
		// All of it is read, an error or not, as something further down may be unknown.
		for _, x := range c.left(v.Ref.Sheet, Area{t.upto + 1, a.C1, a.R2, a.C2}, without).V {
			if x.Kind != Empty {
				t.filled++
			}
			switch {
			case x.Kind == Number:
				t.add(x.Num)
			case x.Kind == Error && !counts && t.err == nil:
				t.err = &x
			}
		}
		if c.stopped() {
			return Value{}, true
		}
		t.upto = a.R2
		c.e.kept.standsOn(blockKey{sheet, Area{a.R1, a.C1, maxRows, a.C2}})
		if c.e.kept.scans == nil || len(c.e.kept.scans) >= 1<<14 {
			c.e.kept.scans = map[blockKey]*scan{}
		}
		c.e.kept.scans[key] = t
	}
	return t.of(name), true
}

// of is what one of the functions gives for what was gone through.
func (t *scan) of(name string) Value {
	switch {
	case t.err != nil:
		return *t.err
	case name == "COUNT":
		return num(float64(t.n))
	case name == "COUNTA":
		return num(float64(t.filled))
	case name == "SUM":
		return num(t.sum())
	case name == "AVERAGE" && t.n == 0:
		return errv(ErrDiv0)
	case name == "AVERAGE":
		return num(t.sum() / float64(t.n))
	case t.n == 0:
		return num(0)
	case name == "MIN":
		return num(t.low)
	}
	return num(t.high)
}

// sortedNumbers are the numbers of a range from the lowest up, or the error it holds.
type sortedNumbers struct {
	xs  []float64
	err *Value
}

// inOrder gives the numbers of one argument sorted, for the functions that ask where one
// stands among them (RANK, LARGE, PERCENTILE). They are not to be written to.
func (c *ctx) inOrder(v Value) ([]float64, *Value) {
	key := ""
	var areas []blockKey
	if v.Kind == Ref && !c.e.Plain && !c.stopped() {
		if key, areas = c.callKey("", []Value{v}); key != "" {
			if s := c.e.kept.sorted[key]; s != nil {
				return s.xs, s.err
			}
		}
	}
	xs, err := c.numbers([]Value{v}, false)
	s := &sortedNumbers{xs, err}
	if err == nil {
		if v.Kind != Ref {
			s.xs = stdslices.Clone(xs)
		}
		c.e.tick(len(xs) / 2)
		sort.Float64s(s.xs)
	}
	if key != "" && !c.stopped() {
		c.stand(areas)
		if c.e.kept.sorted == nil || len(c.e.kept.sorted) >= 64 {
			c.e.kept.sorted = map[string]*sortedNumbers{}
		}
		c.e.kept.sorted[key] = s
	}
	return s.xs, s.err
}

// plainSum adds up a run of a column that starts where none did before, as =SUM(B2:B$9)
// does in every row: from its own first number on, for the last digit of a sum hangs on
// the order.
func (c *ctx) plainSum(name, sheet string, a Area) (Value, bool) {
	if a.C1 != a.C2 {
		return Value{}, false
	}
	k := c.e.column(sheet, a.C1, a.R1, a.R2, false)
	if k == nil || k.oddIn(a.R1, a.R2) > 0 {
		return Value{}, false
	}
	p := &k.plain
	if p.upto == 0 {
		p.first = -1
	}
	n := int32(0)
	if p.upto > 0 {
		n = p.n[p.upto-1]
	}
	for ; p.upto < len(k.v); p.upto++ {
		x := 0.0
		switch v := &k.v[p.upto]; v.Kind {
		case Number:
			x = v.Num
			n++
		case Error:
			if p.first < 0 {
				p.first = p.upto
			}
		}
		p.x, p.n = append(p.x, x), append(p.n, n)
	}
	from, to := a.R1-k.r1, a.R2-k.r1
	count := p.n[to]
	if from > 0 {
		count -= p.n[from-1]
	}
	if name == "COUNT" {
		return num(float64(count)), true
	}
	if p.first >= 0 {
		return Value{}, false
	}
	if count == 0 {
		if name == "AVERAGE" {
			return errv(ErrDiv0), true
		}
		return num(0), true
	}
	last := from + sort.Search(to-from, func(i int) bool { return p.n[from+i] == p.n[to] })
	c.e.tick((last - from) / 32)
	s := 0.0
	for _, x := range p.x[from:last] {
		s += x
	}
	if s = nearZero(s, p.x[last]); name == "AVERAGE" {
		s /= float64(count)
	}
	return num(s), true
}
