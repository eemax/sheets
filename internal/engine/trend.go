package engine

import (
	"math"
	"math/big"
)

// TREND, LINEST, GROWTH and LOGEST: a line through values by least squares.
// Excel finds it by QR decomposition in doubles; here it is worked out from the
// sums, in numbers long enough that nothing is lost in them, so the two agree
// but for the last digits. Columns that depend on others are left out as Excel
// leaves them out, where it was seen to.

// longPrec is the bits a sum of products of doubles is kept in.
const longPrec = 512

func long(x float64) *big.Float        { return new(big.Float).SetPrec(longPrec).SetFloat64(x) }
func longOf() *big.Float               { return new(big.Float).SetPrec(longPrec) }
func times(a, b *big.Float) *big.Float { return longOf().Mul(a, b) }

func double(x *big.Float) float64 {
	f, _ := x.Float64()
	return f + 0
}

// tiny tells whether x is nothing beside y, by the bits between them.
func tiny(x, y *big.Float, bits int) bool {
	return x.Sign() == 0 || y.Sign() != 0 && x.MantExp(nil) < y.MantExp(nil)-bits
}

// line is what least squares finds.
type line struct {
	b         []float64 // of each variable; 0 for one left out
	intercept float64
	left      []bool // the variables left out
	flat      bool   // one of them is the same all along

	seB        []float64
	seI        float64
	reg, resid float64
	df, rank   int
	perfect    bool // it goes through every point
	near       bool // through every point but for what a double cannot hold
}

const (
	dependent  = "columns that depend on each other, where Excel's choice of the one to leave out is not known, are not supported"
	tooFewRows = "a line through fewer values than it has coefficients is not supported"
)

// fit draws the line. x holds each variable's values.
func fit(y []float64, x [][]float64, constant bool) (l line, why string) {
	n, k := len(y), len(x)
	least := k
	if constant {
		least++
	}
	if n < least && (n != 1 || k != 1) {
		return l, tooFewRows
	}
	sum := func(a, b []float64) *big.Float {
		s, p := longOf(), new(big.Float).SetPrec(106)
		for i, v := range a {
			if b == nil {
				s.Add(s, long(v))
			} else {
				s.Add(s, p.Mul(long(v), long(b[i])))
			}
		}
		return s
	}
	rows := long(float64(n))
	sy, sx := sum(y, nil), make([]*big.Float, k)
	for i := range x {
		sx[i] = sum(x[i], nil)
	}
	// moment is n times the sum of products around the means, or the plain sum
	// of products of a line through 0.
	moment := func(a, b []float64, sa, sb *big.Float) *big.Float {
		s := sum(a, b)
		if constant {
			s.Sub(s.Mul(s, rows), times(sa, sb))
		}
		return s
	}
	// The table of Gauss and Jordan: the moments, those with y, and the inverse.
	m, own := make([][]*big.Float, k), make([]*big.Float, k)
	for i := range m {
		m[i] = make([]*big.Float, 2*k+1)
		for j := range k {
			m[i][j] = moment(x[i], x[j], sx[i], sx[j])
			m[i][k+1+j] = longOf()
		}
		m[i][k], own[i] = moment(x[i], y, sx[i], sy), longOf().Set(m[i][i])
		m[i][k+1+i].SetInt64(1)
	}
	with := make([]*big.Float, k)
	for i := range m {
		with[i] = longOf().Set(m[i][k])
	}
	l.left = make([]bool, k)
	done := make([]bool, k)
	for {
		at := -1
		for i := range m {
			if !done[i] && !l.left[i] && !tiny(m[i][i], own[i], 400) && (at < 0 || m[i][i].Cmp(m[at][at]) > 0) {
				at = i
			}
		}
		if at < 0 {
			break
		}
		if tiny(m[at][at], own[at], 45) {
			return l, dependent // or not quite: a double cannot tell
		}
		p := longOf().Set(m[at][at])
		for j := range m[at] {
			m[at][j].Quo(m[at][j], p)
		}
		for i := range m {
			if i == at || m[i][at].Sign() == 0 {
				continue
			}
			f := longOf().Set(m[i][at])
			for j := range m[i] {
				m[i][j].Sub(m[i][j], times(f, m[at][j]))
			}
		}
		done[at] = true
		l.rank++
	}
	for i := range m {
		if done[i] {
			continue
		}
		l.left[i] = true
		if own[i].Sign() == 0 {
			l.flat = true
			continue
		}
		// It is a multiple of one that stays, and smaller: that much was seen.
		of := -1
		for j := range m {
			if done[j] && !tiny(m[j][i], long(1), 300) {
				if of >= 0 {
					return l, dependent
				}
				of = j
			}
		}
		if of < 0 || tiny(longOf().Sub(own[i], own[of]), own[of], 40) {
			return l, dependent
		}
	}
	l.b, l.seB = make([]float64, k), make([]float64, k)
	reg, mid := longOf(), longOf().Set(sy)
	for i := range m {
		if done[i] {
			l.b[i] = double(m[i][k])
			reg.Add(reg, times(m[i][k], with[i]))
			mid.Sub(mid, times(m[i][k], sx[i]))
		}
	}
	total := moment(y, y, sy, sy)
	resid := longOf().Sub(total, reg)
	l.perfect = tiny(resid, total, 300)
	l.near = !l.perfect && tiny(resid, total, 70)
	l.df = n - l.rank
	if constant {
		l.df = max(0, l.df-1)
		l.intercept = double(mid.Quo(mid, rows))
		reg.Quo(reg, rows)
		resid.Quo(resid, rows)
	}
	if l.reg = double(reg); l.perfect {
		return l, ""
	}
	l.resid = double(resid)
	if l.df == 0 {
		return l, tooFewRows
	}
	s2 := longOf().Quo(resid, long(float64(l.df)))
	at0 := longOf()
	for i := range m {
		if !done[i] {
			continue
		}
		v := times(s2, m[i][k+1+i])
		if constant {
			v.Mul(v, rows)
		}
		l.seB[i] = math.Sqrt(double(v))
		for j := range m {
			if done[j] {
				at0.Add(at0, times(times(sx[i], sx[j]), m[i][k+1+j]))
			}
		}
	}
	if constant {
		at0.Add(at0, long(1))
		l.seI = math.Sqrt(double(at0.Quo(at0.Mul(at0, s2), rows)))
	}
	return l, ""
}

// at is the line's value for one row of the variables.
func (l *line) at(x []float64) float64 {
	v := long(l.intercept)
	for i, b := range l.b {
		if !l.left[i] {
			v.Add(v, times(long(b), long(x[i])))
		}
	}
	return double(v)
}

func init() {
	reg("TREND", &fnSpec{min: 1, max: 4, args: []argKind{aArr, aArr, aArr, aVal}, lazy: func(c *ctx, a []*node) Value { return lazyFit(c, a, true, false) }})
	reg("GROWTH", &fnSpec{min: 1, max: 4, args: []argKind{aArr, aArr, aArr, aVal}, lazy: func(c *ctx, a []*node) Value { return lazyFit(c, a, true, true) }})
	reg("LINEST", &fnSpec{min: 1, max: 4, args: []argKind{aArr, aArr, aVal}, lazy: func(c *ctx, a []*node) Value { return lazyFit(c, a, false, false) }})
	reg("LOGEST", &fnSpec{min: 1, max: 4, args: []argKind{aArr, aArr, aVal}, lazy: func(c *ctx, a []*node) Value { return lazyFit(c, a, false, true) }})
}

// fitKey names a line by where the values it goes through are in memory: those of a kept
// column stay where they are, and while the key is kept nothing else can be there.
type fitKey struct {
	y, x       *Value
	n, m, rows int
	constant   bool
	logs       bool
}

type fitted struct {
	line line
	why  string
}

// fitted tells whether a line was put through some values, which are all numbers then.
func (c *ctx) fitted(x *Arr) bool {
	if len(x.V) < keptFrom {
		return false
	}
	for k := range c.e.kept.fits {
		if k.y == &x.V[0] && k.n == len(x.V) || k.x == &x.V[0] && k.m == len(x.V) {
			return true
		}
	}
	return false
}

// lazyFit is TREND, and with logs GROWTH, which read a line on; or LINEST, and
// with logs LOGEST, which give what it is made of.
func lazyFit(c *ctx, a []*node, on, logs bool) Value {
	arrays := 2
	if on {
		arrays = 3
	}
	var given [3]*Arr
	bad := false // some value is no number
	for i := 0; i < arrays && i < len(a); i++ {
		if a[i].kind == nMissing {
			if i == 0 {
				return errv(ErrValue)
			}
			continue
		}
		v := c.child(true).eval(a[i])
		switch {
		case v.Kind == Error:
			return v
		case v.Kind == Ref && len(v.Ref.Areas) != 1, v.Kind == Func:
			return errv(ErrValue)
		case c.wholeRef(v), v.Kind == Array && v.Arr.Full != 0:
			return c.unfollowed()
		}
		x := c.toArr(v)
		if given[i] = x; c.fitted(x) {
			continue
		}
		c.spend(len(x.V))
		for _, e := range x.V {
			if unknownValue(e) || e.Kind == Error && e.Str == ErrCycle {
				return c.fail(e)
			}
			bad = bad || e.Kind != Number
		}
	}
	var flags [2]bool
	for i := range flags {
		flags[i] = i == 0
		k := arrays + i
		if k >= len(a) || a[k].kind == nMissing {
			continue
		}
		v := c.child(true).eval(a[k])
		if v.Kind == Array || isMulti(v) {
			return c.fail(unsupported("whether a line has a constant, given as several values, is not supported"))
		}
		b, err := toBool(c.child(true).scalar(v))
		if err != nil {
			return c.known(*err)
		}
		flags[i] = b
	}
	if bad {
		return errv(ErrValue)
	}
	constant, stats := flags[0], flags[1]
	ys := given[0]
	n := len(ys.V)
	key, xs := fitKey{y: &ys.V[0], n: n, constant: constant, logs: logs}, given[1]
	if xs != nil {
		key.x, key.m, key.rows = &xs.V[0], len(xs.V), xs.Rows
	}
	kept, known := c.e.kept.fits[key]
	var y []float64
	if !known {
		c.spend(n)
		y = make([]float64, n)
		for i, v := range ys.V {
			if y[i] = v.Num; logs {
				if v.Num <= 0 {
					return errv(ErrNum)
				}
				y[i] = math.Log(v.Num)
			}
		}
	}
	// variables reads the variables from an array: each its values. It has
	// one of the shape of the values, or several beside a column of values, or
	// below a row of them.
	k, several, byRow := 1, false, ys.Rows == 1
	switch {
	case xs == nil:
		xs = c.newArr(ys.Rows, ys.Cols)
		for i := range xs.V {
			xs.V[i] = num(float64(i + 1))
		}
	case xs.Rows == ys.Rows && xs.Cols == ys.Cols:
	case n == 1:
		return c.fail(unsupported(tooFewRows))
	case ys.Cols == 1 && xs.Rows == n:
		k, several = xs.Cols, true
	case ys.Rows == 1 && xs.Cols == n:
		k, several = xs.Rows, true
	default:
		return errv(ErrRef)
	}
	variables := func(x *Arr) [][]float64 {
		out := make([][]float64, k)
		for i := range out {
			switch {
			case !several:
				for _, v := range x.V {
					out[i] = append(out[i], v.Num)
				}
			case byRow:
				for j := range x.Cols {
					out[i] = append(out[i], x.At(i, j).Num)
				}
			default:
				for j := range x.Rows {
					out[i] = append(out[i], x.At(j, i).Num)
				}
			}
		}
		return out
	}
	if k*k*n > 10_000_000 {
		return c.fail(unsupported("a line through this many values is not supported"))
	}
	l, why := kept.line, kept.why
	if !known {
		c.spend(k * k * n)
		l, why = fit(y, variables(xs), constant)
		if key.x != nil && n >= keptFrom && !c.e.Plain && !c.stopped() {
			if c.e.kept.fits == nil || len(c.e.kept.fits) >= 8 {
				c.e.kept.fits = map[fitKey]fitted{}
			}
			c.e.kept.fits[key] = fitted{l, why}
		}
	}
	if why != "" {
		return c.fail(unsupported(why))
	}
	fits := func(v float64) bool { return !math.IsInf(v, 0) && !math.IsNaN(v) }
	if on {
		to := given[2]
		if to == nil {
			to = xs
		}
		rows, cols := to.Rows, to.Cols
		if several {
			if byRow && to.Rows != k || !byRow && to.Cols != k {
				return errv(ErrRef)
			}
			if byRow {
				rows = 1
			} else {
				cols = 1
			}
		}
		out := c.newArr(rows, cols)
		news, one := variables(to), make([]float64, k)
		for i := range out.V {
			for j := range one {
				one[j] = news[j][i]
			}
			v := l.at(one)
			if logs {
				v = math.Exp(v)
			}
			if !fits(v) {
				if len(out.V) > 1 {
					return c.fail(unsupported("a line that leaves the range of numbers for some of several values is not supported"))
				}
				return errv(ErrNum)
			}
			out.V[i] = num(flush(v))
		}
		return arrOf(out)
	}
	of := func(v float64) Value {
		if logs {
			v = math.Exp(v)
		}
		if !fits(v) {
			return errv(ErrNum)
		}
		return num(flush(v))
	}
	height := 1
	if stats {
		height = 5
	}
	out := c.newArr(height, k+1)
	for i := range out.V {
		out.V[i] = errv(ErrNA)
	}
	for i, b := range l.b {
		out.V[k-1-i] = of(b)
	}
	out.V[k] = of(l.intercept)
	if !stats {
		return arrOf(out)
	}
	if l.flat && n > 1 {
		// Excel's own figures are off then: a column of fives beside 1 to 8
		// makes the line fit better than without.
		return c.fail(unsupported("the statistics of a line with a column that is the same all along are not supported"))
	}
	whole := func(xs *Arr) bool { return !xs.has(func(v Value) bool { return v.Num != math.Trunc(v.Num) }) }
	if l.near || l.perfect && (logs || !whole(ys) || !whole(xs)) {
		return c.fail(unsupported("the statistics of a line through every point are what rounding leaves in Excel, which is not known"))
	}
	set := func(row, col int, v Value) { out.V[row*(k+1)+col] = v }
	for i, s := range l.seB {
		set(1, k-1-i, num(s))
	}
	if constant {
		set(1, k, num(l.seI))
	}
	set(2, 1, num(math.Sqrt(l.resid/float64(max(l.df, 1)))))
	set(3, 1, num(float64(l.df)))
	set(4, 0, num(l.reg))
	set(4, 1, num(l.resid))
	if l.perfect {
		set(2, 0, num(1))
		set(3, 0, errv(ErrNum))
	} else {
		set(2, 0, num(l.reg/(l.reg+l.resid)))
		set(3, 0, num(l.reg/float64(l.rank)/(l.resid/float64(l.df))))
	}
	return arrOf(out)
}
