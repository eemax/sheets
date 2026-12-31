package engine

import (
	"math"
	"math/rand"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
)

// collect gathers the numbers of aggregate arguments, as SUM does: in
// references and arrays only numbers count (text, logical values and
// blanks are skipped); typed directly, logical values and text that reads
// as a number count too, other text is #VALUE!. With all, text and
// logical values in references count as well (as 0 and 1), as the A
// functions do (STDEVA(D1:D8)); those take only the numbers of an array,
// though: MAXA({-1,"5"}) is -1, VARPA({1,TRUE,"a"}) is 0. Errors stop it,
// unless skipErr.
func (c *ctx) collect(a []Value, all, skipErr bool, fn func(x float64)) *Value {
	var bad *Value
	for _, v := range a {
		if isMissing(v) {
			continue
		}
		all := all && v.Kind != Array
		c.eachValue(v, true, func(x Value, fromRef bool) bool {
			switch x.Kind {
			case Number:
				fn(x.Num)
			case Error:
				if skipErr {
					return true
				}
				bad = &x
				return false
			case Bool:
				if !fromRef || all {
					if x.Bool {
						fn(1)
					} else {
						fn(0)
					}
				}
			case Text:
				if fromRef {
					if all {
						fn(0)
					}
					return true
				}
				n, err := toNumber(x)
				if err != nil {
					bad = err
					return false
				}
				fn(n)
			case Empty:
				if !fromRef {
					fn(0) // an argument left empty: AVERAGE(,4) is 2
				}
			}
			return true
		})
		if bad != nil {
			return bad
		}
	}
	return nil
}

func (c *ctx) numbers(a []Value, all bool) ([]float64, *Value) {
	var xs []float64
	err := c.collect(a, all, false, func(x float64) {
		c.e.space.reserve(1, 1)
		xs = append(xs, x)
	})
	return xs, err
}

func aggregate(all bool, f func(xs []float64) Value) *fnSpec {
	return &fnSpec{min: 1, max: -1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value {
		xs, err := c.numbers(a, all)
		if err != nil {
			return *err
		}
		return f(xs)
	}}
}

// sum adds up as SUM does: the last addition alone turns a tiny remainder
// into 0 (see nearZero): SUM(0.1,0.2,-0.3) is 0, and
// SUM(0.1,0.2,-0.3,1E-17) is 6.55E-17.
func sum(xs []float64) float64 {
	s := 0.0
	for i, x := range xs {
		if i == len(xs)-1 {
			return nearZero(s, x)
		}
		s += x
	}
	return s
}

// ofCells is what a function that reads cells alone gives for an array:
// #VALUE! for each of its values.
func (c *ctx) ofCells(a *Arr) Value {
	out := c.newArr(a.Rows, a.Cols)
	for i := range out.V {
		out.V[i] = errv(ErrValue)
	}
	return arrOf(tailed(out, a.Full))
}

func mean(xs []float64) float64 { return sum(xs) / float64(len(xs)) }

func variance(xs []float64, sample bool) Value {
	n := float64(len(xs))
	if n == 0 || sample && n < 2 {
		return errv(ErrDiv0)
	}
	m := mean(xs)
	ss := 0.0
	for _, x := range xs {
		ss += (x - m) * (x - m)
	}
	if sample {
		return num(ss / (n - 1))
	}
	return num(ss / n)
}

func init() {
	reg("SUM", &fnSpec{min: 1, max: -1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value {
		var t total
		if err := c.collect(a, false, false, t.add); err != nil {
			return *err
		}
		return num(t.sum())
	}})
	reg("SUMSQ", aggregate(false, func(xs []float64) Value {
		s := 0.0
		for _, x := range xs {
			s += x * x
		}
		return num(flush(s))
	}))
	reg("PRODUCT", aggregate(false, func(xs []float64) Value {
		if len(xs) == 0 {
			return num(0)
		}
		p := 1.0
		for _, x := range xs {
			p *= x
		}
		return num(flush(p))
	}))
	avg := func(xs []float64) Value {
		if len(xs) == 0 {
			return errv(ErrDiv0)
		}
		return num(mean(xs))
	}
	reg("AVERAGE", aggregate(false, avg))
	// AVERAGEA counts an array's texts as 0, alone of the A functions, but
	// not its logical values: AVERAGEA({1,"3"}) is 0.5, AVERAGEA({1,TRUE}) 1.
	reg("AVERAGEA", &fnSpec{min: 1, max: -1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value {
		xs, err := c.numbers(a, true)
		if err != nil {
			return *err
		}
		for _, v := range a {
			if v.Kind == Array {
				for _, x := range v.Arr.V {
					if x.Kind == Text {
						c.e.space.reserve(1, 1)
						xs = append(xs, 0)
					}
				}
			}
		}
		return avg(xs)
	}})
	extreme := func(isMax bool) func(xs []float64) Value {
		return func(xs []float64) Value {
			if len(xs) == 0 {
				return num(0)
			}
			m := xs[0]
			for _, x := range xs[1:] {
				if isMax && x > m || !isMax && x < m {
					m = x
				}
			}
			return num(m)
		}
	}
	reg("MAX", aggregate(false, extreme(true)))
	reg("MIN", aggregate(false, extreme(false)))
	reg("MAXA", aggregate(true, extreme(true)))
	reg("MINA", aggregate(true, extreme(false)))
	reg("MEDIAN", aggregate(false, func(xs []float64) Value {
		if len(xs) == 0 {
			return errv(ErrNum)
		}
		s := append([]float64(nil), xs...)
		sort.Float64s(s)
		n := len(s)
		if n%2 == 1 {
			return num(s[n/2])
		}
		if m := s[n/2-1] + s[n/2]; !math.IsInf(m, 0) {
			return num(m / 2)
		}
		return num(s[n/2-1]/2 + s[n/2]/2) // MEDIAN(9E+307,9E+307)
	}))
	mode := func(xs []float64) Value {
		times := make(map[float64]int, len(xs))
		for _, x := range xs {
			times[x]++
		}
		best, count := 0.0, 1
		for _, x := range xs { // the first of those there as often
			if n := times[x]; n > count {
				best, count = x, n
			}
		}
		if count < 2 {
			return errv(ErrNA)
		}
		return num(best)
	}
	reg("MODE MODE.SNGL", &fnSpec{min: 1, max: -1, args: []argKind{aArr}, f: func(c *ctx, a []Value) Value {
		// Only numbers count, also among values given directly, where the
		// other aggregates read TRUE and "1": MODE("1",1,2) is #N/A,
		// MODE("a",1,1) is 1.
		var kept []Value
		for _, v := range a {
			switch {
			case c.blankCell(v):
				return errv(ErrValue)
			case isMissing(v):
				return errv(ErrValue)
			case v.Kind != Text && v.Kind != Bool:
				kept = append(kept, v)
			}
		}
		xs, err := c.numbers(kept, false)
		if err != nil {
			return *err
		}
		return mode(xs)
	}})
	reg("VAR VAR.S", aggregate(false, func(xs []float64) Value { return variance(xs, true) }))
	reg("VARP VAR.P", aggregate(false, func(xs []float64) Value { return variance(xs, false) }))
	reg("VARA", aggregate(true, func(xs []float64) Value { return variance(xs, true) }))
	reg("VARPA", aggregate(true, func(xs []float64) Value { return variance(xs, false) }))
	sd := func(sample bool) func(xs []float64) Value {
		return func(xs []float64) Value {
			v := variance(xs, sample)
			if v.Kind == Error {
				return v
			}
			return num(math.Sqrt(v.Num))
		}
	}
	reg("STDEV STDEV.S", aggregate(false, sd(true)))
	reg("STDEVP STDEV.P", aggregate(false, sd(false)))
	reg("STDEVA", aggregate(true, sd(true)))
	reg("STDEVPA", aggregate(true, sd(false)))
	reg("AVEDEV", aggregate(false, func(xs []float64) Value {
		if len(xs) == 0 {
			return errv(ErrNum)
		}
		m := mean(xs)
		s := 0.0
		for _, x := range xs {
			s += math.Abs(x - m)
		}
		return num(s / float64(len(xs)))
	}))
	reg("DEVSQ", aggregate(false, func(xs []float64) Value {
		if len(xs) == 0 {
			return errv(ErrNum)
		}
		m := mean(xs)
		s := 0.0
		for _, x := range xs {
			s += (x - m) * (x - m)
		}
		return num(flush(s))
	}))
	reg("GEOMEAN", aggregate(false, func(xs []float64) Value {
		if len(xs) == 0 {
			return errv(ErrNum)
		}
		s := 0.0
		for _, x := range xs {
			if x <= 0 {
				return errv(ErrNum)
			}
			s += math.Log(x)
		}
		return num(math.Exp(s / float64(len(xs))))
	}))
	reg("HARMEAN", aggregate(false, func(xs []float64) Value {
		if len(xs) == 0 {
			return errv(ErrNA) // GEOMEAN of no numbers is #NUM!
		}
		s := 0.0
		for _, x := range xs {
			if x <= 0 {
				return errv(ErrNum)
			}
			s += 1 / x
		}
		return num(float64(len(xs)) / s)
	}))
	reg("COUNT", &fnSpec{min: 1, max: -1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value {
		n := 0
		for _, v := range a {
			if isMissing(v) {
				continue
			}
			c.eachValue(v, true, func(x Value, fromRef bool) bool {
				switch x.Kind {
				case Number:
					n++
				case Bool, Empty: // COUNT(,) is 2
					if !fromRef {
						n++
					}
				case Text:
					if !fromRef {
						if _, ok := textNumber(x.Str); ok {
							n++
						}
					}
				}
				return true
			})
		}
		return num(float64(n))
	}})
	reg("COUNTA", &fnSpec{min: 1, max: -1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value {
		n := 0
		for _, v := range a {
			if isMissing(v) {
				continue
			}
			c.eachValue(v, true, func(x Value, fromRef bool) bool {
				// An array's blanks count, a range's do not:
				// COUNTA(TOCOL(D1:D3)) is 3.
				if x.Kind != Empty || !fromRef || v.Kind == Array {
					n++
				}
				return true
			})
		}
		return num(float64(n))
	}})
	reg("COUNTBLANK", &fnSpec{min: 1, max: 1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value {
		if a[0].Kind == Array {
			return c.ofCells(a[0].Arr)
		}
		if a[0].Kind == Error {
			return a[0]
		}
		if a[0].Kind != Ref {
			return errv(ErrValue)
		}
		n := 0
		total := 0
		for _, ar := range a[0].Ref.Areas {
			total += ar.Rows() * ar.Cols()
		}
		filled := 0
		c.eachValue(a[0], true, func(x Value, _ bool) bool {
			if x.Kind == Text && x.Str == "" {
				n++
			}
			if x.Kind != Empty {
				filled++
			}
			return true
		})
		return num(float64(total - filled + n))
	}})
	kth := func(largest bool) *fnSpec {
		return &fnSpec{min: 2, max: 2, args: []argKind{aRef, aVal}, f: func(c *ctx, a []Value) Value {
			s, err := c.inOrder(a[0])
			if err != nil {
				return *err
			}
			k, err := toNumber(a[1])
			if err != nil {
				return *err
			}
			// k runs from 1 to the count, and a fraction goes to the smaller
			// number: LARGE(x,1.5) is the second largest, SMALL(x,1.5) the
			// smallest, LARGE(x,0.5) #NUM!.
			if !(k >= 1 && k <= float64(len(s))) {
				return errv(ErrNum)
			}
			ki := int(k)
			if largest {
				ki = int(math.Ceil(k))
			}
			if largest {
				return num(s[len(s)-ki])
			}
			return num(s[ki-1])
		}}
	}
	reg("LARGE", kth(true))
	reg("SMALL", kth(false))
	rank := func(mean bool) *fnSpec {
		return &fnSpec{min: 2, max: 3, args: []argKind{aVal, aRef, aVal}, f: func(c *ctx, a []Value) Value {
			x, err := toNumber(a[0])
			if err != nil {
				return *err
			}
			xs, err := c.inOrder(a[1])
			if err != nil {
				return *err
			}
			if order, ok := opt(a, 2); ok && order.Kind == Text {
				return errv(ErrValue) // RANK(4,x,"1") too
			}
			asc, err := numArg(a, 2, 0)
			if err != nil {
				return *err
			}
			less := sort.SearchFloat64s(xs, x)
			same := sort.Search(len(xs)-less, func(i int) bool { return xs[less+i] > x })
			before := less
			if asc == 0 {
				before = len(xs) - less - same
			}
			if same == 0 {
				return errv(ErrNA)
			}
			if mean {
				// Ties share the mean of the ranks they take: the numbers 4, 4
				// after three larger ones rank 4.5 each.
				return num(float64(before+1) + float64(same-1)/2)
			}
			return num(float64(before + 1))
		}}
	}
	reg("RANK RANK.EQ", rank(false))
	reg("RANK.AVG", rank(true))
	pct := func(exclusive bool, quart bool) *fnSpec {
		return &fnSpec{min: 2, max: 2, args: []argKind{aRef, aVal}, f: func(c *ctx, a []Value) Value {
			xs, err := c.inOrder(a[0])
			if err != nil {
				return *err
			}
			k, err := toNumber(a[1])
			if err != nil {
				return *err
			}
			if quart {
				if k < 0 { // QUARTILE(x,-0.5) is not QUARTILE(x,0)
					return errv(ErrNum)
				}
				k = math.Trunc(k)
				if k < 0 || k > 4 || exclusive && (k <= 0 || k >= 4) {
					return errv(ErrNum)
				}
				k /= 4
			}
			return percentile(xs, k, exclusive)
		}}
	}
	reg("PERCENTILE PERCENTILE.INC", pct(false, false))
	reg("PERCENTILE.EXC", pct(true, false))
	reg("QUARTILE QUARTILE.INC", pct(false, true))
	reg("QUARTILE.EXC", pct(true, true))
	paired := func(f func(xs, ys []float64) Value) *fnSpec {
		return &fnSpec{min: 2, max: 2, args: []argKind{aArr, aArr}, f: func(c *ctx, a []Value) Value {
			if c.blankCell(a[0]) || c.blankCell(a[1]) {
				return errv(ErrValue)
			}
			x, y, bad := c.twoArrays(a)
			if bad != nil {
				return *bad
			}
			var xs, ys []float64
			for i := range x.V {
				if x.V[i].Kind == Error {
					return x.V[i]
				}
				if y.V[i].Kind == Error {
					return y.V[i]
				}
				if x.V[i].Kind == Number && y.V[i].Kind == Number {
					xs, ys = append(xs, x.V[i].Num), append(ys, y.V[i].Num)
				}
			}
			return f(xs, ys)
		}}
	}
	cov := func(xs, ys []float64) (float64, float64, float64) {
		mx, my := mean(xs), mean(ys)
		var sxy, sxx, syy float64
		for i := range xs {
			sxy += (xs[i] - mx) * (ys[i] - my)
			sxx += (xs[i] - mx) * (xs[i] - mx)
			syy += (ys[i] - my) * (ys[i] - my)
		}
		return sxy, sxx, syy
	}
	reg("CORREL PEARSON", paired(func(xs, ys []float64) Value {
		if len(xs) < 2 {
			return errv(ErrDiv0)
		}
		sxy, sxx, syy := cov(xs, ys)
		if sxx == 0 || syy == 0 {
			return errv(ErrDiv0)
		}
		return num(sxy / math.Sqrt(sxx*syy))
	}))
	reg("RSQ", paired(func(xs, ys []float64) Value {
		if len(xs) < 2 {
			return errv(ErrDiv0)
		}
		sxy, sxx, syy := cov(xs, ys)
		if sxx == 0 || syy == 0 {
			return errv(ErrDiv0)
		}
		r := sxy / math.Sqrt(sxx*syy)
		return num(r * r)
	}))
	// SLOPE(known_y, known_x)
	reg("SLOPE", paired(func(ys, xs []float64) Value {
		if len(xs) < 2 {
			return errv(ErrDiv0)
		}
		sxy, sxx, _ := cov(xs, ys)
		if sxx == 0 {
			return errv(ErrDiv0)
		}
		return num(sxy / sxx)
	}))
	reg("INTERCEPT", paired(func(ys, xs []float64) Value {
		if len(xs) < 2 {
			return errv(ErrDiv0)
		}
		sxy, sxx, _ := cov(xs, ys)
		if sxx == 0 {
			return errv(ErrDiv0)
		}
		return num(mean(ys) - sxy/sxx*mean(xs))
	}))
	reg("COVARIANCE.P COVAR", paired(func(xs, ys []float64) Value {
		if len(xs) == 0 {
			return errv(ErrDiv0)
		}
		sxy, _, _ := cov(xs, ys)
		return num(sxy / float64(len(xs)))
	}))
	reg("COVARIANCE.S", paired(func(xs, ys []float64) Value {
		if len(xs) < 2 {
			return errv(ErrDiv0)
		}
		sxy, _, _ := cov(xs, ys)
		return num(sxy / float64(len(xs)-1))
	}))
	reg("FORECAST FORECAST.LINEAR", &fnSpec{min: 3, max: 3, args: []argKind{aVal, aArr, aArr}, f: func(c *ctx, a []Value) Value {
		x, err := toNumber(a[0])
		if err != nil {
			return *err
		}
		s := c.applied(fns["SLOPE"], "SLOPE", a[1:])
		i := c.applied(fns["INTERCEPT"], "INTERCEPT", a[1:])
		if s.Kind == Error {
			return s
		}
		if i.Kind == Error {
			return i
		}
		return num(i.Num + s.Num*x)
	}})

	reg("SUMPRODUCT", &fnSpec{min: 1, max: -1, args: []argKind{aArr}, f: func(c *ctx, a []Value) Value {
		for _, v := range a {
			if v.Kind == Error {
				return v
			}
			if c.blankCell(v) {
				return errv(ErrValue)
			}
		}
		arrs, full, ok := c.sideBySide(a)
		if !ok {
			return c.unfollowed()
		}
		for i := range arrs {
			if arrs[i] == nil || arrs[i].height() != arrs[0].height() || arrs[i].Rows != arrs[0].Rows || arrs[i].Cols != arrs[0].Cols {
				return errv(ErrValue)
			}
		}
		total, whole := 0.0, true
		for k := range arrs[0].V {
			p, spanned := num(1), false
			for _, ar := range arrs {
				x := ar.V[k]
				switch {
				case isSpan(x):
					spanned = true
					p = c.spanOp("*", p, x)
				case x.Kind == Error:
					return x
				case x.Kind != Number:
					x = num(0)
					fallthrough
				case isSpan(p):
					p = c.spanOp("*", p, x)
				default:
					p.Num *= x.Num
				}
			}
			if isSpan(p) || spanned && p.Kind != Number {
				return c.unfollowed()
			}
			whole = whole && p.Num == math.Trunc(p.Num)
			if full != 0 && k >= len(arrs[0].V)-arrs[0].Cols && p.Num != 0 {
				// The last row, a million times over.
				if !whole {
					return c.unfollowed()
				}
				p.Num *= float64(full - arrs[0].Rows + 1)
			}
			total += p.Num
		}
		return num(flush(total))
	}})
	sumx := func(f func(x, y float64) float64) *fnSpec {
		return &fnSpec{min: 2, max: 2, args: []argKind{aArr, aArr}, f: func(c *ctx, a []Value) Value {
			if c.blankCell(a[0]) || c.blankCell(a[1]) {
				return errv(ErrValue)
			}
			x, y, bad := c.twoArrays(a)
			if bad != nil {
				return *bad
			}
			// The first array's errors come before the second's.
			for _, arr := range []*Arr{x, y} {
				for _, v := range arr.V {
					if v.Kind == Error {
						return v
					}
				}
			}
			// An array without a number is #DIV/0!: SUMXMY2("3",1). Two with
			// numbers that never meet are 0: SUMXMY2({1,"a"},{"b",2}).
			for _, arr := range []*Arr{x, y} {
				numbers := 0
				for _, v := range arr.V {
					if v.Kind == Number {
						numbers++
					}
				}
				if numbers == 0 {
					return errv(ErrDiv0)
				}
			}
			s := 0.0
			for i := range x.V {
				if x.V[i].Kind == Number && y.V[i].Kind == Number {
					s += f(x.V[i].Num, y.V[i].Num)
				}
			}
			return num(flush(s))
		}}
	}
	reg("SUMX2MY2", sumx(func(x, y float64) float64 { return x*x - y*y }))
	reg("SUMX2PY2", sumx(func(x, y float64) float64 { return x*x + y*y }))
	reg("SUMXMY2", sumx(func(x, y float64) float64 { return (x - y) * (x - y) }))
	reg("MMULT", &fnSpec{min: 2, max: 2, args: []argKind{aArr, aArr}, f: func(c *ctx, a []Value) Value {
		// Anything but numbers, a blank included, makes the whole product
		// an error: MMULT({1,2;3,4},{1,"a";2,3}) is one #VALUE!. An error
		// value given directly comes first, then the first array's first
		// error or text, then the second's.
		for _, v := range a {
			if v.Kind == Error {
				return v
			}
		}
		x, y := c.toArr(a[0]), c.toArr(a[1])
		for _, arr := range []*Arr{x, y} {
			for _, v := range arr.V {
				switch v.Kind {
				case Number:
				case Error:
					return v
				default:
					return errv(ErrValue)
				}
			}
		}
		if x.Cols != y.Rows {
			return errv(ErrValue)
		}
		out := c.newArr(x.Rows, y.Cols)
		for i := 0; i < x.Rows; i++ {
			for j := 0; j < y.Cols; j++ {
				s := 0.0
				for k := 0; k < x.Cols; k++ {
					s += x.At(i, k).Num * y.At(k, j).Num
				}
				out.V[i*y.Cols+j] = num(s)
			}
		}
		return arrOf(out)
	}})
	reg("FREQUENCY", &fnSpec{min: 2, max: 2, args: []argKind{aArr, aArr}, f: func(c *ctx, a []Value) Value {
		data, err := c.inOrder(a[0])
		if err != nil {
			return *err
		}
		// Bins are the numbers alone: text, blanks and even errors in them
		// are passed over. With none left there is one bin, 0:
		// FREQUENCY({-1,0,1},D1:D2) of blanks is {2;1}.
		if a[1].Kind == Error {
			return a[1]
		}
		var bins []float64
		c.each(a[1], func(x Value, _ bool) bool {
			if x.Kind == Number {
				c.e.space.reserve(1, 1)
				bins = append(bins, x.Num)
			}
			return true
		})
		if len(bins) == 0 {
			bins = []float64{0}
		}
		order := make([]int, len(bins))
		for i := range order {
			order[i] = i
		}
		sort.SliceStable(order, func(i, j int) bool { return bins[order[i]] < bins[order[j]] })
		counts, below := make([]float64, len(bins)+1), 0
		for _, i := range order {
			upTo := below + sort.Search(len(data)-below, func(j int) bool { return data[below+j] > bins[i] })
			counts[i], below = float64(upTo-below), upTo
		}
		counts[len(bins)] = float64(len(data) - below)
		out := c.newArr(len(counts), 1)
		for i, n := range counts {
			out.V[i] = num(n)
		}
		return arrOf(out)
	}})
	reg("SUBTOTAL", &fnSpec{min: 2, max: -1, args: []argKind{aVal, aRef}, f: func(c *ctx, a []Value) Value {
		f, err := toNumber(a[0])
		if err != nil {
			return *err
		}
		// 1 to 11, and 101 to 111 without the rows hidden by hand.
		k := int(max(min(whole(f), 1000), -1))
		without := leaving{nested: true, filters: true}
		if k > 100 {
			k -= 100
			without.hidden = true
		} else if k > 11 {
			k = 0
		}
		return subtotal(c, k, a[1:], without)
	}})
	reg("AGGREGATE", &fnSpec{min: 3, max: -1, args: []argKind{aVal, aVal, aArr, aArr}, f: aggregateFn})

	// Conditional aggregates.
	// Criteria are taken as given; ifs reads them (see there).
	reg("SUMIF", &fnSpec{min: 2, max: 3, args: []argKind{aRef, aRef, aRef}, f: func(c *ctx, a []Value) Value {
		target := a[0]
		if len(a) > 2 && !isMissing(a[2]) {
			target = a[2]
		}
		return ifs(c, "sum", target, a[0:1], a[1:2])
	}})
	reg("AVERAGEIF", &fnSpec{min: 2, max: 3, args: []argKind{aRef, aRef, aRef}, f: func(c *ctx, a []Value) Value {
		target := a[0]
		if len(a) > 2 && !isMissing(a[2]) {
			target = a[2]
		}
		return ifs(c, "average", target, a[0:1], a[1:2])
	}})
	reg("COUNTIF", &fnSpec{min: 2, max: 2, args: []argKind{aRef, aRef}, f: func(c *ctx, a []Value) Value {
		if a[0].Kind == Array && !isMulti(a[1]) {
			return c.ofCells(a[0].Arr)
		}
		return ifs(c, "count", Value{}, a[0:1], a[1:2])
	}})
	multi := func(op string, hasTarget bool) *fnSpec {
		kinds := []argKind{aRef, aVal}
		min := 2
		if hasTarget {
			kinds = []argKind{aRef, aRef, aVal}
			min = 3
		}
		return &fnSpec{min: min, max: -1, args: kinds, f: func(c *ctx, a []Value) Value {
			target, rest := Value{}, a
			if hasTarget {
				target, rest = a[0], a[1:]
			}
			if len(rest)%2 != 0 {
				return errv(ErrValue)
			}
			var ranges, crits []Value
			for i := 0; i < len(rest); i += 2 {
				ranges = append(ranges, rest[i])
				crits = append(crits, rest[i+1])
			}
			return ifsExact(c, op, target, ranges, crits)
		}}
	}
	// Criteria ranges alternate with criteria: aRef, aVal, aRef, aVal...
	reg("COUNTIFS", withAlternating(multi("count", false), 0))
	reg("SUMIFS", withAlternating(multi("sum", true), 1))
	reg("AVERAGEIFS", withAlternating(multi("average", true), 1))
	reg("MAXIFS", withAlternating(multi("max", true), 1))
	reg("MINIFS", withAlternating(multi("min", true), 1))

	// Rounding and arithmetic.
	reg("ABS", fn1(func(x float64) Value { return num(math.Abs(x)) }))
	reg("SIGN", fn1(func(x float64) Value {
		switch {
		case x > 0:
			return num(1)
		case x < 0:
			return num(-1)
		}
		return num(0)
	}))
	reg("INT", fn1(func(x float64) Value { return num(math.Floor(roundSig(x, 15))) }))
	reg("TRUNC", fn2(1, 0, func(x, d float64) Value { return roundTo(x, d, -1) }))
	reg("ROUND", fn2(2, 0, func(x, d float64) Value { return roundTo(x, d, 0) }))
	reg("ROUNDUP", fn2(2, 0, func(x, d float64) Value { return roundTo(x, d, 1) }))
	reg("ROUNDDOWN", fn2(2, 0, func(x, d float64) Value { return roundTo(x, d, -1) }))
	reg("MROUND", fn2(2, 0, func(x, m float64) Value {
		if m == 0 {
			return num(0)
		}
		if x*m < 0 {
			return errv(ErrNum)
		}
		// Half a multiple rounds up, with 5E-15 to spare for a quotient that
		// falls short of it: MROUND(1.15,0.1) is 1.2 (11.499999999999998),
		// MROUND(6.05,0.1) 6 (60.49999999999999).
		q := x / m
		n := math.Floor(q)
		if q-n >= 0.5-5e-15 {
			n++
		}
		return num(n * m)
	}))
	reg("CEILING", fn2(1, 1, func(x, s float64) Value {
		if s == 0 {
			return num(0)
		}
		if x > 0 && s < 0 {
			return errv(ErrNum)
		}
		return num(math.Ceil(roundSig(x/s, 15)) * s)
	}))
	reg("FLOOR", fn2(1, 1, func(x, s float64) Value {
		if s == 0 {
			if x == 0 {
				return num(0)
			}
			return errv(ErrDiv0)
		}
		if x > 0 && s < 0 {
			return errv(ErrNum)
		}
		return num(math.Floor(roundSig(x/s, 15)) * s)
	}))
	reg("CEILING.MATH", &fnSpec{min: 1, max: 3, f: func(c *ctx, a []Value) Value { return mathRound(a, true) }})
	reg("FLOOR.MATH", &fnSpec{min: 1, max: 3, f: func(c *ctx, a []Value) Value { return mathRound(a, false) }})
	reg("CEILING.PRECISE ISO.CEILING", fn2(1, 1, func(x, s float64) Value {
		s = math.Abs(s)
		if s == 0 {
			return num(0)
		}
		return num(math.Ceil(roundSig(x/s, 15)) * s)
	}))
	reg("FLOOR.PRECISE", fn2(1, 1, func(x, s float64) Value {
		s = math.Abs(s)
		if s == 0 {
			return num(0)
		}
		return num(math.Floor(roundSig(x/s, 15)) * s)
	}))
	reg("MOD", fn2(2, 0, excelMod))
	reg("QUOTIENT", fn2(2, 0, func(x, d float64) Value {
		if d == 0 {
			return errv(ErrDiv0)
		}
		return num(math.Trunc(x / d))
	}))
	reg("POWER", fn2(2, 0, excelPow))
	reg("SQRT", fn1(func(x float64) Value {
		if x < 0 {
			return errv(ErrNum)
		}
		return num(math.Sqrt(x))
	}))
	reg("SQRTPI", fn1(func(x float64) Value {
		if x < 0 {
			return errv(ErrNum)
		}
		return num(math.Sqrt(x * math.Pi))
	}))
	reg("EXP", fn1(func(x float64) Value { return num(math.Exp(x)) }))
	reg("LN", fn1(func(x float64) Value {
		if x <= 0 {
			return errv(ErrNum)
		}
		return num(math.Log(x))
	}))
	reg("LOG10", fn1(func(x float64) Value {
		if x <= 0 {
			return errv(ErrNum)
		}
		return num(math.Log10(x))
	}))
	reg("LOG", fn2(1, 10, func(x, b float64) Value {
		if x <= 0 || b <= 0 {
			return errv(ErrNum)
		}
		if b == 1 {
			return errv(ErrDiv0)
		}
		return num(math.Log(x) / math.Log(b))
	}))
	reg("PI", &fnSpec{min: 0, max: 0, f: func(*ctx, []Value) Value { return num(math.Pi) }})
	reg("RAND", &fnSpec{min: 0, max: 0, f: func(*ctx, []Value) Value { return num(rand.Float64()) }})
	reg("RANDBETWEEN", fn2(2, 0, func(lo, hi float64) Value {
		if lo > hi {
			return errv(ErrNum)
		}
		// Between two whole numbers, the one above: RANDBETWEEN(1.2,1.9) is 2.
		lo, hi = math.Ceil(lo), math.Max(math.Ceil(lo), math.Floor(hi))
		return num(lo + math.Floor(rand.Float64()*(hi-lo+1)))
	}))
	reg("EVEN", fn1(func(x float64) Value {
		r := math.Ceil(math.Abs(x)/2) * 2
		return num(math.Copysign(r, x))
	}))
	reg("ODD", fn1(func(x float64) Value {
		r := math.Ceil((math.Abs(x)-1)/2)*2 + 1
		if r < 1 {
			r = 1
		}
		if x < 0 {
			return num(-r)
		}
		return num(r)
	}))
	reg("FACT", fn1(func(x float64) Value {
		if x < 0 || whole(x) > 170 {
			return errv(ErrNum)
		}
		r := 1.0
		for i := 2.0; i <= whole(x); i++ {
			r *= i
		}
		return num(r)
	}))
	reg("COMBIN", fn2(2, 0, func(n, k float64) Value {
		n, k = math.Trunc(n), math.Trunc(k)
		if n < 0 || k < 0 || k > n || n >= math.MaxInt32 { // =COMBIN(2147483647,2) is #NUM!
			return errv(ErrNum)
		}
		r := 1.0
		k = min(k, n-k)
		for i := 0.0; i < k && !math.IsInf(r, 0); i++ {
			if s := r * (n - i); !math.IsInf(s, 0) {
				r = s / (i + 1)
			} else {
				r = r / (i + 1) * (n - i) // COMBIN(1029,514) is 1.43E+308
			}
		}
		return num(math.Round(r))
	}))
	reg("PERMUT", fn2(2, 0, func(n, k float64) Value {
		n, k = math.Trunc(n), math.Trunc(k)
		if n < 0 || k < 0 || k > n || n >= math.MaxInt32 { // =COMBIN(2147483647,2) is #NUM!
			return errv(ErrNum)
		}
		r := 1.0
		for i := 0.0; i < k && !math.IsInf(r, 0); i++ {
			r *= n - i
		}
		return num(r)
	}))
	gcd := func(a, b float64) float64 {
		for b != 0 {
			a, b = b, math.Mod(a, b)
		}
		return a
	}
	reg("GCD", divisors(func(xs []float64) Value {
		g := 0.0
		for _, x := range xs {
			g = gcd(g, x)
		}
		return num(g)
	}))
	reg("LCM", divisors(func(xs []float64) Value {
		l := 1.0
		for _, x := range xs {
			if x == 0 {
				return num(0)
			}
			if l = l / gcd(l, x) * x; l > maxWhole {
				return errv(ErrNum)
			}
		}
		return num(l)
	}))
	reg("DEGREES", fn1(func(x float64) Value { return num(x * 180 / math.Pi) }))
	reg("RADIANS", fn1(func(x float64) Value { return num(x * math.Pi / 180) }))
	for name, f := range map[string]func(float64) float64{"ATAN": math.Atan, "SINH": math.Sinh, "COSH": math.Cosh, "TANH": math.Tanh} {
		reg(name, fn1(func(x float64) Value { return num(f(x)) }))
	}
	// SIN, COS and TAN take angles below 2^27: SIN(134217727) is a number,
	// SIN(134217728) #NUM!.
	for name, f := range map[string]func(float64) float64{"SIN": math.Sin, "COS": math.Cos, "TAN": math.Tan} {
		reg(name, fn1(func(x float64) Value {
			if math.Abs(x) >= 1<<27 {
				return errv(ErrNum)
			}
			return num(f(x))
		}))
	}
	// ASINH is the plain formula, with its loss of digits near 0
	// (ASINH(1E-10) is 1.00000008269037E-10) and its overflow from the
	// square on (ASINH(1.4E+154) is #NUM!).
	reg("ASINH", fn1(func(x float64) Value {
		m := math.Abs(x)
		r := math.Log(m + math.Sqrt(float64(m*m)+1))
		return num(math.Copysign(r, x))
	}))
	reg("ASIN", fn1(func(x float64) Value {
		if x < -1 || x > 1 {
			return errv(ErrNum)
		}
		return num(math.Asin(x))
	}))
	reg("ACOS", fn1(func(x float64) Value {
		if x < -1 || x > 1 {
			return errv(ErrNum)
		}
		return num(math.Acos(x))
	}))
	reg("ATAN2", fn2(2, 0, func(x, y float64) Value {
		if x == 0 && y == 0 {
			return errv(ErrDiv0)
		}
		return num(math.Atan2(y, x))
	}))
}

// withAlternating sets an *IFS function's argument kinds: after the first
// skip arguments, ranges and criteria alternate.
func withAlternating(s *fnSpec, skip int) *fnSpec {
	s.args = nil
	kinds := make([]argKind, 0, 255)
	for i := 0; i < skip; i++ {
		kinds = append(kinds, aRef)
	}
	for len(kinds) < 255 {
		kinds = append(kinds, aRef, aRef)
	}
	s.args = kinds
	return s
}

// roundDigits rounds to d decimal places (negative: to tens, hundreds):
// mode 0 half away from zero, 1 away from zero, -1 toward zero. It works
// on the number to 15 significant digits, so 2.675 rounds to 2.68 as in
// Excel.
func roundDigits(x float64, d int, mode int) float64 {
	if x == 0 || math.IsInf(x, 0) || math.IsNaN(x) {
		return x
	}
	if d > 15 {
		// Past the 15th significant digit there is nothing left to round:
		// ROUND(1/3,20) is ROUND(1/3,15), but ROUND(1.23456E-18,20) is
		// 1.23E-18.
		if f := roundSig(x, 15); d > 308 || math.Floor(math.Log10(math.Abs(f)))+float64(d) >= 14 {
			return f
		}
	}
	scale := math.Pow(10, float64(abs(d)))
	var f float64
	if d >= 0 {
		f = roundSig(x*scale, 15)
	} else {
		f = roundSig(x/scale, 15)
	}
	var r float64
	switch mode {
	case 0:
		r = math.Floor(math.Abs(f) + 0.5)
	case 1:
		r = math.Ceil(math.Abs(f))
	default:
		r = math.Floor(math.Abs(f))
	}
	r = math.Copysign(r, f)
	if d >= 0 {
		// Dividing gives the nearest double to the decimal result.
		v, _ := strconv.ParseFloat(strconv.FormatFloat(r/scale, 'g', 15, 64), 64)
		return v
	}
	return r * scale
}

// whole rounds down the whole-number arguments of DATE, TIME, WEEKDAY,
// FACT, SUBTOTAL, AGGREGATE and SEQUENCE (LEFT, CHAR and ADDRESS too, but
// not MID, REPT, COMBIN, ROUNDUP or the old ToolPak's functions), where
// Excel takes a number within 2^-22 below a whole one for that one:
// DATE(2024,1,1.9999999) is the 2nd, DATE(2024,1,1.999999) the 1st.
func whole(x float64) float64 { return math.Floor(x + 0x1p-22) }

// Round is ROUND: halves go away from zero, and a half is what 15 digits make one, as 1.005 is.
// ok is false for more digits than Excel can count.
func Round(x, digits float64) (rounded float64, ok bool) {
	v := roundTo(x, digits, 0)
	return v.Num, v.Kind == Number
}

// roundTo is ROUND, ROUNDUP, ROUNDDOWN and TRUNC (roundDigits' modes) with
// their limits on the digits: far above the number's own size, rounding
// gives 0, and rounding up overflows: ROUND(1.5,-400) is 0,
// ROUNDUP(1.5,-309) #NUM!.
func roundTo(x, digits float64, mode int) Value {
	d := math.Trunc(digits)
	if mode == 0 {
		// As in whole, for ROUND alone: ROUND(1.2345,1.999999999) is 1.23.
		d = math.Copysign(whole(math.Abs(digits)), digits)
	}
	switch {
	case x == 0:
		return num(0)
	case d >= math.MaxInt32:
		// ROUND(1.5,2147483647) is 0, ROUNDUP(1.5,1E+10) is 1.5.
		return unsupported("it rounds to more digits than Excel can count")
	case d < -308 && mode == 1:
		return errv(ErrNum)
	case d < -308:
		return num(0)
	}
	return num(roundDigits(x, int(d), mode))
}

// excelMod is MOD: n-d*INT(n/d) on the binary numbers, exactly, with no
// care for the digits a person typed: MOD(6.3,2.1) is 2.0999999999999996,
// MOD(1,0.1) 0.09999999999999995. Where the remainder's sign turns it over
// and the divisor swallows it, it is 0: MOD(-3,1E+17). A quotient of
// 1.1259E+12 or more is #NUM!: MOD(1125900000000,1).
func excelMod(n, d float64) Value {
	if d == 0 {
		return errv(ErrDiv0)
	}
	if math.Abs(n/d) >= 1.1259e12 {
		return errv(ErrNum)
	}
	r := math.Mod(n, d)
	if r != 0 && (r < 0) != (d < 0) {
		if r += d; r == d {
			r = 0
		}
	}
	return num(r + 0) // no -0
}

// excelPow is p^q, and POWER. A negative number has an odd root where the
// exponent is 1 over a whole number to 15 digits: (-8)^(1/3) is -2 and
// (-8)^(-1/3) is -0.5, while (-8)^(2/3), (-1)^0.33333333 and even roots
// are #NUM!. To a whole power it goes below 2^32-1.
func excelPow(p, q float64) Value {
	switch {
	case p == 0 && q == 0:
		return errv(ErrNum)
	case p == 0 && q < 0:
		return errv(ErrDiv0)
	case p < 0 && q == math.Trunc(q) && math.Abs(q) >= math.MaxUint32:
		return errv(ErrNum)
	case p < 0 && q != math.Trunc(q):
		n := roundSig(1/q, 15)
		if n != math.Trunc(n) || math.Mod(n, 2) == 0 || math.Abs(n) >= math.MaxInt32 {
			return errv(ErrNum)
		}
		return num(-flush(math.Pow(-p, q)))
	}
	return num(flush(math.Pow(p, q)))
}

// flush makes a result too small for a full-precision number (below
// 2.2250738585072014E-308) 0, as Excel's arithmetic does: 1E-300/1E+8 and
// 2^-1023 are 0. EXP(-710) keeps its digits.
func flush(x float64) float64 {
	if math.Abs(x) < 0x1p-1022 {
		return 0
	}
	return x
}

// blankCell tells whether an argument that takes an array is a reference
// to one blank cell, which the functions of paired arrays and SUMPRODUCT
// refuse (#VALUE!), though they pass over the blanks of a range:
// SUMXMY2(1,D1) against SUMXMY2(A1:A3,D1:D3).
func (c *ctx) blankCell(v Value) bool {
	return v.Kind == Ref && !isMulti(v) && c.scalar(v).Kind == Empty
}

// twoArrays reads the arrays of a function of pairs, of the same length. A
// whole column's tail without a number in both is no pair.
func (c *ctx) twoArrays(a []Value) (x, y *Arr, bad *Value) {
	arrs, full, ok := c.sideBySide(a[:2])
	if !ok {
		e := c.unfollowed()
		return nil, nil, &e
	}
	if x, y = arrs[0], arrs[1]; y == nil || x.height()*x.Cols != y.height()*y.Cols {
		e := errv(ErrNA)
		return nil, nil, &e
	}
	if full == 0 && x.Full == 0 && y.Full == 0 {
		return x, y, nil
	}
	if full == 0 || x.Rows != y.Rows || x.tailHas(isSpan) || y.tailHas(isSpan) || x.tailHas(isNumber) && y.tailHas(isNumber) {
		e := c.unfollowed()
		return nil, nil, &e
	}
	return x.solid(), y.solid(), nil
}

// maxWhole is 2^53, the largest number GCD and LCM take or give.
const maxWhole = 1 << 53

// divisors makes GCD or LCM of a function of whole numbers. Unlike the
// aggregates these read text in cells (LCM(B5,3) with "7" in B5 is 21; text
// that is no number is #VALUE!) and take a range's blanks as 0
// (LCM(A1:A2,D1:D2) is 0). A blank cell given alone is left out, but
// something must remain: LCM(D1,3) is 3, LCM(D1) #VALUE!. Logical values
// are #VALUE!, an argument left empty is #N/A.
func divisors(f func(xs []float64) Value) *fnSpec {
	return &fnSpec{min: 1, max: -1, args: []argKind{aRef}, f: func(c *ctx, a []Value) Value {
		var xs []float64
		var bad *Value
		for _, v := range a {
			if isMissing(v) {
				return errv(ErrNA)
			}
			if c.blankCell(v) {
				continue
			}
			if v.Kind == Ref {
				// The cells a whole column has past the sheet's last one.
				for _, area := range v.Ref.Areas {
					if b := c.bounded(v.Ref.Sheet, area); b != area {
						xs = append(xs, 0)
					}
				}
			}
			c.eachValue(v, false, func(x Value, _ bool) bool {
				n, err := toNumber(x)
				if err == nil && x.Kind == Bool {
					e := errv(ErrValue)
					err = &e
				}
				if err == nil && (n < 0 || n > maxWhole) {
					e := errv(ErrNum)
					err = &e
				}
				if bad = err; bad != nil {
					return false
				}
				c.e.space.reserve(1, 1)
				xs = append(xs, math.Trunc(n))
				return true
			})
			if bad != nil {
				return *bad
			}
		}
		if len(xs) == 0 {
			return errv(ErrValue)
		}
		return f(xs)
	}}
}

func abs(n int) int {
	if n < 0 {
		return -n
	}
	return n
}

func mathRound(a []Value, ceil bool) Value {
	x, err := toNumber(a[0])
	if err != nil {
		return *err
	}
	s, err := numArg(a, 1, 1)
	if err != nil {
		return *err
	}
	mode, err := numArg(a, 2, 0)
	if err != nil {
		return *err
	}
	s = math.Abs(s)
	if s == 0 {
		return num(0)
	}
	q := roundSig(x/s, 15)
	// Positive numbers round up (CEILING) or down (FLOOR); negative ones
	// the same way unless mode is set, which turns them around.
	up := ceil
	if x < 0 && mode != 0 {
		up = !up
	}
	r := math.Floor(q)
	if up {
		r = math.Ceil(q)
	}
	return num(r * s)
}

// percentile is that of numbers in order.
func percentile(s []float64, k float64, exclusive bool) Value {
	n := float64(len(s))
	if n == 0 || k < 0 || k > 1 {
		return errv(ErrNum)
	}
	var pos float64
	if exclusive {
		// The bounds are 1/(n+1) and n/(n+1) themselves, so the product is
		// rounded before the subtraction (no fused multiply-add):
		// PERCENTILE.EXC(x,1/9) of 8 numbers is the smallest.
		pos = float64(k*(n+1)) - 1
		if pos < 0 || pos > n-1 {
			return errv(ErrNum)
		}
	} else {
		pos = k * (n - 1)
	}
	lo := math.Floor(pos)
	frac := pos - lo
	i := int(lo)
	if i+1 >= len(s) {
		return num(s[len(s)-1])
	}
	return num(s[i] + frac*(s[i+1]-s[i]))
}

// AggregateLeavesHidden tells whether an option of AGGREGATE (0 to 7) leaves hidden
// rows out.
func AggregateLeavesHidden(option int) bool { return option%2 == 1 }

// leaving says which cells SUBTOTAL and AGGREGATE leave out of the
// references they are given.
type leaving struct {
	nested  bool // those that hold a SUBTOTAL or AGGREGATE themselves
	hidden  bool // those in hidden rows
	filters bool // the same, on a sheet where a filter is in use
	errors  bool
}

// left reads an area without the cells left out, which are blank.
func (c *ctx) left(sheet string, area Area, without leaving) *Arr {
	ar := c.bounded(sheet, area)
	sub := c.newArr(max(ar.Rows(), 0), max(ar.Cols(), 0))
	book, ok := c.e.book.(HiddenBook)
	// A filter in use makes SUBTOTAL(9) leave out every hidden row of the
	// sheet, those hidden by hand and those outside the filter too.
	rows := ok && (without.hidden || without.filters && book.Filtered(sheet))
	for i := 0; i < sub.Rows; i++ {
		row := ar.R1 + i
		if rows && book.RowHidden(sheet, row) {
			continue
		}
		for j := 0; j < sub.Cols; j++ {
			col := ar.C1 + j
			if without.nested {
				if text := c.e.formulaIn(sheet, row, col); text != "" && c.e.subtotals(text) {
					continue
				}
			}
			if v := c.cell(sheet, row, col); !without.errors || v.Kind != Error {
				sub.V[i*sub.Cols+j] = v
			}
		}
	}
	return sub
}

// subtotals tells whether a formula calls SUBTOTAL or AGGREGATE anywhere.
func (e *Engine) subtotals(text string) bool {
	up := strings.ToUpper(text)
	if !strings.Contains(up, "SUBTOTAL") && !strings.Contains(up, "AGGREGATE") {
		return false
	}
	if !strings.Contains(text, `"`) {
		return strings.Contains(up, "SUBTOTAL(") || strings.Contains(up, "AGGREGATE(")
	}
	for _, fn := range formula.CalledFunctions(text) {
		if fn == "SUBTOTAL" || fn == "AGGREGATE" {
			return true
		}
	}
	return false
}

// subtotal is SUBTOTAL's function f (1-11) over references, without the
// cells it leaves out.
func subtotal(c *ctx, f int, refs []Value, without leaving) Value {
	if len(refs) == 1 && f > 0 && f < 12 {
		if v, ok := c.ranLeft(subtotalNames[f], refs[0], without); ok {
			return v
		}
	}
	var vals []Value
	for _, r := range refs {
		if r.Kind == Error {
			return r
		}
		if r.Kind != Ref {
			vals = append(vals, r)
			continue
		}
		for _, area := range r.Ref.Areas {
			vals = append(vals, arrOf(c.left(r.Ref.Sheet, area, without)))
		}
	}
	if f < 1 || f > 11 {
		return errv(ErrValue)
	}
	if f == 3 {
		dropBlanks(vals)
	}
	return fns[subtotalNames[f]].f(c, vals)
}

var subtotalNames = []string{"", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV", "STDEVP", "SUM", "VAR", "VARP"}

// dropBlanks takes the blanks out of ranges read as arrays, for COUNTA,
// which counts an array's and no range's.
func dropBlanks(vals []Value) {
	for _, v := range vals {
		if v.Kind != Array {
			continue
		}
		full := Arr{Rows: 1}
		for _, x := range v.Arr.V {
			if x.Kind != Empty {
				full.V = append(full.V, x)
			}
		}
		full.Cols = len(full.V)
		*v.Arr = full
	}
}

func aggregateFn(c *ctx, a []Value) Value {
	f, err := toNumber(a[0])
	if err != nil {
		return *err
	}
	opt, err := toNumber(a[1])
	if err != nil {
		return *err
	}
	f, opt = whole(f), whole(opt)
	if !(opt >= 0 && opt < 8) || f < 0 {
		return errv(ErrValue) // AGGREGATE(9,8,x), AGGREGATE(9,-0.5,x)
	}
	o := int(opt)
	without := leaving{nested: o < 4, hidden: AggregateLeavesHidden(o), errors: o%4 >= 2}
	fi := int(f)
	if fi >= 1 && fi <= 13 {
		// These take references only: AGGREGATE(9,6,A1:A8*1) is #VALUE!.
		for _, v := range a[2:] {
			if v.Kind == Error {
				return v
			}
			if v.Kind != Ref {
				return errv(ErrValue)
			}
		}
		if fi == 13 && a[2].Kind == Ref && len(a[2].Ref.Areas) > 1 {
			return errv(ErrNA) // AGGREGATE(13,6,(A1:A8,G1:G3)), whatever they hold
		}
		names := []string{"", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV.S", "STDEV.P", "SUM", "VAR.S", "VAR.P", "MEDIAN", "MODE.SNGL"}
		if fi <= 11 && o <= 3 {
			return subtotal(c, fi, a[2:], without)
		}
		var vals []Value
		for _, v := range a[2:] {
			vals = append(vals, c.leave(v, without))
		}
		if fi == 3 {
			dropBlanks(vals)
		}
		return fns[names[fi]].f(c, vals)
	}
	if fi < 14 || fi > 19 || len(a) < 4 {
		return errv(ErrValue)
	}
	if a[2].Kind == Error {
		return a[2]
	}
	data := c.leave(a[2], without)
	k := c.scalar(a[3])
	names := map[int]string{14: "LARGE", 15: "SMALL", 16: "PERCENTILE.INC", 17: "QUARTILE.INC", 18: "PERCENTILE.EXC", 19: "QUARTILE.EXC"}
	if isMulti(a[3]) {
		ka := c.toArr(a[3])
		out := c.newArr(ka.Rows, ka.Cols)
		for i, kv := range ka.V {
			out.V[i] = fns[names[fi]].f(c, []Value{data, kv})
		}
		return arrOf(out)
	}
	return fns[names[fi]].f(c, []Value{data, k})
}

// leave reads what AGGREGATE is given as an array without the cells it
// leaves out; of an array that is no reference, its errors alone.
func (c *ctx) leave(v Value, without leaving) Value {
	if v.Kind == Ref {
		if without == (leaving{}) {
			return v
		}
		if len(v.Ref.Areas) > 1 {
			a := &Arr{Cols: 1}
			for _, area := range v.Ref.Areas {
				a.V = append(a.V, c.left(v.Ref.Sheet, area, without).V...)
			}
			a.Rows = len(a.V)
			return arrOf(a)
		}
		return arrOf(c.left(v.Ref.Sheet, v.Ref.Areas[0], without))
	}
	if !without.errors {
		return v
	}
	a := c.toArr(v)
	out := c.newArr(a.Rows, a.Cols)
	for i, x := range a.V {
		if x.Kind != Error {
			out.V[i] = x
		}
	}
	return arrOf(out)
}
