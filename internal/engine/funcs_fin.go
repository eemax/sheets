package engine

import (
	"math"
)

// Financial functions, with Excel's conventions: money paid out is
// negative; type 1 pays at the start of each period.

func finArgs(a []Value, n int, defs ...float64) ([]float64, *Value) {
	out := make([]float64, len(a))
	for i := range out {
		def := 0.0
		if i >= n && i-n < len(defs) {
			def = defs[i-n]
		}
		x, err := numArg(a, i, def)
		if err != nil {
			return nil, err
		}
		out[i] = x
	}
	for len(out) < n+len(defs) {
		out = append(out, defs[len(out)-n])
	}
	return out, nil
}

func fin(n, max int, defs []float64, f func(x []float64) Value) *fnSpec {
	return &fnSpec{min: n, max: max, f: func(c *ctx, a []Value) Value {
		x, err := finArgs(a, n, defs...)
		if err != nil {
			return *err
		}
		return f(x)
	}}
}

// payType reads the type argument: anything but 0 pays at the start,
// FV(0.05,10,-100,0,0.5) as FV(0.05,10,-100,0,1).
func payType(t float64) float64 {
	if t != 0 {
		return 1
	}
	return 0
}

// annuity: pv*(1+r)^n + pmt*(1+r*t)*((1+r)^n-1)/r + fv = 0
//
// PMT takes the power by logarithm: exact for a tiny rate
// (PMT(1E-10,360,100000) is -277.777782791667), and #NUM! from -100% down.
// FV, PV and NPER take 1+r as it is, noise for a tiny rate included
// (FV(1E-15,360,-100) is 39968.0288865056).
func pmtOf(r, n, pv, fv, t float64) float64 {
	if r == 0 {
		return -(pv + fv) / n
	}
	if r <= -1 {
		return math.NaN()
	}
	l := n * math.Log1p(r)
	return -(pv*math.Exp(l) + fv) * r / ((1 + r*t) * math.Expm1(l))
}

func fvOf(r, n, pmt, pv, t float64) float64 {
	if r == 0 {
		return -(pv + pmt*n)
	}
	g := math.Pow(1+r, n)
	return -(pv*g + pmt*(1+r*t)*(g-1)/r)
}

// owedOf is fvOf with pmtOf's exactness for a tiny rate, as IPMT and PPMT
// have it.
func owedOf(r, n, pmt, pv, t float64) float64 {
	if r == 0 {
		return -(pv + pmt*n)
	}
	l := n * math.Log1p(r)
	return -(pv*math.Exp(l) + pmt*(1+r*t)*math.Expm1(l)/r)
}

func ipmtOf(r, per, n, pv, fv, t float64) float64 {
	p := pmtOf(r, n, pv, fv, t)
	var ip float64
	if per == 1 {
		if t == 1 {
			return 0
		}
		ip = -pv
	} else if t == 1 {
		ip = owedOf(r, per-2, p, pv, 1) - p
	} else {
		ip = owedOf(r, per-1, p, pv, 0)
	}
	return ip * r
}

func init() {
	reg("PMT", fin(3, 5, []float64{0, 0}, func(x []float64) Value {
		if x[1] == 0 {
			return errv(ErrNum)
		}
		return num(pmtOf(x[0], x[1], x[2], x[3], payType(x[4])))
	}))
	reg("FV", fin(3, 5, []float64{0, 0}, func(x []float64) Value {
		if x[0] == -1 && x[1] <= 0 {
			return excelPow(0, x[1]) // FV(-1,0,100) is #NUM!, FV(-1,-1,100) #DIV/0!
		}
		return num(fvOf(x[0], x[1], x[2], x[3], payType(x[4])))
	}))
	reg("PV", fin(3, 5, []float64{0, 0}, func(x []float64) Value {
		r, n, pmt, fv, t := x[0], x[1], x[2], x[3], payType(x[4])
		if r == 0 {
			return num(-(fv + pmt*n))
		}
		growth := excelPow(1+r, n)
		if growth.Kind == Error {
			return growth
		}
		g := growth.Num
		if g == 0 {
			return errv(ErrDiv0) // PV(-1,10,100)
		}
		return num(-(fv + pmt*(1+r*t)*(g-1)/r) / g)
	}))
	reg("NPER", fin(3, 5, []float64{0, 0}, func(x []float64) Value {
		r, pmt, pv, fv, t := x[0], x[1], x[2], x[3], payType(x[4])
		if r <= -1 {
			return errv(ErrNum)
		}
		if r == 0 {
			if pmt == 0 {
				return errv(ErrDiv0)
			}
			return num(-(pv + fv) / pmt)
		}
		p := pmt * (1 + r*t)
		v := (p - fv*r) / (p + pv*r)
		if !(v > 0) {
			return errv(ErrNum)
		}
		return num(math.Log(v) / math.Log(1+r))
	}))
	reg("IPMT", fin(4, 6, []float64{0, 0}, func(x []float64) Value {
		r, per, n, pv, fv, t := x[0], x[1], x[2], x[3], x[4], payType(x[5])
		if per < 1 || per > n {
			return errv(ErrNum)
		}
		return num(ipmtOf(r, per, n, pv, fv, t))
	}))
	reg("PPMT", fin(4, 6, []float64{0, 0}, func(x []float64) Value {
		r, per, n, pv, fv, t := x[0], x[1], x[2], x[3], x[4], payType(x[5])
		if per < 1 || per > n {
			return errv(ErrNum)
		}
		return num(pmtOf(r, n, pv, fv, t) - ipmtOf(r, per, n, pv, fv, t))
	}))
	reg("RATE", fin(3, 6, []float64{0, 0, 0.1}, func(x []float64) Value {
		n, pmt, pv, fv, t, guess := x[0], x[1], x[2], x[3], payType(x[4]), x[5]
		if guess <= -1 {
			return errv(ErrValue)
		}
		if n <= 0 {
			return errv(ErrNum)
		}
		if pmt == 0 && fv == 0 && pv != 0 {
			// Only a loss of everything evens it out, which Excel's
			// iteration nears (RATE(10,0,-100,0) is -0.999998741101371).
			return unsupported("the rate that loses everything depends on Excel's iteration")
		}
		f := func(r float64) float64 {
			if math.Abs(r) < 1e-12 {
				return pv + pmt*n + fv
			}
			// By logarithm, or the noise near 0 hides a rate of 0:
			// RATE(12,-100,1200).
			l := n * math.Log1p(r)
			return pv*math.Exp(l) + pmt*(1+r*t)*math.Expm1(l)/r + fv
		}
		r := newton(f, guess, excelTries)
		if r.Kind == Error {
			return r
		}
		if guess < 0 || guess < 0.05 && math.Abs(r.Num) < 1e-9 {
			// Excel's own iteration gives up here at times
			// (RATE(12,-100,1200,,,0.01), RATE(48,-200,8000,,,-0.1)).
			return unsupported("whether RATE finds the rate from this guess depends on Excel's iteration")
		}
		return r
	}))
	reg("NPV", &fnSpec{min: 2, max: -1, args: []argKind{aVal, aRef}, f: func(c *ctx, a []Value) Value {
		r, err := toNumber(a[0])
		if err != nil {
			return *err
		}
		xs, err := c.numbers(a[1:], false)
		if err != nil {
			return *err
		}
		if r == -1 {
			return errv(ErrDiv0)
		}
		s := 0.0
		for i, x := range xs {
			g := math.Pow(1+r, float64(i+1))
			if math.IsInf(g, 0) {
				return errv(ErrDiv0) // NPV(1E+300,100,100)
			}
			s += x / g
		}
		return num(s)
	}})
	reg("IRR", &fnSpec{min: 1, max: 2, args: []argKind{aArr, aVal}, f: func(c *ctx, a []Value) Value {
		xs, err := c.numbers(a[:1], false)
		if err != nil {
			return *err
		}
		guess, err := numArg(a, 1, 0.1)
		if err != nil {
			return *err
		}
		if guess <= -1 {
			return errv(ErrValue)
		}
		f := func(r float64) float64 {
			s := 0.0
			for i, x := range xs {
				s += x / math.Pow(1+r, float64(i))
			}
			return s
		}
		if !bothSigns(xs) {
			return errv(ErrNum)
		}
		return newton(f, guess, excelTries)
	}})
	reg("MIRR", &fnSpec{min: 3, max: 3, args: []argKind{aArr, aVal, aVal}, f: func(c *ctx, a []Value) Value {
		xs, err := c.numbers(a[:1], false)
		if err != nil {
			return *err
		}
		fr, err := toNumber(a[1])
		if err != nil {
			return *err
		}
		rr, err := toNumber(a[2])
		if err != nil {
			return *err
		}
		n := float64(len(xs))
		if rr == -1 {
			return errv(ErrDiv0)
		}
		var pos, neg float64
		for i, x := range xs {
			switch {
			case x > 0:
				pos += x * math.Pow(1+rr, n-float64(i)-1)
			case x < 0 && i > 0 && fr == -1:
				return errv(ErrDiv0) // a payment later on, without end
			case x < 0:
				neg += x / math.Pow(1+fr, float64(i))
			}
		}
		if neg == 0 || n == 1 {
			return errv(ErrDiv0)
		}
		if pos == 0 {
			return num(-1) // all is lost: MIRR({-100,-60},0.1,0.1)
		}
		g := excelPow(-pos/neg, 1/(n-1))
		if g.Kind == Error {
			return g
		}
		return num(g.Num - 1)
	}})
	reg("XNPV", &fnSpec{min: 3, max: 3, args: []argKind{aVal, aRef, aRef}, f: func(c *ctx, a []Value) Value {
		r, err := toNumber(a[0])
		if err != nil {
			return *err
		}
		// Unlike XIRR it wants numbers in both arrays, no text that reads as
		// one: #VALUE! where the first is none, #NUM! where a later one is
		// not. The rate must be above 0, and no date before the first.
		for _, v := range a[1:] {
			if c.blankCell(v) {
				return unsupported("XNPV of one blank cell is not worked out")
			}
			for i, x := range c.toArr(v).V {
				switch {
				case x.Kind == Error:
					return x
				case x.Kind != Number && i == 0:
					return errv(ErrValue)
				case x.Kind != Number:
					return errv(ErrNum)
				}
			}
		}
		vs, ds, bad := pairs(c, a[1], a[2])
		if bad != nil {
			return *bad
		}
		if r <= 0 {
			return errv(ErrNum)
		}
		for _, d := range ds {
			if d < ds[0] {
				return errv(ErrNum)
			}
		}
		s := 0.0
		for i := range vs {
			s += vs[i] / math.Pow(1+r, (ds[i]-ds[0])/365)
		}
		return num(s)
	}})
	reg("XIRR", &fnSpec{min: 2, max: 3, args: []argKind{aRef, aRef, aVal}, f: func(c *ctx, a []Value) Value {
		vs, ds, bad := pairs(c, a[0], a[1])
		if bad != nil {
			return *bad
		}
		if len(vs) == 1 {
			return errv(ErrNA)
		}
		guess, err := numArg(a, 2, 0.1)
		if err != nil {
			return *err
		}
		if guess <= -1 {
			return errv(ErrNum)
		}
		if !bothSigns(vs) {
			return errv(ErrNum)
		}
		if vs[0] == 0 && guess > 0 {
			// Excel cannot do a first flow of 0: it halves its guess until
			// that is below 5E-9, and gives that for the rate, 2.98E-09 with
			// the usual guess: XIRR({0,-100,110},{45292,45292,45658}).
			for guess >= 5e-9 {
				guess /= 2
			}
			return num(guess)
		}
		f := func(r float64) float64 {
			s := 0.0
			for i := range vs {
				s += vs[i] / math.Pow(1+r, (ds[i]-ds[0])/365)
			}
			return s
		}
		r := newton(f, guess, 100)
		if r.Kind == Error {
			return r
		}
		if guess < 0 {
			// XIRR({-100,110},{45292,45658},-0.1) is #NUM! in Excel, with
			// 90 for 110 it is a rate.
			return unsupported("whether XIRR finds the rate from a guess below 0 depends on Excel's iteration")
		}
		return r
	}})
	reg("SLN", fin(3, 3, nil, func(x []float64) Value {
		if x[2] == 0 {
			return errv(ErrDiv0)
		}
		return num((x[0] - x[1]) / x[2])
	}))
	reg("SYD", fin(4, 4, nil, func(x []float64) Value {
		cost, salvage, life, per := x[0], x[1], x[2], x[3]
		if salvage < 0 || life <= 0 || per <= 0 || per > life {
			return errv(ErrNum)
		}
		return num((cost - salvage) * (life - per + 1) * 2 / (life * (life + 1)))
	}))
	reg("DDB", fin(4, 5, []float64{2}, func(x []float64) Value {
		cost, salvage, life, per, factor := x[0], x[1], x[2], x[3], x[4]
		if cost < 0 || salvage < 0 || life <= 0 || per <= 0 || per > life || factor <= 0 {
			return errv(ErrNum)
		}
		// The book value falls by the rate a period, a part of one included
		// (DDB(2400,300,10,1.5) is 429.32505167996); a period below 1 is the
		// first. It never falls below the salvage value.
		per = math.Max(per, 1)
		keep := 1 - math.Min(factor/life, 1)
		before, after := cost*math.Pow(keep, per-1), cost*math.Pow(keep, per)
		return num(math.Max(0, before-math.Max(after, salvage)))
	}))
	reg("EFFECT", fin(2, 2, nil, func(x []float64) Value {
		if x[0] <= 0 || x[1] < 1 {
			return errv(ErrNum)
		}
		n := math.Trunc(x[1])
		return num(math.Pow(1+x[0]/n, n) - 1)
	}))
	reg("NOMINAL", fin(2, 2, nil, func(x []float64) Value {
		if x[0] <= 0 || x[1] < 1 {
			return errv(ErrNum)
		}
		n := math.Trunc(x[1])
		return num(n * (math.Pow(1+x[0], 1/n) - 1))
	}))
}

// bothSigns tells whether money goes both ways; else no rate evens it out.
func bothSigns(xs []float64) bool {
	up, down := false, false
	for _, x := range xs {
		up, down = up || x > 0, down || x < 0
	}
	return up && down
}

// pairs reads the flows and dates of XNPV and XIRR.
func pairs(c *ctx, values, dates Value) ([]float64, []float64, *Value) {
	v, d := c.toArr(values), c.toArr(dates)
	if len(v.V) != len(d.V) {
		e := errv(ErrNum)
		return nil, nil, &e
	}
	var vs, ds []float64
	for i := range v.V {
		x, err := toNumber(v.V[i])
		if err == nil && v.V[i].Kind == Bool {
			e := errv(ErrValue)
			err = &e
		}
		if err != nil {
			return nil, nil, err
		}
		t, err := dateArg(c, d.V[i])
		if err != nil {
			return nil, nil, err
		}
		vs, ds = append(vs, x), append(ds, math.Floor(t))
	}
	if len(vs) == 0 {
		e := errv(ErrNum)
		return nil, nil, &e
	}
	return vs, ds, nil
}

// excelTries is how often Excel tries a rate in RATE and IRR before it gives
// up: RATE(3,0,-1,1000000) is #NUM!, though 99 is one.
const excelTries = 20

// newton finds a root of f near guess, as Excel's iterative functions do.
// Where it finds none and f keeps its sign there is none, #NUM!; else it is
// unknown whether Excel's own iteration, with its steps, gets there.
func newton(f func(float64) float64, guess float64, tries int) Value {
	r := guess
	near := false
	for i := 0; i < 100; i++ {
		y := f(r)
		if math.IsNaN(y) || math.IsInf(y, 0) {
			break
		}
		// A central difference, for a slope good to the last digits.
		h := 1e-6 * math.Max(1e-3, math.Min(math.Abs(r), 1+r))
		d := (f(r+h) - f(r-h)) / (2 * h)
		if d == 0 {
			break
		}
		next := r - y/d
		if next <= -1 {
			next = (r - 1) / 2 // half the way to -100%, not past it
		}
		step := math.Abs(next - r)
		if near = near || step <= 1e-7; !near && i >= tries {
			break
		}
		if r = next; step <= 1e-15*math.Max(1, math.Abs(r)) || i > 50 && step <= 1e-11*math.Max(1, math.Abs(r)) {
			if math.Abs(r) < 1e-14 {
				r = 0
			}
			return num(r)
		}
	}
	// From near -100% to 1E+6, evenly in the logarithm of 1+r.
	var last float64
	for l := -13.0; l <= 14; l += 0.01 {
		y := f(math.Expm1(l))
		if y == 0 || y > 0 && last < 0 || y < 0 && last > 0 {
			return unsupported("whether the rate is found depends on Excel's iteration")
		}
		if !math.IsNaN(y) {
			last = y
		}
	}
	return errv(ErrNum)
}
