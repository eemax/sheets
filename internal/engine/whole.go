package engine

import (
	"math"
	stdslices "slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Whole columns and rows. A:A is 1,048,576 cells, of which a sheet holds the
// first few. A function that reads cells (SUM(A:A), COUNTIF) may stop at the
// last one filled, as blanks past it count for nothing. Arithmetic may not:
// A:A="" is TRUE in a million of them, and (A:A=1)*B:B has as many rows as
// ROW(A:A), whichever sheet each is on.
//
// So an operator or a function that goes element by element takes a whole
// column as an array with a tail: its last row stands for every row from there
// to the sheet's end, all blank, and Arr.Full is how many rows there truly are.
// What it makes of the last row is what Excel makes of each of them. All whole
// columns of a formula end alike (lastRow), and align lengthens them where
// another array is longer.
//
// ROW(A:A) is the one array whose tail is not one value over and over. There
// the last row is a span, from the row's number to the last one's, which
// arithmetic and comparisons carry on where it decides them: (A:A=1)*ROW(A:A)
// is 0 there, and ROW(A:A)<=10 FALSE.
//
// A function that takes the array whole then needs to know what a tail means
// to it (settle). Where that is not worked out, the formula is unknown.

// maxRows is how many rows a sheet has: fewer in the test that holds what is
// made of a tail to the same formula computed row by row.
var maxRows = grid.MaxRows

// errSpan marks a span: a number that differs from row to row of a tail,
// between Num and Arr.V[0].Num. NaN for a value not followed.
const errSpan = "#SPAN"

func span2(lo, hi float64) Value {
	v := errv(errSpan)
	v.Num, v.Arr = min(lo, hi), &Arr{V: []Value{num(max(lo, hi))}}
	return v
}

var unfollowedSpan = Value{Kind: Error, Str: errSpan, Num: math.NaN()}

func isSpan(v Value) bool { return v.Kind == Error && v.Str == errSpan }

// strays tells whether a value holds a span that is not one of a tail's: it
// would be read as one number, or shown as the error it is not.
func strays(v Value) bool {
	switch {
	case isSpan(v):
		return true
	case v.Kind != Array:
		return false
	}
	rows := v.Arr.V
	if v.Arr.Full != 0 {
		rows = rows[:(v.Arr.Rows-1)*v.Arr.Cols]
	}
	return stdslices.ContainsFunc(rows, isSpan)
}

func (v Value) bounds() (lo, hi float64, ok bool) {
	switch {
	case v.Kind != Error:
		n, err := toNumber(v)
		return n, n, err == nil
	case isSpan(v) && v.Arr != nil:
		return v.Num, v.Arr.V[0].Num, true
	}
	return 0, 0, false
}

const wholeWhy = "it computes over a whole column in a way the sheets calculator does not follow past the last filled row; a range with an end is computed"

// unfollowed is the unknown result of a whole column.
func (c *ctx) unfollowed() Value { return c.fail(unsupported(wholeWhy)) }

// spanOp is an operator with a span on either side.
func (c *ctx) spanOp(op string, x, y Value) Value {
	for _, v := range []Value{x, y} {
		if v.Kind == Error && !isSpan(v) {
			// Which of two errors comes first hangs on a span not followed.
			if _, _, ok := x.bounds(); !ok && isSpan(x) {
				return unfollowedSpan
			}
			return v
		}
	}
	a1, a2, ok1 := x.bounds()
	b1, b2, ok2 := y.bounds()
	switch op {
	case "=", "<>", "<", ">", "<=", ">=":
		if !(ok1 || !isSpan(x)) || !(ok2 || !isSpan(y)) {
			return unfollowedSpan
		}
		// Both ends compare alike, with nothing of the other between them.
		ends := func(v Value) []Value {
			if isSpan(v) {
				return []Value{num(v.Num), v.Arr.V[0]}
			}
			return []Value{v}
		}
		var r Value
		sign, first := 0, true
		for _, p := range ends(x) {
			for _, q := range ends(y) {
				s, sure := c.e.texts.compare(p, q)
				if sure == uncertain || !first && s != sign || s == 0 {
					return unfollowedSpan
				}
				sign, first = s, false
				r = c.binop(op, p, q)
			}
		}
		return r
	}
	if !ok1 || !ok2 {
		return unfollowedSpan
	}
	of := func(f func(p, q float64) float64) Value {
		v := []float64{f(a1, b1), f(a1, b2), f(a2, b1), f(a2, b2)}
		return span2(min(v[0], v[1], v[2], v[3]), max(v[0], v[1], v[2], v[3]))
	}
	switch op {
	case "+":
		return of(func(p, q float64) float64 { return p + q })
	case "-":
		return of(func(p, q float64) float64 { return p - q })
	case "*":
		if a1 == 0 && a2 == 0 || b1 == 0 && b2 == 0 {
			return num(0)
		}
		return of(func(p, q float64) float64 { return p * q })
	case "/":
		switch {
		case b1 == 0 && b2 == 0:
			return errv(ErrDiv0)
		case b1 <= 0 && b2 >= 0:
			return unfollowedSpan
		}
		return of(func(p, q float64) float64 { return p / q })
	}
	return unfollowedSpan
}

// spanCall is a function that goes element by element, given a span.
func spanCall(name string, a []Value) Value {
	if name == "MOD" && len(a) == 2 && !isSpan(a[1]) {
		if _, _, ok := a[0].bounds(); ok {
			if n, err := toNumber(a[1]); err == nil && n != 0 {
				return span2(0, n)
			}
		}
	}
	return unfollowedSpan
}

// noSpan lets go of a value that would be read as one number.
func (c *ctx) noSpan(v Value) Value {
	if isSpan(v) {
		return c.unfollowed()
	}
	return v
}

// wholeEnd is where the formula's whole columns end, worked out once, and
// whether it holds spans.
type wholeEnd struct {
	rows  int
	spans bool
}

// lastRow is the last filled row of the sheets of which the formula reads
// whole columns, so that all it reads are as long as each other.
func (c *ctx) lastRow(sheet string) int {
	rows, _, _ := c.e.extent(sheet)
	if c.whole == nil || isExternal(sheet) {
		return rows
	}
	if c.whole.rows < 0 {
		c.whole.rows = 0
		c.lastRows(c.root, c.sheet, 0)
	}
	return max(rows, c.whole.rows)
}

func (c *ctx) lastRows(n *node, sheet string, depth int) {
	if n.kind == nRef && n.area.R2 == maxRows && !isExternal(n.sheet) {
		if n.sheet != "" {
			sheet = n.sheet
		}
		if rows, _, ok := c.e.extent(sheet); ok {
			c.whole.rows = max(c.whole.rows, rows)
		}
	}
	if n.kind == nName && depth < 8 {
		if text, ok := c.e.book.Name(n.str, sheet); ok {
			if p, err := c.e.parse(text); err == nil {
				c.lastRows(p, sheet, depth+1)
			}
		}
	}
	for _, a := range n.args {
		c.lastRows(a, sheet, depth)
	}
}

// wholeRef tells whether a value is one area that runs on past the cells its
// sheet holds.
func (c *ctx) wholeRef(v Value) bool {
	if v.Kind != Ref || len(v.Ref.Areas) != 1 || isExternal(v.Ref.Sheet) {
		return false
	}
	a := v.Ref.Areas[0]
	return a.R2 == maxRows && a.Rows() > 1 && c.lastRow(v.Ref.Sheet)+1 < maxRows
}

// spread reads a value to go through element by element: as toArr, but a whole
// column has its tail, and a whole row all its 16,384 cells.
func (c *ctx) spread(v Value) *Arr {
	if v.Kind != Ref || len(v.Ref.Areas) != 1 || isExternal(v.Ref.Sheet) {
		return c.toArr(v)
	}
	a, full := v.Ref.Areas[0], 0
	if c.wholeRef(v) {
		full = a.Rows()
		a.R2 = max(c.lastRow(v.Ref.Sheet)+1, a.R1)
	}
	if a.C2 == grid.MaxCols && a.Rows()*a.Cols() > 1<<21 {
		c.unfollowed()
		return newArr(1, 1)
	}
	if k := c.keptArr(v.Ref.Sheet, a); k != nil {
		return tailed(&Arr{Rows: k.Rows, Cols: k.Cols, V: k.V}, full)
	}
	out := newArr(a.Rows(), a.Cols())
	if out.Full = full; full == out.Rows {
		out.Full = 0
	}
	for i := range out.V {
		out.V[i] = c.cell(v.Ref.Sheet, a.R1+i/out.Cols, a.C1+i%out.Cols)
	}
	return out
}

// align makes the arrays an operator goes through at once end alike, where
// some have a tail, and gives how many rows the result truly has: 0 where none
// has one. ok is false where they do not end alike, and the formula is unknown.
func (c *ctx) align(arrs ...**Arr) (rowsTrue int, ok bool) {
	full, rows := 0, 0
	for _, a := range arrs {
		if *a == nil {
			continue
		}
		switch {
		case (*a).Full == 0:
			if (*a).Rows > 1 {
				rows = max(rows, (*a).Rows+1) // past it, #N/A
			}
		case full != 0 && (*a).Full != full:
			// A2:A1048576 beside A:A: one row more at the very end.
			c.unfollowed()
			return 0, false
		default:
			full, rows = (*a).Full, max(rows, (*a).Rows)
		}
	}
	if full == 0 {
		return 0, true
	}
	for _, a := range arrs {
		if *a != nil && (*a).Full != 0 {
			*a = c.lengthened(*a, min(rows, full))
		}
	}
	return full, true
}

// lengthened repeats an array's last row, down to rows of them.
func (c *ctx) lengthened(a *Arr, rows int) *Arr {
	if rows <= a.Rows {
		return a
	}
	last := a.V[(a.Rows-1)*a.Cols:]
	if a.tailHas(isSpan) {
		c.unfollowed()
	}
	out := &Arr{Rows: rows, Cols: a.Cols, Full: a.Full, V: make([]Value, 0, rows*a.Cols)}
	out.V = append(out.V, a.V...)
	for range rows - a.Rows {
		out.V = append(out.V, last...)
	}
	return out
}

// tailed marks an array made over a tail.
func tailed(a *Arr, full int) *Arr {
	if a.Full = full; full <= a.Rows {
		a.Full = 0
	}
	return a
}

// one tells whether an array is of one value.
func (a *Arr) one() bool { return a.Rows*a.Cols == 1 && a.Full == 0 }

// last is an array's last row.
func (a *Arr) last() []Value { return a.V[(a.Rows-1)*a.Cols:] }

func (a *Arr) tailHas(is func(Value) bool) bool {
	for _, x := range a.last() {
		if is(x) {
			return true
		}
	}
	return false
}

// height is how many rows an array truly has.
func (a *Arr) height() int { return max(a.Rows, a.Full) }

// cut is an array without its last row: what is left of a tail that counts
// for nothing.
func (a *Arr) cut() *Arr {
	if a.Rows == 1 {
		return newArr(1, a.Cols)
	}
	return &Arr{Rows: a.Rows - 1, Cols: a.Cols, V: a.V[:(a.Rows-1)*a.Cols]}
}

// solid is an array as it is, its tail now a row like any other.
func (a *Arr) solid() *Arr { return &Arr{Rows: a.Rows, Cols: a.Cols, V: a.V} }

func isNumber(v Value) bool { return v.Kind == Number }
func isError(v Value) bool  { return v.Kind == Error }

// integers tells whether an array's numbers are whole, and small enough for
// a million of them to add up exactly.
func (a *Arr) integers() bool {
	for _, x := range a.V {
		if x.Kind == Number && (x.Num != math.Trunc(x.Num) || math.Abs(x.Num) > 1<<31) {
			return false
		}
	}
	return true
}

// numeric are the functions that go by the numbers of an array and pass over
// the rest, with an error for a result where it holds one.
var numeric = map[string]bool{"SUMSQ": true, "PRODUCT": true, "AVERAGE": true, "MEDIAN": true, "MODE": true, "MODE.SNGL": true,
	"VAR": true, "VAR.S": true, "VARP": true, "VAR.P": true, "STDEV": true, "STDEV.S": true, "STDEVP": true, "STDEV.P": true,
	"AVEDEV": true, "DEVSQ": true, "GEOMEAN": true, "HARMEAN": true, "LARGE": true, "SMALL": true, "SUM": true, "NPV": true, "IRR": true, "MIRR": true,
	"PERCENTILE": true, "PERCENTILE.INC": true, "PERCENTILE.EXC": true, "QUARTILE": true, "QUARTILE.INC": true, "QUARTILE.EXC": true, "FREQUENCY": true}

// blankless are the functions that take a whole column as the reference it is
// and may stop at the last cell filled: they pass over the blanks past it, or
// count them themselves. To any other the column is an array with a tail.
var blankless = map[string]bool{}

func init() {
	for f := range numeric {
		blankless[f] = true
	}
	for _, f := range strings.Fields(`MAX MIN MAXA MINA AVERAGEA VARA VARPA STDEVA STDEVPA COUNT COUNTA COUNTBLANK AND OR XOR
		MATCH XMATCH LOOKUP VLOOKUP HLOOKUP XLOOKUP INDEX ROW COLUMN ROWS COLUMNS OFFSET TAKE DROP ISREF ISFORMULA N T TYPE
		COUNTIF SUMIF AVERAGEIF COUNTIFS SUMIFS AVERAGEIFS MAXIFS MINIFS SUBTOTAL AGGREGATE
		RANK RANK.EQ RANK.AVG PERCENTRANK PERCENTRANK.INC PERCENTRANK.EXC GCD LCM CONCAT
		NETWORKDAYS NETWORKDAYS.INTL WORKDAY WORKDAY.INTL SINGLE`) {
		blankless[f] = true
	}
}

// settle makes of the arrays with a tail that a function takes whole arrays
// without one, of which it gives the same. done is true where v is the result
// already. The functions that read tails themselves are left to it.
func (c *ctx) settle(s *fnSpec, name string, vals []Value) (v Value, done bool) {
	for i, x := range vals {
		if c.wholeRef(x) && s.kind(i) != aVal && !blankless[name] {
			x = arrOf(c.spread(x))
			vals[i] = x
		}
		if x.Kind != Array || x.Arr.Full == 0 || s.kind(i) == aVal && !s.noLift {
			continue
		}
		a := x.Arr
		rest := float64(a.Full - a.Rows + 1) // the rows its last one stands for
		if name != "INDEX" && name != "ROWS" && name != "COLUMNS" && name != "TYPE" && name != "SUMPRODUCT" && name != "FILTER" && a.tailHas(isSpan) {
			return c.unfollowed(), true
		}
		switch name {
		case "ROWS", "COLUMNS", "TYPE", "INDEX", "MATCH", "XMATCH", "XLOOKUP", "LOOKUP", "VLOOKUP", "SUMPRODUCT", "FILTER", "SORT", "TAKE", "DROP", "COUNTIF", "SUMIF", "AVERAGEIF", "COUNTIFS", "SUMIFS", "AVERAGEIFS", "MAXIFS", "MINIFS", "N", "T", "ISREF",
			"CORREL", "PEARSON", "RSQ", "SLOPE", "INTERCEPT", "FORECAST", "FORECAST.LINEAR", "COVAR", "COVARIANCE.P", "COVARIANCE.S", "SUMXMY2", "SUMX2MY2", "SUMX2PY2":
			continue // see there
		case "MAX", "MIN", "MAXA", "MINA", "AND", "OR":
			vals[i] = arrOf(a.solid()) // once says as much as a million times
			continue
		case "UNIQUE":
			if v, ok := opt(vals, 1); ok && (v.Kind != Bool || v.Bool) {
				return c.unfollowed(), true // of its columns, as long as they were
			}
			vals[i] = arrOf(c.lengthened(a, a.Rows+1).solid()) // there more than once
			continue
		case "COUNT", "COUNTA":
			// Only here are there more than the last row to count.
			n := 0.0
			for _, y := range a.last() {
				if y.Kind == Number || name == "COUNTA" {
					n += rest
				}
			}
			others := append([]Value{}, vals...)
			others[i] = arrOf(a.cut())
			if a.Rows == 1 {
				others[i] = arrOf(&Arr{Cols: a.Cols})
			}
			r, done := c.settle(s, name, others)
			if !done {
				r = s.f(c, others)
			}
			if r.Kind == Number {
				r.Num += n
			}
			return r, true
		case "TOCOL", "TOROW":
			if n, ok := opt(vals, 1); ok && (n.Kind == Number && (n.Num == 1 || n.Num == 3)) && !a.tailHas(func(y Value) bool { return y.Kind != Empty }) {
				vals[i] = arrOf(a.cut()) // blanks left out
				continue
			}
		case "CONCAT", "TEXTJOIN":
			skips := name == "CONCAT"
			if name == "TEXTJOIN" {
				skips, _ = boolArg(vals, 1, true)
			}
			if skips && !a.tailHas(func(y Value) bool { return y.Kind != Empty && (y.Kind != Text || y.Str != "") }) {
				vals[i] = arrOf(a.cut())
			} else {
				vals[i] = arrOf(c.lengthened(a, min(a.Full, a.Rows+maxText+1)).solid()) // too long, as it is with them all
			}
			continue
		case "AGGREGATE":
			o, _ := toNumber(vals[1])
			f, _ := toNumber(vals[0])
			skipErr := o == 2 || o == 3 || o == 6 || o == 7
			switch {
			case skipErr && !a.tailHas(func(y Value) bool { return y.Kind != Error && y.Kind != Text && y.Kind != Empty && y.Kind != Bool }),
				!a.tailHas(func(y Value) bool { return y.Kind == Number || y.Kind == Error }):
				vals[i] = arrOf(a.cut())
				continue
			case !skipErr && a.tailHas(isError):
				vals[i] = arrOf(a.solid())
				continue
			case (f == 14 || f == 15) && len(vals) == 4:
				if vals[i] = c.tallEnough(a, vals[3]); vals[i].Kind == Array {
					continue
				}
			}
			return c.unfollowed(), true
		}
		if !numeric[name] {
			return c.unfollowed(), true
		}
		switch {
		case a.tailHas(isError):
			vals[i] = arrOf(a.solid())
			continue
		case !a.tailHas(isNumber):
			vals[i] = arrOf(a.cut())
			continue
		}
		zero := !a.tailHas(func(y Value) bool { return y.Kind == Number && y.Num != 0 })
		switch name {
		case "SUM":
			if zero {
				vals[i] = arrOf(a.solid()) // 0 more, last (see sum)
				continue
			}
			if a.integers() {
				b := &Arr{Rows: a.Rows, Cols: a.Cols, V: append([]Value{}, a.V...)}
				for k, y := range b.last() {
					if y.Kind == Number {
						b.last()[k].Num *= rest
					}
				}
				vals[i] = arrOf(b)
				continue
			}
		case "SUMSQ", "PRODUCT":
			if zero {
				vals[i] = arrOf(a.solid())
				continue
			}
		case "AVERAGE":
			if len(vals) == 1 && a.integers() {
				total, n := 0.0, 0.0
				for k, y := range a.V {
					switch {
					case y.Kind == Error:
						return y, true
					case y.Kind != Number:
					case k >= len(a.V)-a.Cols:
						total, n = total+y.Num*rest, n+rest
					default:
						total, n = total+y.Num, n+1
					}
				}
				return num(total / n), true
			}
		case "LARGE", "SMALL":
			if i == 0 && len(vals) == 2 {
				if vals[i] = c.tallEnough(a, vals[1]); vals[i].Kind == Array {
					continue
				}
			}
		}
		return c.unfollowed(), true
	}
	return Value{}, false
}

// tallEnough repeats a tail's numbers as often as the kth largest, or
// smallest, can need them.
func (c *ctx) tallEnough(a *Arr, k Value) Value {
	most := 0.0
	c.each(k, func(x Value, _ bool) bool {
		if n, err := toNumber(x); err == nil {
			most = max(most, n)
		}
		return true
	})
	if most > 10000 {
		return c.unfollowed()
	}
	return arrOf(c.lengthened(a, min(a.Full, a.Rows+int(most)+1)).solid())
}

// sideBySide reads the arrays of a function that goes through them side by side
// (SUMPRODUCT, CORREL): as toArr, but where one is a whole column, all end alike, with a tail; full is 0 where none has one. ok is false
// where they do not, and the formula is unknown.
func (c *ctx) sideBySide(vals []Value) (arrs []*Arr, full int, ok bool) {
	tail := false
	for _, v := range vals {
		tail = tail || v.Kind == Array && v.Arr.Full != 0 || c.wholeRef(v)
	}
	if !tail {
		for _, v := range vals {
			arrs = append(arrs, c.toArr(v))
		}
		return arrs, 0, true
	}
	at := make([]**Arr, len(vals))
	arrs = make([]*Arr, len(vals))
	for i, v := range vals {
		arrs[i] = c.spread(v)
		if arrs[i].height() != arrs[0].height() {
			return arrs, 0, true // of unequal length: the function's own error
		}
		at[i] = &arrs[i]
	}
	full, ok = c.align(at...)
	return arrs, full, ok
}
