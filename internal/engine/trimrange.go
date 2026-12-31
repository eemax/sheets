package engine

import (
	"math"
	"strings"
)

// TRIMRANGE, and the trimmed references A1:.C9, A1.:C9 and A1.:.C9, stored as
// _TRO_TRAILING(A1:C9) and the like: a range without the empty rows and columns
// at its ends. What it gives is a reference: ROW, SUMIF and A1:… take it. A cell
// with "" is not empty.

func init() {
	reg("TRIMRANGE", &fnSpec{min: 1, max: 3, args: []argKind{aRef, aVal}, lazy: func(c *ctx, a []*node) Value {
		v := c.eval(a[0])
		if v.Kind == Error {
			return v
		}
		var ends [2]int
		for i := range ends {
			if ends[i] = 3; i+1 >= len(a) || a[i+1].kind == nMissing {
				continue
			}
			x := c.child(true).eval(a[i+1])
			if x.Kind == Array || isMulti(x) {
				arr := c.toArr(x)
				out := c.newArr(arr.Rows, arr.Cols) // it is #VALUE! for each: TRIMRANGE(A1:C9,{1,2})
				for j := range out.V {
					out.V[j] = errv(ErrValue)
				}
				return arrOf(tailed(out, arr.Full))
			}
			n, err := toNumber(c.child(true).scalar(x))
			if err != nil {
				return c.known(*err)
			}
			if n != math.Trunc(n) || n < 0 || n > 3 {
				return errv(ErrValue)
			}
			ends[i] = int(n)
		}
		return c.trimmed(v, ends[0], ends[1])
	}})
	for name, ends := range map[string]int{"_TRO_LEADING": 1, "_TRO_TRAILING": 2, "_TRO_ALL": 3} {
		reg(name, &fnSpec{min: 1, max: 1, args: []argKind{aRef}, lazy: func(c *ctx, a []*node) Value { return c.trimmed(c.eval(a[0]), ends, ends) }})
	}
}

// trimmed is a range without its empty rows and columns: 1 those before the
// first filled one, 2 those after the last, 3 both. Values that are no range
// stay as they are.
func (c *ctx) trimmed(v Value, rows, cols int) Value {
	if v.Kind != Ref {
		return v
	}
	if len(v.Ref.Areas) != 1 {
		return errv(ErrValue)
	}
	if isExternal(v.Ref.Sheet) {
		return c.fail(unsupported("a trimmed range of another workbook is not supported"))
	}
	a := v.Ref.Areas[0]
	lastRow, lastCol, ok := c.e.extent(v.Ref.Sheet)
	if !ok {
		return errv(ErrRef)
	}
	in := Area{a.R1, a.C1, min(a.R2, max(lastRow, c.lastRow(v.Ref.Sheet))), min(a.C2, lastCol)}
	filled := func(r1, c1, r2, c2 int) bool {
		for r := r1; r <= r2; r++ {
			if !c.spend((c2 - c1) / 8) {
				return false
			}
			for col := c1; col <= c2; col++ {
				if c.cell(v.Ref.Sheet, r, col).Kind != Empty {
					return true
				}
			}
		}
		return false
	}
	first, last := in.R1, in.R2
	for first <= last && !filled(first, in.C1, first, in.C2) {
		first++
	}
	if c.stopped() {
		return c.halted()
	}
	if first > last || in.C1 > in.C2 {
		return errv(ErrRef) // nothing is in it
	}
	for !filled(last, in.C1, last, in.C2) && last > first {
		last--
	}
	left, right := in.C1, in.C2
	for left < right && !filled(first, left, last, left) {
		left++
	}
	for right > left && !filled(first, right, last, right) {
		right--
	}
	if c.stopped() {
		return c.halted()
	}
	if rows&1 != 0 {
		a.R1 = first
	}
	if rows&2 != 0 {
		a.R2 = last
	}
	if cols&1 != 0 {
		a.C1 = left
	}
	if cols&2 != 0 {
		a.C2 = right
	}
	return Value{Kind: Ref, Ref: &RefV{Sheet: v.Ref.Sheet, Areas: []Area{a}}}
}

// trimSign tells whether a text to be read as a reference has a trimmed one.
func trimSign(text string) bool { return strings.Contains(text, ":.") || strings.Contains(text, ".:") }
