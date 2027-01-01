package engine

import (
	"math"
	"regexp"
	stdslices "slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// lookupEq tells whether a value matches a lookup value exactly, as MATCH,
// VLOOKUP and HLOOKUP do: same type, a number to the last bit
// (MATCH(0.1+0.2,{0.3},0) is #N/A, though =0.1+0.2=0.3 is TRUE), text without
// regard to case and with wildcards when wild.
func lookupEq(x, v Value, wild bool) bool {
	if x.Kind == Empty {
		x = num(0)
	}
	switch x.Kind {
	case Text:
		if v.Kind != Text {
			return false
		}
		if wild && strings.ContainsAny(x.Str, "*?~") {
			return wildMatch(dropTildes(foldCase(x.Str)), foldCase(v.Str))
		}
		return foldCase(x.Str) == foldCase(v.Str)
	case Number:
		return v.Kind == Number && x.Num == v.Num
	case Bool:
		return v.Kind == Bool && x.Bool == v.Bool
	}
	return false
}

// order orders two values of a lookup or a sort: numbers to the last bit,
// others as compare does. Where Excel's systems order two texts apart the
// formula is unknown.
func (c *ctx) order(a, b Value) int {
	if a.Kind == Number && b.Kind == Number {
		switch {
		case a.Num < b.Num:
			return -1
		case a.Num > b.Num:
			return 1
		}
		return 0
	}
	r, sure := c.e.texts.compare(a, b)
	if sure != certain {
		c.fail(languageOrder(a.Str, b.Str))
	}
	return r
}

// approxIndex is the binary search of MATCH, VLOOKUP, HLOOKUP and LOOKUP: the
// last position whose value is <= x where the values are sorted, and in a list
// out of order whatever Excel's search meets, -1 for none. It looks at the
// middle of all the values. From one of another type or an error it goes on
// to the next of x's type; where that is larger, all that stands before it is
// still searched. At an equal one it stops, at the last of a run of them:
// MATCH(2,{3,3,3,"z",1,"z",2,1,1,"a",1},1) is 7, MATCH(5,{TRUE;6;5;1;3},1) is 3,
// MATCH(2,{4,1,7,1,"m",5,1,#N/A,4,"z"},1) is #N/A.
//
// stride lets LOOKUP search a table's first column in place. The last row
// repeats to row n (whole.go). With blanks, that last row is a blank just
// past the data: no copy of the column just to append it. Keep n intact:
// even blanks move the search's midpoints.
func (c *ctx) approxIndex(vals []Value, stride, n int, x Value, blanks bool) int {
	if x.Kind == Empty {
		x = num(0)
	}
	last := len(vals)/stride - 1
	if blanks {
		last++
	}
	value := func(i int) Value {
		if blanks && i >= last {
			return Value{}
		}
		return vals[min(i, last)*stride]
	}
	lo, hi, found := 0, n-1, -1
	for lo <= hi {
		c.e.tick(1)
		mid := (lo + hi) / 2
		at := mid
		for at <= hi && value(at).Kind != x.Kind {
			c.e.tick(1)
			if at++; at > last {
				at = hi + 1
			}
		}
		if at > hi {
			hi = mid - 1
			continue
		}
		switch r := c.order(value(at), x); {
		case r == 0:
			for at < last && value(at+1).Kind == x.Kind && c.order(value(at+1), x) == 0 {
				c.e.tick(1)
				at++
			}
			if at >= last {
				at = n - 1
			}
			return at
		case r < 0:
			found, lo = at, at+1
		default:
			hi = at - 1
		}
	}
	return found
}

// approxOver is approxIndex over the first column of v. The search looks at the
// middle of all the values, and whether Excel counts the blanks past the last
// cell filled of a whole column was not asked: a list in order gives one
// answer, and one out of order is unknown where it hangs on that.
func (c *ctx) approxOver(v Value, vals []Value, n int, x Value) int {
	return c.approxColumn(v, vals, 1, n, x)
}

func (c *ctx) approxColumn(v Value, vals []Value, stride, n int, x Value) int {
	i := c.approxIndex(vals, stride, n, x, false)
	if c.wholeRef(v) && i != c.approxIndex(vals, stride, v.Ref.Areas[0].Rows(), x, true) {
		c.fail(unsupported("the whole-column lookup gives different answers with and without trailing blanks; use a range with an end"))
	}
	return i
}

// matchDown is MATCH's search with -1: from the first value on, it stops at
// the first equal one or before the first smaller one, whatever follows.
// MATCH(5,{9,7,5,5,3,1},-1) is 3, MATCH(5,{9,3,7,5},-1) is 1.
func (c *ctx) matchDown(vals []Value, x Value) int {
	if x.Kind == Empty {
		x = num(0)
	}
	found := -1
	for i, v := range vals {
		if v.Kind != x.Kind {
			continue
		}
		r := c.order(v, x)
		if r < 0 {
			break
		}
		found = i
		if r == 0 {
			break
		}
	}
	return found
}

// lineOf reads a value as a row or column of values; ok is false for a
// two-dimensional one.
func (c *ctx) lineOf(v Value) (vals []Value, n int, ok bool) {
	a := c.toArr(v)
	if rows, cols := shapeOf(v); rows != 1 && cols != 1 {
		return nil, 0, false
	}
	return a.V, max(len(a.V), a.Full), true
}

func init() {
	reg("MATCH", &fnSpec{min: 2, max: 3, args: []argKind{aVal, aRef, aVal}, f: func(c *ctx, a []Value) Value {
		x := a[0]
		if x.Kind == Error {
			return x
		}
		if a[1].Kind == Error {
			return a[1]
		}
		if tooLong(x) {
			return errv(ErrValue)
		}
		vals, n, ok := c.lineOf(a[1])
		if !ok {
			return errv(ErrNA)
		}
		typ := 1.0
		if len(a) > 2 {
			if isMissing(a[2]) {
				typ = 0
			} else {
				t, err := toNumber(a[2])
				if err != nil {
					return *err
				}
				typ = t
			}
		}
		switch {
		case typ == 0:
			k, first := c.columnOf(a[1])
			if i := c.find(k, first, vals, x, true); i >= 0 {
				return num(float64(i + 1))
			}
			return errv(ErrNA)
		case typ > 0:
			if i := c.approxOver(a[1], vals, n, x); i >= 0 {
				return num(float64(i + 1))
			}
		default:
			if i := c.matchDown(vals, x); i >= 0 {
				if i == len(vals)-1 && n > len(vals) && c.order(vals[i], x) != 0 {
					i = n - 1 // larger all the way down
				}
				return num(float64(i + 1))
			}
		}
		return errv(ErrNA)
	}})
	vh := func(vertical bool) *fnSpec {
		return &fnSpec{min: 3, max: 4, args: []argKind{aVal, aRef, aVal, aVal}, f: func(c *ctx, a []Value) Value {
			x := a[0]
			if x.Kind == Error {
				return x
			}
			if a[1].Kind == Error {
				return a[1]
			}
			idx, err := toNumber(a[2])
			if err != nil {
				return *err
			}
			approx := true
			if len(a) > 3 {
				if isMissing(a[3]) {
					approx = false
				} else {
					b, err := toBool(a[3])
					if err != nil {
						return *err
					}
					approx = b
				}
			}
			if tooLong(x) {
				return errv(ErrValue)
			}
			if vertical {
				if v, ok := c.lookedUp(a[1], x, int(whole(idx)), approx); ok {
					return v
				}
			}
			t := c.toArr(a[1])
			n := int(whole(idx))
			width := t.Cols
			if !vertical {
				width = t.Rows
			}
			length := t.height()
			if !vertical {
				length = t.Cols
			}
			key := make([]Value, min(length, max(t.Rows, t.Cols)))
			if vertical {
				key = key[:t.Rows]
			}
			for i := range key {
				if vertical {
					key[i] = t.At(i, 0)
				} else {
					key[i] = t.At(0, i)
				}
			}
			pos := -1
			if approx {
				pos = min(c.approxOver(a[1], key, length, x), len(key)-1)
			} else {
				pos = c.find(nil, 0, key, x, true)
			}
			// The value is looked for before the column is looked at:
			// VLOOKUP(99,A1:G8,9,FALSE) is #N/A where 99 is not found.
			switch {
			case pos < 0:
				return errv(ErrNA)
			case n < 1:
				return errv(ErrValue)
			case n > width:
				return errv(ErrRef)
			}
			if vertical {
				return t.At(pos, n-1)
			}
			return t.At(n-1, pos)
		}}
	}
	reg("VLOOKUP", vh(true))
	reg("HLOOKUP", vh(false))
	reg("INDEX", &fnSpec{min: 1, max: 4, args: []argKind{aArr, aVal, aVal, aVal}, f: indexFn})
	reg("LOOKUP", &fnSpec{min: 2, max: 3, args: []argKind{aVal, aArr, aArr}, f: func(c *ctx, a []Value) Value {
		x := a[0]
		if x.Kind == Error {
			return x
		}
		if a[1].Kind == Error {
			return a[1]
		}
		if tooLong(x) {
			return errv(ErrValue)
		}
		look := c.toArr(a[1])
		var key, res []Value
		n, tail := 0, false
		if len(a) > 2 && !isMissing(a[2]) {
			key, n, _ = c.lineOf(a[1])
			if key == nil {
				if look.Full != 0 {
					return c.unfollowed()
				}
				key, n = look.V, len(look.V)
			}
			r := c.toArr(a[2])
			if res = r.V; r.Full != 0 && r.Full != n {
				return c.unfollowed()
			}
			tail = r.Full != 0
		} else if r, cols := shapeOf(a[1]); cols > r {
			// The array form: search the first row, return from the last.
			for j := 0; j < look.Cols; j++ {
				key = append(key, look.At(0, j))
				res = append(res, look.At(look.Rows-1, j))
			}
		} else if !c.e.Plain && look.Cols > 0 {
			i := c.approxColumn(a[1], look.V, look.Cols, look.height(), x)
			if i < 0 {
				return errv(ErrNA)
			}
			return c.noSpan(look.At(min(i, look.Rows-1), look.Cols-1))
		} else {
			for i := 0; i < look.Rows; i++ {
				key = append(key, look.At(i, 0))
				res = append(res, look.At(i, look.Cols-1))
			}
			n, tail = look.height(), look.Full != 0
		}
		if n = max(n, len(key)); look.Full == 0 {
			n = len(key)
		}
		i := c.approxOver(a[1], key, n, x)
		if i < 0 {
			return errv(ErrNA)
		}
		if tail {
			return c.noSpan(res[min(i, len(res)-1)])
		}
		if i >= len(res) {
			// The result range goes on past its end, along its line:
			// LOOKUP(9,P1:P8,A1:A7) can give A8.
			if r := a[2]; r.Kind == Ref && len(r.Ref.Areas) == 1 && len(res) > 1 {
				if ar := r.Ref.Areas[0]; ar.C1 == ar.C2 {
					return c.cell(r.Ref.Sheet, ar.R1+i, ar.C1)
				} else if ar.R1 == ar.R2 {
					return c.cell(r.Ref.Sheet, ar.R1, ar.C1+i)
				}
			}
			return unsupported("LOOKUP's result is past the end of its result range")
		}
		return res[i]
	}})
	reg("XLOOKUP", &fnSpec{min: 3, max: 6, args: []argKind{aVal, aArr, aArr, aVal, aVal, aVal}, f: xlookup})
	reg("XMATCH", &fnSpec{min: 2, max: 4, args: []argKind{aVal, aArr, aVal, aVal}, f: func(c *ctx, a []Value) Value {
		x := a[0]
		if x.Kind == Error {
			return x
		}
		vals, n, ok := c.lineOf(a[1])
		if !ok {
			return errv(ErrValue)
		}
		k, first := c.columnOf(a[1])
		i, bad := c.xfind(k, first, vals, x, a, 2)
		if bad != nil {
			return *bad
		}
		if n > len(vals) && !c.firstFound(a, 2) {
			return c.unfollowed()
		}
		if i < 0 {
			return errv(ErrNA)
		}
		return num(float64(i + 1))
	}})
	reg("OFFSET", &fnSpec{min: 3, max: 5, args: []argKind{aRef, aRef, aRef, aRef, aRef}, f: func(c *ctx, a []Value) Value {
		for i := 1; i < len(a); i++ {
			if c.lifts(a[i]) {
				return c.fail(unsupported("OFFSET with several offsets at once gives several references, which the sheets calculator follows in SUMIF, SUBTOTAL and the like alone"))
			}
			if !isMissing(a[i]) {
				a[i] = c.scalar(a[i])
			}
		}
		return offset(a)
	}})
	reg("INDIRECT", &fnSpec{min: 1, max: 2, f: func(c *ctx, a []Value) Value {
		text, err := toText(a[0])
		if err != nil {
			return *err
		}
		a1, err := boolArg(a, 1, true)
		if err != nil {
			return *err
		}
		if a1 && trimSign(text) {
			// Desktop Excel gives #NUM! for INDIRECT("A1:.A9"), the one for the web #REF!.
			return c.fail(unsupported("INDIRECT of a trimmed reference is not supported"))
		}
		if cell, whole := strings.CutSuffix(strings.TrimRight(text, " "), "#"); whole {
			if !a1 || strings.HasSuffix(text, " ") { // not asked of Excel
				return c.fail(unsupported("INDIRECT of an array's result, written so, is not supported"))
			}
			return c.spillOf(c.indirect(cell, a1))
		}
		return c.indirect(text, a1)
	}})
	reg("ADDRESS", &fnSpec{min: 2, max: 5, f: func(c *ctx, a []Value) Value {
		r, err := toNumber(a[0])
		if err != nil {
			return *err
		}
		col, err := toNumber(a[1])
		if err != nil {
			return *err
		}
		absNum, err := numArg(a, 2, 1)
		if err != nil {
			return *err
		}
		a1, err := boolArg(a, 3, true)
		if err != nil {
			return *err
		}
		// 1 to 4, and no other: ADDRESS(2,3,5) is #VALUE!.
		if absNum = whole(absNum); absNum < 1 || absNum > 4 {
			return errv(ErrValue)
		}
		// A relative row or column of R1C1 counts from the formula's cell,
		// so it may be 0 or less: ADDRESS(-1,2,3,FALSE) is "R[-1]C2".
		relRow, relCol := !a1 && absNum >= 3, !a1 && (absNum == 2 || absNum == 4)
		if r < 1 && !relRow || col < 1 && !relCol || r > float64(maxRows) || col > grid.MaxCols || r <= -float64(maxRows) || col <= -grid.MaxCols {
			return errv(ErrValue)
		}
		ri, ci := int(whole(r)), int(whole(col))
		var s string
		ab := int(absNum)
		if a1 {
			cs, rs := grid.ColName(ci), strconv.Itoa(ri)
			switch ab {
			case 1:
				s = "$" + cs + "$" + rs
			case 2:
				s = cs + "$" + rs
			case 3:
				s = "$" + cs + rs
			default:
				s = cs + rs
			}
		} else {
			part := func(letter string, n int, relative bool) string {
				switch {
				case !relative:
					return letter + strconv.Itoa(n)
				case n == 0:
					return letter
				}
				return letter + "[" + strconv.Itoa(n) + "]"
			}
			s = part("R", ri, relRow) + part("C", ci, relCol)
		}
		if sheet, ok := opt(a, 4); ok {
			name, err := toText(sheet)
			if err != nil {
				return *err
			}
			s = grid.QuoteSheet(name) + "!" + s
		}
		return str(s)
	}})
	reg("TRANSPOSE", &fnSpec{min: 1, max: 1, args: []argKind{aArr}, f: func(c *ctx, a []Value) Value {
		if a[0].Kind == Error {
			return a[0]
		}
		return arrOf(c.transpose(c.toArr(a[0])))
	}})
	reg("SEQUENCE", &fnSpec{min: 1, max: 4, f: func(c *ctx, a []Value) Value {
		r, err := numArg(a, 0, 1)
		if err != nil {
			return *err
		}
		cols, err := numArg(a, 1, 1)
		if err != nil {
			return *err
		}
		start, err := numArg(a, 2, 1)
		if err != nil {
			return *err
		}
		step, err := numArg(a, 3, 1)
		if err != nil {
			return *err
		}
		// Neither side goes below 0 or past 1,048,576, the grid's rows
		// (columns as well, though it has fewer): SEQUENCE(1E+10) and
		// SEQUENCE(-0.5) are #VALUE!. Below 1 there is nothing: #CALC!.
		r, cols = whole(r), whole(cols)
		if r < 0 || cols < 0 || r >= float64(maxRows)+1 || cols >= float64(maxRows)+1 {
			return errv(ErrValue)
		}
		ri, ci := int(r), int(cols)
		if ri < 1 || ci < 1 {
			return errv(ErrCalc)
		}
		if ri > formulaValues/ci {
			return unsupported("SEQUENCE makes more values than the sheets calculator holds")
		}
		out := c.newArr(ri, ci)
		for i := range out.V {
			out.V[i] = num(start + float64(i)*step)
		}
		return arrOf(out)
	}})
	reg("UNIQUE", &fnSpec{min: 1, max: 3, args: []argKind{aArr, aVal, aVal}, f: func(c *ctx, a []Value) Value {
		x := c.toArr(a[0])
		byCol, err := boolArg(a, 1, false)
		if err != nil {
			return *err
		}
		once, err := boolArg(a, 2, false)
		if err != nil {
			return *err
		}
		items, n := c.slices(x, byCol)
		same := &sameness{c: c}
		keyOf := func(vs []Value) string { return same.key(vs...) }
		count := map[string]int{}
		for _, it := range items {
			count[keyOf(it)]++
		}
		seen := map[string]bool{}
		var keep [][]Value
		for _, it := range items {
			k := keyOf(it)
			if seen[k] || once && count[k] > 1 {
				continue
			}
			seen[k] = true
			keep = append(keep, it)
		}
		if len(keep) == 0 {
			return errv(ErrCalc)
		}
		return arrOf(c.unslices(keep, n, byCol))
	}})
	reg("SORT", &fnSpec{min: 1, max: 4, args: []argKind{aArr, aArr, aArr, aVal}, f: func(c *ctx, a []Value) Value {
		x := c.toArr(a[0])
		byCol, err := boolArg(a, 3, false)
		if err != nil {
			return *err
		}
		// SORT(A1:B8,{2,1},{1,-1}): several keys; one order serves all.
		list := func(i int) ([]float64, *Value) {
			v, ok := opt(a, i)
			if !ok {
				return []float64{1}, nil
			}
			var out []float64
			for _, y := range c.toArr(v).V {
				n, err := toNumber(y)
				if err != nil {
					return nil, err
				}
				out = append(out, math.Floor(n))
			}
			return out, nil
		}
		idx, err := list(1)
		if err != nil {
			return *err
		}
		orders, err := list(2)
		if err != nil {
			return *err
		}
		if len(orders) != 1 && len(orders) != len(idx) {
			return errv(ErrValue)
		}
		items, n := c.slices(x, byCol)
		var keys []sortKey
		// Each requested key copies a whole column (or row), even
		// when the same column is requested many times.
		c.e.space.reserve(len(idx), len(items))
		for i, k := range idx {
			key := sortKey{order: orders[0]}
			if len(orders) > 1 {
				key.order = orders[i]
			}
			if k < 1 || k > float64(n) {
				return errv(ErrValue)
			}
			key.vals = make([]Value, len(items))
			for j, it := range items {
				key.vals[j] = it[int(k)-1]
			}
			keys = append(keys, key)
		}
		v := c.sorted(items, n, byCol, keys)
		if x.Full != 0 && v.Kind != Error {
			// The blank rows past the last one filled stay at the end.
			filled := func(y Value) bool { return y.Kind != Empty }
			if byCol || x.tailHas(filled) || v.Arr.tailHas(filled) {
				return c.unfollowed()
			}
			return arrOf(tailed(v.Arr, x.Full))
		}
		return v
	}})
	reg("SORTBY", &fnSpec{min: 2, max: -1, args: []argKind{aArr, aArr}, f: func(c *ctx, a []Value) Value {
		x := c.toArr(a[0])
		// Each key is a column as long as the rows it sorts, or a row that
		// sorts the columns; any other shape is #VALUE!.
		rows, cols := shapeOf(a[0])
		var keys []sortKey
		byCol := false
		for i := 1; i < len(a); i += 2 {
			if a[i].Kind == Error {
				return a[i]
			}
			r, cc := shapeOf(a[i])
			across := r == 1 && cc == cols && !(cc == 1 && r == rows)
			if !across && (cc != 1 || r != rows) || i > 1 && across != byCol {
				return errv(ErrValue)
			}
			byCol = across
			key := sortKey{vals: c.toArr(a[i]).V, order: 1}
			if o, ok := opt(a, i+1); ok {
				if isMulti(o) {
					return unsupported("SORTBY with several orders for one key is not supported by the sheets calculator")
				}
				n, err := toNumber(c.scalar(o))
				if err != nil {
					return *err
				}
				key.order = math.Floor(n)
			}
			keys = append(keys, key)
		}
		items, n := c.slices(x, byCol)
		return c.sorted(items, n, byCol, keys)
	}})
	reg("FILTER", &fnSpec{min: 2, max: 3, args: []argKind{aArr, aArr, aVal}, f: func(c *ctx, a []Value) Value {
		if a[0].Kind == Error {
			return a[0]
		}
		if a[1].Kind == Error {
			return a[1]
		}
		both, full, ok := c.sideBySide(a[:2])
		if !ok {
			return c.unfollowed()
		}
		x, inc := both[0], both[1]
		if full != 0 && inc.Cols != 1 {
			return c.unfollowed()
		}
		// A column of tests keeps rows; a row of tests keeps columns.
		var byCol bool
		switch {
		case inc.Cols == 1 && inc.height() == x.height():
		case inc.height() == 1 && inc.Cols == x.Cols:
			byCol = true
		default:
			return errv(ErrValue)
		}
		items, n := c.slices(x, byCol)
		var keep [][]Value
		for i, it := range items {
			v := c.noSpan(inc.V[i])
			if v.Kind == Error {
				return v
			}
			b, err := toBool(v)
			if err != nil {
				return *err
			}
			if b {
				if full != 0 && i == len(items)-1 {
					return c.unfollowed() // a million rows
				}
				keep = append(keep, it)
			}
		}
		if len(keep) == 0 {
			if v, ok := opt(a, 2); ok {
				return v
			}
			return errv(ErrCalc)
		}
		out := c.unslices(keep, n, byCol)
		if byCol && x.Full != 0 {
			out = tailed(out, x.Full)
		}
		return arrOf(out)
	}})
	takeDrop := func(take bool) *fnSpec {
		return &fnSpec{min: 2, max: 3, args: []argKind{aArr, aVal, aVal}, f: func(c *ctx, a []Value) Value {
			rows, cols := shapeOf(a[0])
			// Left out: TAKE keeps every row or column, DROP drops none.
			defRows, defCols := float64(rows), float64(cols)
			if !take {
				defRows, defCols = 0, 0
			}
			r, err := numArg(a, 1, defRows)
			if err != nil {
				return *err
			}
			cc, err := numArg(a, 2, defCols)
			if err != nil {
				return *err
			}
			r1, r2 := span(rows, clampInt(r), take)
			c1, c2 := span(cols, clampInt(cc), take)
			if r2 <= r1 || c2 <= c1 {
				return errv(ErrCalc)
			}
			if a[0].Kind == Ref && len(a[0].Ref.Areas) == 1 {
				// Of a range a range: COUNTIF(TAKE(A1:A8,3),">1") reads it.
				ar := a[0].Ref.Areas[0]
				return Value{Kind: Ref, Ref: &RefV{Sheet: a[0].Ref.Sheet, Areas: []Area{{ar.R1 + r1, ar.C1 + c1, ar.R1 + r2 - 1, ar.C1 + c2 - 1}}}}
			}
			x := c.toArr(a[0])
			full := 0
			if x.Full != 0 && r2 > x.Rows {
				// Rows of its tail are alike: a few are written out, many stay a tail.
				full = r2 - r1
				r1 = min(r1, x.Rows-1)
				r2 = x.Rows
			}
			out := c.newArr(r2-r1, c2-c1)
			for i := r1; i < r2; i++ {
				for j := c1; j < c2; j++ {
					out.V[(i-r1)*(c2-c1)+j-c1] = x.At(i, j)
				}
			}
			if full != 0 {
				out = tailed(c.lengthened(out, min(full, 1000)), full)
			}
			return arrOf(out)
		}}
	}
	reg("TAKE", takeDrop(true))
	reg("DROP", takeDrop(false))
	chooseLines := func(cols bool) *fnSpec {
		return &fnSpec{min: 2, max: -1, args: []argKind{aArr, aRef}, f: func(c *ctx, a []Value) Value {
			x := c.toArr(a[0])
			items, n := c.slices(x, cols)
			var keep [][]Value
			var which []Value
			for _, v := range a[1:] { // each may be several: CHOOSEROWS(A1:B9,{3,1},9)
				if v.Kind != Array {
					if !c.lifts(v) {
						v = c.scalar(v)
					}
					v = arrOf(c.toArr(v))
				}
				if v.Arr.Rows > 1 && v.Arr.Cols > 1 {
					return errv(ErrValue)
				}
				c.e.space.reserve(1, len(v.Arr.V))
				which = append(which, v.Arr.V...)
			}
			for _, v := range which {
				k, err := toNumber(v)
				if err != nil {
					return *err
				}
				i := int(k)
				if i < 0 {
					i = len(items) + i + 1
				}
				if i < 1 || i > len(items) {
					return errv(ErrValue)
				}
				keep = append(keep, items[i-1])
			}
			return arrOf(c.unslices(keep, n, cols))
		}}
	}
	reg("CHOOSECOLS", chooseLines(true))
	reg("CHOOSEROWS", chooseLines(false))
	stack := func(vertical bool) *fnSpec {
		return &fnSpec{min: 1, max: -1, args: []argKind{aArr}, f: func(c *ctx, a []Value) Value {
			var parts []*Arr
			rows, cols := 0, 0
			for _, v := range a {
				x := c.toArr(v)
				parts = append(parts, x)
				if vertical {
					rows += x.Rows
					cols = max(cols, x.Cols)
				} else {
					cols += x.Cols
					rows = max(rows, x.Rows)
				}
			}
			if rows > maxRows {
				return errv(ErrNum)
			}
			out := c.newArr(rows, cols)
			for i := range out.V {
				out.V[i] = errv(ErrNA)
			}
			off := 0
			for _, x := range parts {
				for i := 0; i < x.Rows; i++ {
					for j := 0; j < x.Cols; j++ {
						if vertical {
							out.V[(off+i)*cols+j] = x.At(i, j)
						} else {
							out.V[i*cols+off+j] = x.At(i, j)
						}
					}
				}
				if vertical {
					off += x.Rows
				} else {
					off += x.Cols
				}
			}
			return arrOf(out)
		}}
	}
	reg("VSTACK", stack(true))
	reg("HSTACK", stack(false))
	toLine := func(col bool) *fnSpec {
		return &fnSpec{min: 1, max: 3, args: []argKind{aArr, aVal, aVal}, f: func(c *ctx, a []Value) Value {
			x := c.toArr(a[0])
			ignore, err := numArg(a, 1, 0)
			if err != nil {
				return *err
			}
			byCol, err := boolArg(a, 2, false)
			if err != nil {
				return *err
			}
			// Its flags are 0 to 3: TOCOL(B3:D5,4) is #VALUE!.
			if ignore = math.Floor(ignore); ignore < 0 || ignore > 3 {
				return errv(ErrValue)
			}
			var vals []Value
			add := func(v Value) {
				switch {
				case int(ignore)&1 != 0 && v.Kind == Empty, int(ignore)&2 != 0 && v.Kind == Error:
					return
				}
				vals = append(vals, v)
			}
			if byCol {
				for j := 0; j < x.Cols; j++ {
					for i := 0; i < x.Rows; i++ {
						add(x.At(i, j))
					}
				}
			} else {
				for _, v := range x.V {
					add(v)
				}
			}
			if len(vals) == 0 {
				return errv(ErrCalc)
			}
			var out *Arr
			if col {
				out = c.newArr(len(vals), 1)
			} else {
				out = c.newArr(1, len(vals))
			}
			copy(out.V, vals)
			return arrOf(out)
		}}
	}
	reg("TOCOL", toLine(true))
	reg("TOROW", toLine(false))
}

func blankZero(v Value) Value {
	if v.Kind == Empty {
		return num(0)
	}
	return v
}

// span gives the part TAKE or DROP keeps of n lines: k from the start, -k
// from the end.
func span(n, k int, take bool) (int, int) {
	switch {
	case take && k >= 0:
		return 0, min(k, n)
	case take:
		return max(0, n+k), n
	case k >= 0:
		return min(k, n), n
	}
	return 0, max(0, n+k)
}

func (c *ctx) transpose(x *Arr) *Arr {
	out := c.newArr(x.Cols, x.Rows)
	for i := range x.Rows {
		for j := range x.Cols {
			out.V[j*x.Rows+i] = x.At(i, j)
		}
	}
	return out
}

// slices splits an array into rows (or columns, byCol), for reading only.
func (c *ctx) slices(x *Arr, byCol bool) ([][]Value, int) {
	if byCol {
		x = c.transpose(x)
	}
	out := make([][]Value, x.Rows)
	for i := range out {
		out[i] = x.V[i*x.Cols : (i+1)*x.Cols : (i+1)*x.Cols]
	}
	return out, x.Cols
}

func (c *ctx) unslices(items [][]Value, n int, byCol bool) *Arr {
	if byCol {
		out := c.newArr(n, len(items))
		for j, col := range items {
			for i := 0; i < n && i < len(col); i++ {
				out.V[i*len(items)+j] = col[i]
			}
		}
		return out
	}
	out := c.newArr(len(items), n)
	for i, row := range items {
		copy(out.V[i*n:], row)
	}
	return out
}

// shapeOf is how many rows and columns a value has, a whole column all of
// its sheet's.
func shapeOf(v Value) (rows, cols int) {
	switch v.Kind {
	case Array:
		return v.Arr.height(), v.Arr.Cols
	case Ref:
		return v.Ref.Areas[0].Rows(), v.Ref.Areas[0].Cols()
	}
	return 1, 1
}

// sortKey is one key of a sort: its value for each item, and 1 or -1.
type sortKey struct {
	vals  []Value
	order float64
}

// sorted sorts the rows, or columns, of an array by its keys. A blank comes
// last whichever the order: SORT(B1:B8,1,-1) ends with it.
func (c *ctx) sorted(items [][]Value, n int, byCol bool, keys []sortKey) Value {
	for _, k := range keys {
		if k.order != 1 && k.order != -1 {
			return errv(ErrValue) // SORT(A1:A8,1,0), SORT(A1:A8,1,2)
		}
	}
	order := c.sortOrder(len(items), keys)
	if c.stopped() {
		return c.halted()
	}
	out := make([][]Value, len(items))
	for i, k := range order {
		out[i] = items[k]
	}
	return arrOf(c.unslices(out, n, byCol))
}

// sortCompare orders values as SORT does: numbers (to the last bit), text,
// logical values, errors by their number (#NULL!, #DIV/0!, #VALUE!, #REF!,
// #NAME?, #NUM!, #N/A), all of that turned around when down, then blanks.
func (o *textOrder) sortCompare(a, b Value, down bool) (r int, sure certainty) {
	if a.Kind == Empty || b.Kind == Empty {
		return sign(int(b2f(a.Kind == Empty)) - int(b2f(b.Kind == Empty))), certain
	}
	ra, rb := typeRank(a.Kind), typeRank(b.Kind)
	switch {
	case ra != rb:
		r = sign(ra - rb)
	case a.Kind == Error:
		r = sign(stdslices.Index(errorCodes, a.Str) - stdslices.Index(errorCodes, b.Str))
	case a.Kind == Number:
		if a.Num < b.Num {
			r = -1
		} else if a.Num > b.Num {
			r = 1
		}
	default:
		r, sure = o.compare(a, b)
	}
	if down {
		r = -r
	}
	return r, sure
}

// indexFn is INDEX(array, row, col, area): a reference into a reference,
// or a value of an array. Row or column 0 takes the whole column or row.
func indexFn(c *ctx, a []Value) Value {
	v := a[0]
	if v.Kind == Error {
		return v
	}
	rowV, hasRow := opt(a, 1)
	colV, hasCol := opt(a, 2)
	var r, col int
	if hasRow {
		if rowV.Kind == Error {
			return rowV
		}
		n, err := toNumber(rowV)
		if err != nil {
			return *err
		}
		r = int(whole(n))
	}
	if hasCol {
		if colV.Kind == Error {
			return colV
		}
		n, err := toNumber(colV)
		if err != nil {
			return *err
		}
		col = int(whole(n))
	}
	if r < 0 || col < 0 {
		return errv(ErrValue)
	}
	if v.Kind == Ref {
		areaN := 1
		if av, ok := opt(a, 3); ok {
			n, err := toNumber(av)
			if err != nil {
				return *err
			}
			areaN = int(n)
		}
		if areaN < 1 || areaN > len(v.Ref.Areas) {
			return errv(ErrRef)
		}
		ar := v.Ref.Areas[areaN-1]
		rows, cols := ar.Rows(), ar.Cols()
		// INDEX(A1:B8,3), one number for a range of rows and columns, is
		// #REF!; INDEX(A1:B8,3,) is the row, and so is INDEX({1,2;3,4},2).
		if len(a) == 2 && rows > 1 && cols > 1 {
			return errv(ErrRef)
		}
		// One index into a single row or column runs along it.
		if hasRow && !hasCol && rows == 1 && cols > 1 {
			r, col = 1, r
		}
		if !hasCol && cols == 1 && !hasRow {
			col = 1
		}
		if r > rows || col > cols {
			return errv(ErrRef)
		}
		out := ar
		if r > 0 {
			out.R1, out.R2 = ar.R1+r-1, ar.R1+r-1
		}
		if col > 0 {
			out.C1, out.C2 = ar.C1+col-1, ar.C1+col-1
		}
		if !hasCol && cols > 1 && r > 0 && rows > 1 {
			// INDEX(A1:C5, 2) on a two-dimensional range: the whole row.
			out.C1, out.C2 = ar.C1, ar.C2
		}
		return Value{Kind: Ref, Ref: &RefV{Sheet: v.Ref.Sheet, Areas: []Area{out}}}
	}
	x := c.toArr(v)
	along := hasRow && !hasCol && x.height() == 1
	if along {
		r, col = 1, r
	} else if !hasCol && x.Cols == 1 {
		col = 1
	}
	if r > x.height() || col > x.Cols {
		return errv(ErrRef)
	}
	if r = min(r, x.Rows); r > 0 && x.Full != 0 {
		for _, v := range x.V[(r-1)*x.Cols : r*x.Cols] {
			c.noSpan(v)
		}
	}
	switch {
	case r > 0 && col > 0:
		// Of two or more in a column by the row alone, an array of one, of which SUM and
		// COUNT skip a text or a logical value: =SUM(INDEX({TRUE;FALSE},1)) is
		// 0, =SUM(INDEX({TRUE;FALSE},1,1)) and =SUM(INDEX({TRUE,FALSE},1)) are 1.
		if hasCol || along {
			return x.At(r-1, col-1)
		}
		out := c.newArr(1, 1)
		out.V[0] = x.At(r-1, col-1)
		return arrOf(out)
	case r > 0:
		out := c.newArr(1, x.Cols)
		copy(out.V, x.V[(r-1)*x.Cols:r*x.Cols])
		return arrOf(out)
	case col > 0:
		out := c.newArr(x.Rows, 1)
		for i := 0; i < x.Rows; i++ {
			out.V[i] = x.At(i, col-1)
		}
		return arrOf(tailed(out, x.Full))
	}
	return arrOf(x)
}

// xfind is XLOOKUP's and XMATCH's search, its two modes the arguments from
// at: 0 exact, -1 exact or next smaller, 1 exact or next larger, 2 wildcards,
// 3 a regular expression; then 1 from the first, -1 from the last, 2 and -2
// binary. Any other is #VALUE!, and so are wildcards searched binary. It
// gives -1 for none.
//
// Unlike MATCH it finds text as = does (ß is ss), and a blank is a value that
// matches a blank alone: XMATCH(D1,B1:B8) with D1 blank passes over a 0. The
// next smaller or larger is in SORT's order, across types, a blank last:
// XMATCH("a",{1,2,TRUE},-1) is 2.
func (c *ctx) xfind(k *column, first int, vals []Value, x Value, a []Value, at int) (int, *Value) {
	m, err := numArg(a, at, 0)
	if err != nil {
		return 0, err
	}
	s, err := numArg(a, at+1, 1)
	if err != nil {
		return 0, err
	}
	mode, search := int(math.Floor(m)), int(math.Floor(s))
	if mode < -1 || mode > 3 || search < -2 || search > 2 || search == 0 || mode >= 2 && (search == 2 || search == -2) {
		e := errv(ErrValue)
		return 0, &e
	}
	if mode == 3 && x.Kind == Text {
		e := unsupported("it looks for a regular expression, which the sheets calculator cannot")
		return 0, &e
	}
	eq := func(v Value) bool {
		switch {
		case x.Kind == Empty || v.Kind == Empty:
			return x.Kind == v.Kind
		case x.Kind != Text || v.Kind != Text:
			return lookupEq(x, v, false)
		case mode == 2:
			return lookupEq(x, v, true)
		}
		r, sure := c.e.texts.compareText(x.Str, v.Str)
		if sure == uncertain {
			c.fail(languageOrder(x.Str, v.Str))
		}
		return r == 0
	}
	if search == 2 || search == -2 {
		// On from an equal one it looks for one further left, or, in a falling
		// list, further right: XMATCH(3,{1,3,3,3,7},0,2) is 2 and
		// XMATCH(3,{7,3,3,3,1},0,-2) is 4. In a list out of order what is found
		// depends on where the search looks: XMATCH(5,{2,4,5,4,5,7,8,9},0,2)
		// is 5, XMATCH(3,{1,"a",3,3,"b",5,7,8},0,2) is 4.
		lo, hi, found := 0, len(vals)-1, -1
		for lo <= hi {
			mid := (lo + hi) / 2
			r, sure := c.e.texts.sortCompare(vals[mid], x, false)
			if sure != certain {
				c.fail(languageOrder(vals[mid].Str, x.Str))
			}
			if r == 0 && eq(vals[mid]) {
				found = mid
			}
			if search == 2 && r < 0 || search == -2 && r >= 0 {
				lo = mid + 1
			} else {
				hi = mid - 1
			}
		}
		next := lo // the one after where x would stand, or before
		if (search == 2) == (mode == -1) {
			next = hi
		}
		if found < 0 && mode != 0 && next >= 0 && next < len(vals) {
			found = next
		}
		return found, nil
	}
	at0 := func(i int) int { // the i-th looked at
		if search == -1 {
			return len(vals) - 1 - i
		}
		return i
	}
	if some, ok := c.mayEqual(k, x, mode == 2, first, first+len(vals)-1); ok {
		for i := range some {
			if search == -1 {
				i = len(some) - 1 - i
			}
			if at := int(some[i]) - first; eq(vals[at]) {
				return at, nil
			}
		}
	} else {
		c.e.tick(len(vals) / 4)
		if x.Kind == Text && mode == 2 {
			same := equalTo(x, true)
			was := eq
			eq = func(v Value) bool {
				if v.Kind == Text {
					return same(v)
				}
				return was(v)
			}
		}
		for i := range vals {
			if i = at0(i); eq(vals[i]) {
				return i, nil
			}
		}
	}
	if mode != -1 && mode != 1 {
		return -1, nil
	}
	if i, ok := c.nearest(k, x, mode, search, first, first+len(vals)-1); ok {
		return i, nil
	}
	c.e.tick(len(vals) / 4)
	best := -1
	before := func(p, q Value) bool { // p comes before q in the direction looked in
		r, sure := c.e.texts.sortCompare(p, q, false)
		if sure != certain {
			c.fail(languageOrder(p.Str, q.Str))
		}
		return mode == -1 && r < 0 || mode == 1 && r > 0
	}
	for i := range vals {
		i = at0(i)
		if v := vals[i]; before(v, x) && (best < 0 || before(vals[best], v)) {
			best = i
		}
	}
	return best, nil
}

func xlookup(c *ctx, a []Value) Value {
	x := a[0]
	if x.Kind == Error {
		return x
	}
	if a[1].Kind == Error {
		return a[1]
	}
	if a[2].Kind == Error {
		return a[2]
	}
	look := c.toArr(a[1])
	if look.height() != 1 && look.Cols != 1 {
		return errv(ErrValue)
	}
	// The two must be as long as each other: XLOOKUP(20,G1:G8,A1:A7) is
	// #VALUE!, found or not.
	rows, cols := shapeOf(a[1])
	retRows, retCols := shapeOf(a[2])
	vertical := cols == 1 && rows == retRows
	if !vertical && (rows != 1 || cols != retCols) {
		return errv(ErrValue)
	}
	k, first := c.columnOf(a[1])
	i, bad := c.xfind(k, first, look.V, x, a, 4)
	if bad != nil {
		return *bad
	}
	if look.Full != 0 && !c.firstFound(a, 4) {
		return c.unfollowed()
	}
	if i < 0 {
		if v, ok := opt(a, 3); ok {
			return v
		}
		return errv(ErrNA)
	}
	ret := a[2]
	if ret.Kind == Ref && len(ret.Ref.Areas) == 1 {
		ar := ret.Ref.Areas[0]
		out := ar
		if vertical {
			if i >= ar.Rows() {
				return errv(ErrValue)
			}
			out.R1, out.R2 = ar.R1+i, ar.R1+i
		} else {
			if i >= ar.Cols() {
				return errv(ErrValue)
			}
			out.C1, out.C2 = ar.C1+i, ar.C1+i
		}
		return Value{Kind: Ref, Ref: &RefV{Sheet: ret.Ref.Sheet, Areas: []Area{out}}}
	}
	r := c.toArr(ret)
	if vertical {
		if r.Full != 0 {
			i = min(i, r.Rows-1)
			for _, v := range r.V[i*r.Cols : (i+1)*r.Cols] {
				c.noSpan(v)
			}
		}
		if i >= r.Rows {
			return errv(ErrValue)
		}
		if r.Cols == 1 {
			return r.At(i, 0)
		}
		out := c.newArr(1, r.Cols)
		copy(out.V, r.V[i*r.Cols:(i+1)*r.Cols])
		return arrOf(out)
	}
	if i >= r.Cols {
		return errv(ErrValue)
	}
	if r.Rows == 1 {
		return r.At(0, i)
	}
	out := c.newArr(r.Rows, 1)
	for k := 0; k < r.Rows; k++ {
		out.V[k] = r.At(k, i)
	}
	return arrOf(out)
}

// firstFound tells whether XLOOKUP's or XMATCH's search, its modes from
// argument at, ends at the first match from the top: then a whole column's tail
// is found where its first row is.
func (c *ctx) firstFound(a []Value, at int) bool {
	dir, err := numArg(a, at+1, 1)
	return err == nil && dir == 1
}

// closeUp takes out the spaces a reference in INDIRECT may have around its
// colon and after its !: "D! A6" and "D!A1 :A3" read. In a sheet's name in
// quotes they stay.
func closeUp(ref string) string {
	if !strings.Contains(ref, " ") {
		return ref
	}
	parts := strings.Split(ref, "'")
	for i := 0; i < len(parts); i += 2 {
		parts[i] = refSpaces.ReplaceAllString(parts[i], "$1$2")
	}
	return strings.Join(parts, "'")
}

var refSpaces = regexp.MustCompile(` *(:) *|(!) +`)

// TableBook resolves structured references assembled at calculation time.
type TableBook interface {
	TableRef(text, sheet string, row, col int) (string, Area, bool)
}

// indirect reads text as a reference: A1 style (Sheet!A1:B2, A:A, 1:1) or
// R1C1, a table or a defined name.
func (c *ctx) indirect(text string, a1 bool) Value {
	// Spaces may follow and not lead: INDIRECT("A6 ") reads, INDIRECT(" A6")
	// is #REF!.
	if text == "" || text[0] == ' ' {
		return errv(ErrRef)
	}
	if !a1 {
		return c.r1c1(text)
	}
	if b, ok := c.e.book.(TableBook); ok {
		if sheet, area, found := b.TableRef(strings.TrimRight(text, " "), c.sheet, c.row, c.col); found {
			return Value{Kind: Ref, Ref: &RefV{Sheet: sheet, Areas: []Area{area}}}
		}
	}
	if strings.Contains(text, "[") {
		return errv(ErrRef) // a workbook that is not open, by its name
	}
	toks, err := lex(closeUp(text))
	if err != nil || len(toks) < 2 {
		return errv(ErrRef)
	}
	p := &parser{toks: toks}
	n, err := p.expr(0)
	if err != nil || p.peek().kind != tEOF {
		return errv(ErrRef)
	}
	switch n.kind {
	case nRef, nName:
	case nBinary:
		if n.str != ":" {
			return errv(ErrRef)
		}
	default:
		return errv(ErrRef)
	}
	// The names are the workbook's: LET(x,A1:A3,INDIRECT("x")) is #REF!.
	at := *c
	at.locals, at.ones = nil, nil
	v := at.eval(n)
	if v.Kind != Ref {
		return errv(ErrRef)
	}
	return v
}

// r1c1 reads text as a reference written R1C1: R6C1, R[-1]C, a whole row or
// column (C7, R1:R2), or a name.
func (c *ctx) r1c1(text string) Value {
	text = strings.TrimRight(text, " ")
	sheet, ref := c.sheet, text
	if i := strings.LastIndexByte(text, '!'); i >= 0 {
		sheet, ref = text[:i], text[i+1:]
		if strings.HasPrefix(sheet, "'") {
			sheet = strings.ReplaceAll(strings.Trim(sheet, "'"), "''", "'")
		}
	}
	// part reads the number after R or C: none is the formula's own.
	part := func(s string, base, limit int) (n int, rest string, ok bool) {
		if strings.HasPrefix(s, "[") {
			in, rest, closed := strings.Cut(s[1:], "]")
			n, err := strconv.Atoi(in)
			return base + n, rest, closed && err == nil && base+n >= 1 && base+n <= limit
		}
		k := 0
		for k < len(s) && s[k] >= '0' && s[k] <= '9' {
			k++
		}
		if k == 0 {
			return base, s, true
		}
		n, err := strconv.Atoi(s[:k])
		return n, s[k:], err == nil && n >= 1 && n <= limit
	}
	parse := func(s string) (Area, bool) {
		a := Area{1, 1, maxRows, grid.MaxCols}
		s = strings.ToUpper(s)
		if s == "" {
			return a, false
		}
		ok := true
		if s[0] == 'R' {
			if a.R1, s, ok = part(s[1:], c.row, maxRows); !ok {
				return a, false
			}
			a.R2 = a.R1
		}
		if s != "" && s[0] == 'C' {
			if a.C1, s, ok = part(s[1:], c.col, grid.MaxCols); !ok {
				return a, false
			}
			a.C2 = a.C1
		}
		return a, s == "" && a != Area{1, 1, maxRows, grid.MaxCols}
	}
	from, to, two := strings.Cut(ref, ":")
	a, ok := parse(from)
	b := a
	if ok && two {
		b, ok = parse(to)
	}
	if !ok {
		if ref == text { // a name
			if v := c.name(&node{kind: nName, str: text}); v.Kind == Ref {
				return v
			}
		}
		return errv(ErrRef)
	}
	if !c.e.hasSheet(sheet) {
		return errv(ErrRef)
	}
	return Value{Kind: Ref, Ref: &RefV{Sheet: sheet, Areas: []Area{{min(a.R1, b.R1), min(a.C1, b.C1), max(a.R2, b.R2), max(a.C2, b.C2)}}}}
}

// offset is OFFSET, its arguments single values.
func offset(a []Value) Value {
	if a[0].Kind == Error {
		return a[0]
	}
	if a[0].Kind != Ref {
		return errv(ErrValue)
	}
	base := a[0].Ref.Areas[0]
	var n [4]float64
	for i, def := range []float64{0, 0, float64(base.Rows()), float64(base.Cols())} {
		x, err := numArg(a, i+1, def)
		if err != nil {
			return *err
		}
		n[i] = x
	}
	for _, x := range n {
		if !(math.Abs(x) < 1<<31) {
			return errv(ErrRef) // OFFSET(A2,1E+20,0)
		}
	}
	dr, dc, h, w := int(n[0]), int(n[1]), int(n[2]), int(n[3])
	if n[2] == 0 || n[3] == 0 {
		return errv(ErrRef)
	}
	if n[2] < 0 && h == 0 || n[3] < 0 && w == 0 {
		return unsupported("what OFFSET gives for a height or width between -1 and 0 is not known")
	}
	r1, c1 := base.R1+dr, base.C1+dc
	r2, c2 := r1+h-1, c1+w-1
	// A height under 1 ends the row above, and the two are taken in order:
	// OFFSET(A2,0,0,0.5,1) is A1:A2.
	if h < 0 {
		r1, r2 = r1+h+1, r1
	} else if h == 0 {
		r1, r2 = r2, r1
	}
	if w < 0 {
		c1, c2 = c1+w+1, c1
	} else if w == 0 {
		c1, c2 = c2, c1
	}
	if r1 < 1 || c1 < 1 || r2 > maxRows || c2 > grid.MaxCols {
		return errv(ErrRef)
	}
	return Value{Kind: Ref, Ref: &RefV{Sheet: a[0].Ref.Sheet, Areas: []Area{{r1, c1, r2, c2}}}}
}

// offsets is an OFFSET whose offsets are arrays, given straight to a function
// that takes references: an array of references, one for each, which the
// function then takes one by one (SUBTOTAL(9,OFFSET(A1,{0,1,2},)) gives three
// results). Anything else is OFFSET's usual result.
func (c *ctx) offsets(n *node) Value {
	s := fns["OFFSET"]
	if len(n.args) < s.min || len(n.args) > s.max {
		return errv(ErrValue)
	}
	args := make([]Value, len(n.args))
	rows, cols, several := 1, 1, false
	for i, a := range n.args {
		if args[i] = c.taken("OFFSET", a).eval(a); i > 0 {
			args[i] = c.operand(a)
		}
		if i > 0 && c.lifts(args[i]) {
			if args[i] = arrOf(c.spread(args[i])); args[i].Arr.Full != 0 {
				return c.unfollowed() // a reference for each of a million rows
			}
			rows, cols, several = max(rows, args[i].Arr.Rows), max(cols, args[i].Arr.Cols), true
		}
	}
	if !several {
		return s.f(c, args)
	}
	out := c.newArr(rows, cols)
	for k := range out.V {
		one := make([]Value, len(args))
		for i, v := range args {
			switch {
			case i > 0 && v.Kind == Array:
				v = pick(v.Arr, k/cols, k%cols)
			case i > 0 && !isMissing(v):
				v = c.scalar(v)
			}
			one[i] = v
		}
		out.V[k] = offset(one)
	}
	return arrOf(out)
}
