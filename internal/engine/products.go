package engine

import (
	"math"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Products of conditions. =SUMPRODUCT((A$2:A$9=A2)*(B$2:B$9=B2)*C$2:C$9), and SUM of the
// same in an array formula, is how sums by several conditions were written before
// SUMIFS, and still are. It makes several arrays as long as the columns for each
// formula. Where one of the conditions is that a column equals something, only the
// rows where it may need looking at: the product is 0 in all others, as long as
// nothing there is an error, or no number. That is seen from the columns, and where
// it is otherwise the formula goes the plain way.

// factors is a product as it is worked out for a row.
type factors struct {
	firstMatch bool // only the first matching position matters
	whole      bool // columns have a repeating blank tail
	c          *ctx
	rows       int
	cols       map[*node]standing // the columns in it
	ones       map[*node]Value    // and its single values
	firsts     map[*node]int      // the first row, of ROW(range)
	leads      [][]int32          // by row of the range: where the conditions that may lead can be met
	many       int                // how many numbers are multiplied, conditions left aside
}

type standing struct {
	k     *column
	first int
	sheet string // as key has it
	col   int
}

// A product of mostMultiplied numbers under tooLargeToMultiply is a number still: with more
// or larger ones, a row where a condition does not hold may be an error and not 0.
const (
	tooLargeToMultiply = 1e60
	mostMultiplied     = 5
)

// product is SUMPRODUCT or SUM of such products; ok is false where it is to be worked out
// as any other.
func (c *ctx) product(n *node) (v Value, ok bool) {
	if c.e.Plain || len(n.args) > 4 || c.stopped() || n.str == "SUM" && (!c.array || len(n.args) != 1) {
		return Value{}, false
	}
	for _, a := range n.args {
		// Told at a glance for nearly all there are.
		if a.kind != nBinary && a.kind != nUnary && a.kind != nRef && a.kind != nName {
			return Value{}, false
		}
	}
	d := c.child(true)
	f := &factors{c: d, cols: map[*node]standing{}, ones: map[*node]Value{}}
	for _, a := range n.args {
		if a.kind == nBinary && a.str != "*" || !f.reads(a, false) {
			return Value{}, false
		}
	}
	if n.str == "SUMPRODUCT" && len(n.args) == 1 {
		if v, ok := f.counted(n.args[0]); ok {
			return v, true
		}
	}
	some, ok := f.lead()
	if !ok {
		return Value{}, false
	}
	key := ""
	if len(some) > fewRows { // asked again for each row of a group
		if key = f.key(n); key != "" {
			if v, ok := c.e.kept.calls[key]; ok {
				return v, true
			}
			defer func() {
				if ok && !c.stopped() {
					f.hold(key, v)
				}
			}()
		}
	}
	c.e.tick(len(some)*len(f.cols) + 1)
	total, was, last := 0.0, 0.0, 0.0
	for _, r := range some {
		p := num(1)
		for i, a := range n.args {
			x := f.at(a, int(r))
			switch {
			case x.Kind == Error: // unknown among them
				return Value{}, false
			case n.str == "SUM" && i == 0:
				p = x
			case x.Kind != Number:
				p.Num *= 0
			default:
				p.Num *= x.Num
			}
		}
		was, last = total, p.Num
		total += p.Num
	}
	if n.str == "SUM" {
		if len(some) > 0 && int(some[len(some)-1]) == f.rows-1 {
			return num(nearZero(was, last)), true
		}
		return num(total), true
	}
	return num(flush(total)), true
}

// key names a call by what its parts read, "" where that is not all told: the columns by
// where they are, the single cells by their values.
func (f *factors) key(n *node) string {
	var b strings.Builder
	b.WriteString("by rows ")
	b.WriteString(n.str)
	b.WriteByte('0' + byte(b2f(f.c.array)))
	writeInts(&b, int(f.c.e.texts.system), len(n.args))
	var part func(n *node) bool
	part = func(n *node) bool {
		if v, ok := f.ones[n]; ok {
			b.WriteByte('1')
			return writeValue(&b, v)
		}
		if k, ok := f.cols[n]; ok {
			b.WriteByte('c')
			b.WriteString(k.sheet)
			b.WriteByte(0)
			writeInts(&b, k.col, k.first+k.k.r1, f.rows)
			return true
		}
		if first, ok := f.firsts[n]; ok {
			b.WriteByte('f')
			writeInts(&b, first)
			return true
		}
		switch n.kind {
		case nNum:
			b.WriteByte('1')
			return writeValue(&b, num(n.num))
		case nStr:
			b.WriteByte('1')
			return writeValue(&b, str(n.str))
		case nBool:
			b.WriteByte('1')
			return writeValue(&b, boolean(n.b))
		case nMissing:
			b.WriteByte('-')
			return true
		case nUnary, nBinary:
		case nCall:
			if !n.excels("IF") {
				return false
			}
		default:
			return false
		}
		b.WriteByte('(')
		b.WriteString(n.str)
		writeInts(&b, len(n.args))
		for _, a := range n.args {
			if !part(a) {
				return false
			}
		}
		return true
	}
	for _, a := range n.args {
		if !part(a) {
			return ""
		}
	}
	return b.String()
}

// hold keeps what a call came to by its key.
func (f *factors) hold(key string, v Value) {
	if unknownValue(v) || v.Kind == Ref || v.Kind == Func || v.Kind == Array && len(v.Arr.V) > 1<<12 {
		return
	}
	k := &f.c.e.kept
	for _, x := range f.cols {
		k.standsOn(blockKey{x.sheet, Area{x.first + x.k.r1, x.col, x.first + x.k.r1 + f.rows - 1, x.col}})
	}
	if k.calls == nil || len(k.calls) >= 1<<14 {
		k.calls = map[string]Value{}
	}
	k.calls[key] = v
}

// reads takes a part of a product: factors that are columns, conditions on one and single
// numbers; false for anything else. number: its value is multiplied, or negated.
func (f *factors) reads(n *node, number bool) bool {
	c := f.c
	if n.plus {
		return false
	}
	switch n.kind {
	case nNum:
		f.many++
		f.ones[n] = num(n.num)
		return math.Abs(n.num) < tooLargeToMultiply && f.many <= mostMultiplied
	case nUnary:
		return f.reads(n.args[0], true)
	case nRef, nName:
		k, one, ok := f.ref(n)
		if f.many++; !ok || one || f.many > mostMultiplied {
			return false
		}
		texts, wrong, large := k.k.unlikeNumbers()
		a, b := k.first, k.first+f.rows-1
		return len(within(wrong, a, b)) == 0 && len(within(large, a, b)) == 0 && (!number || len(within(texts, a, b)) == 0)
	case nBinary:
		if n.str == "*" {
			return f.reads(n.args[0], true) && f.reads(n.args[1], true)
		}
	default:
		return false
	}
	switch n.str {
	case "=", "<>", "<", ">", "<=", ">=":
	default:
		return false
	}
	x, y := n.args[0], n.args[1]
	if f.single(x) {
		x, y = y, x
	}
	if !f.single(y) || x.kind != nRef && x.kind != nName {
		return false
	}
	k, one, ok := f.ref(x)
	if !ok || one {
		return false
	}
	v := f.ones[y]
	texts, wrong, _ := k.k.unlikeNumbers()
	a, b := k.first, k.first+f.rows-1
	if v.Kind == Error || len(within(wrong, a, b)) > 0 {
		return false
	}
	if v.Kind == Text || v.Kind == Empty {
		if n.str != "=" && n.str != "<>" && len(within(texts, a, b)) > 0 {
			return false // their order may not be known
		}
		texts := k.k.orderedRows(c.e)
		if len(k.k.strange) > 0 || strangeText(v.Str) {
			return false
		}
		// "ae" beside "æ": whether they are equal is not known, whatever else is asked of
		// their rows.
		_, maybe := textKeys(v.Str)
		if i, ok := texts.at[maybe]; ok && (k.k.alike[i].mixed || k.k.alike[i].folded != foldCase(v.Str)) {
			return false
		}
	}
	if n.str == "=" && k.k.ready() {
		rows := within(k.k.equals(c.e, v), a, b)
		if k.first > 0 {
			moved := make([]int32, len(rows))
			for i, r := range rows {
				moved[i] = r - int32(k.first)
			}
			rows = moved
		}
		f.leads = append(f.leads, rows)
	}
	return true
}

// single takes a constant or a reference to one cell.
func (f *factors) single(n *node) bool {
	if n.plus {
		return false
	}
	switch n.kind {
	case nNum:
		f.ones[n] = num(n.num)
	case nStr:
		f.ones[n] = str(n.str)
	case nBool:
		f.ones[n] = boolean(n.b)
	case nRef:
		if n.area.R1 != n.area.R2 || n.area.C1 != n.area.C2 || isExternal(n.sheet) || n.sheet != "" && !f.c.e.hasSheet(n.sheet) {
			return false
		}
		sheet := n.sheet
		if sheet == "" {
			sheet = f.c.sheet
		}
		f.ones[n] = f.c.e.cellValue(sheet, n.area.R1, n.area.C1)
	default:
		return false
	}
	return true
}

// ref finds the column a reference reads, or a name for one.
func (f *factors) ref(n *node) (at standing, one, ok bool) {
	c := f.c
	sheet, area := n.sheet, n.area
	if n.kind == nName {
		if _, local := c.locals[strings.ToUpper(n.str)]; local {
			return standing{}, false, false
		}
		if sheet == "" {
			sheet = c.sheet
		}
		text, known := c.e.book.Name(n.str, sheet)
		if !known {
			return standing{}, false, false
		}
		p, err := c.e.parse(text)
		if err != nil || p.kind != nRef || p.sheet == "" || p.plus {
			return standing{}, false, false
		}
		sheet, area = p.sheet, p.area
	}
	if sheet == "" {
		sheet = c.sheet
	}
	if area.C1 != area.C2 || area.Rows() < keptFrom || area.C2 > grid.MaxCols || isExternal(sheet) || !c.e.hasSheet(sheet) {
		return standing{}, area.R1 == area.R2, false
	}
	// In a forward exact MATCH over whole columns the first blank
	// after the data represents the entire tail. All remaining rows
	// produce the same product. Never align this with a bounded range
	// that happens to end there, or use it for a last match or a sum.
	whole := area.R2 == maxRows
	if f.rows != 0 && whole != f.whole {
		return standing{}, false, false
	}
	if whole {
		if !f.firstMatch || area.R1 != 1 || n.kind != nRef {
			return standing{}, false, false
		}
		area.R2 = min(maxRows, c.lastRow(sheet)+1)
		f.whole = true
	}
	if f.rows == 0 {
		f.rows = area.Rows()
	}
	if area.Rows() != f.rows {
		return standing{}, false, false
	}
	k := c.e.column(sheet, area.C1, area.R1, area.R2, true)
	if k == nil || k.oddIn(area.R1, area.R2) > 0 {
		return standing{}, false, false
	}
	at = standing{k, area.R1 - k.r1, c.e.lower(sheet), area.C1}
	f.cols[n] = at
	return at, false, true
}

// at works a part out for a row, as the operators do.
func (f *factors) at(n *node, row int) Value {
	if v, ok := f.ones[n]; ok {
		return v
	}
	if k, ok := f.cols[n]; ok {
		return k.k.v[k.first+row]
	}
	if first, ok := f.firsts[n]; ok {
		return num(float64(first + row))
	}
	if n.kind == nUnary {
		x, err := toNumber(f.at(n.args[0], row))
		if err != nil {
			return *err
		}
		return num(-x)
	}
	return f.c.binop(n.str, f.at(n.args[0], row), f.at(n.args[1], row))
}

// counted is SUMPRODUCT(--(B$2:B$9>B2)): how many numbers of a column stand above one.
func (f *factors) counted(n *node) (Value, bool) {
	for n.kind == nUnary && n.args[0].kind == nUnary {
		n = n.args[0].args[0]
	}
	if n.kind == nBinary && n.str == "*" && n.args[1].kind == nNum && n.args[1].num == 1 {
		n = n.args[0]
	}
	if n.kind != nBinary || n.str != "<" && n.str != ">" && n.str != "<=" && n.str != ">=" {
		return Value{}, false
	}
	x, y, op := n.args[0], n.args[1], n.str
	if _, ok := f.ones[x]; ok {
		x, y = y, x
		op = map[string]string{"<": ">", ">": "<", "<=": ">=", ">=": "<="}[op]
	}
	k, ok := f.cols[x]
	v, one := f.ones[y]
	if !ok || !one || v.Kind != Number {
		return Value{}, false
	}
	a := Area{k.first + k.k.r1, 1, k.first + k.k.r1 + f.rows - 1, 1}
	blank, bools, _ := k.k.otherRows()
	texts, _, _ := k.k.unlikeNumbers()
	from, to := k.first, k.first+f.rows-1
	if len(within(blank, from, to))+len(within(bools, from, to))+len(within(texts, from, to)) > 0 {
		return Value{}, false // which are more than any number, or 0
	}
	key := blockKey{"", a}
	xs := k.k.ranked[key]
	if xs == nil {
		xs = make([]float64, 0, f.rows)
		for _, v := range k.k.v[from : to+1] {
			xs = append(xs, v.Num)
		}
		f.c.e.tick(f.rows)
		sort.Float64s(xs)
		if k.k.ranked == nil || len(k.k.ranked) >= 16 {
			k.k.ranked = map[blockKey][]float64{}
		}
		k.k.ranked[key] = xs
	}
	// Two numbers alike to 15 digits are equal, though their bits differ: those near are
	// compared as the operator does.
	lo := sort.SearchFloat64s(xs, v.Num-math.Abs(v.Num)*1e-13)
	hi := lo + sort.Search(len(xs)-lo, func(i int) bool { return xs[lo+i] > v.Num+math.Abs(v.Num)*1e-13 })
	if hi-lo > 4096 {
		return Value{}, false
	}
	count := lo
	if op[0] == '>' {
		count = len(xs) - hi
	}
	for _, x := range xs[lo:hi] {
		if r := f.c.binop(op, num(x), v); r.Kind != Bool {
			return Value{}, false
		} else if r.Bool {
			count++
		}
	}
	return num(float64(count)), true
}

// unlikeNumbers are the rows of a column that hold a text, an error, and a number so large
// that a product may be none.
func (k *column) unlikeNumbers() (texts, wrong, large []int32) {
	x := &k.unlike
	for ; x.upto < len(k.v); x.upto++ {
		switch v := &k.v[x.upto]; {
		case v.Kind == Text:
			x.texts = append(x.texts, int32(x.upto))
		case v.Kind == Error:
			x.wrong = append(x.wrong, int32(x.upto))
		case v.Kind == Number && !(math.Abs(v.Num) < tooLargeToMultiply):
			x.large = append(x.large, int32(x.upto))
		}
	}
	return x.texts, x.wrong, x.large
}

// equals are the rows that = may find equal to a value: a blank equals 0, "" and FALSE.
func (k *column) equals(e *Engine, x Value) []int32 {
	blank, bools, _ := k.otherRows()
	switch x.Kind {
	case Number:
		rows := k.nearRows(e).of(nearKey(x.Num))
		if x.Num == 0 {
			rows = merged(rows, blank)
		}
		return rows
	case Text:
		_, maybe := textKeys(x.Str)
		rows := k.orderedRows(e).of(maybe)
		if maybe == "" {
			rows = merged(rows, blank)
		}
		return rows
	case Bool:
		return merged(bools, blank)
	}
	return merged(blank, bools, k.nearRows(e).of(0), k.orderedRows(e).of(""))
}
