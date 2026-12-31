package engine

import (
	"math"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// total is what a conditional aggregate has gone through: the cells of rows 0 to upto-1
// of its ranges that meet its criteria. Criteria asked again over the same cells have it
// at once, and over ranges that start alike and grow (=COUNTIF($A$2:A9,A9)) it goes on
// from there. It adds up in the order of the rows, as sum does.
type total struct {
	upto      int
	count     int // cells that meet them
	n         int // numbers among those added up
	was, last float64
	low, high float64
	err       *Value // the first there was: nothing after it was looked at
	lang      languageDoubt
	unordered [2]string
}

func (t *total) add(x float64) {
	if t.n == 0 {
		t.was, t.last, t.low, t.high = 0, x, x, x
	} else {
		t.was, t.last = t.was+t.last, x
		if x < t.low {
			t.low = x
		}
		if x > t.high {
			t.high = x
		}
	}
	t.n++
}

// sum is sum of all that was added.
func (t *total) sum() float64 {
	switch t.n {
	case 0:
		return 0
	case 1:
		return nearZero(0, t.last)
	}
	return nearZero(t.was, t.last)
}

// condition is a range of a conditional aggregate and what its cells are to meet.
type condition struct {
	sheet string
	Area          // as the formula gives it
	k     *column // the kept column it is, nil where cells are read one by one
	at    int     // the row of k that is the range's first
	block []*column
	criterion
}

// value is the cell in row i and column j of the range.
func (q *condition) value(c *ctx, i, j int) Value {
	if q.block != nil {
		k := q.block[j]
		v := k.v[q.R1+i-k.r1]
		if unknownValue(v) {
			c.fail(v)
		}
		return v
	}
	return c.cell(q.sheet, q.R1+i, q.C1+j)
}

// keep looks for the columns of the range's first rows and cols.
func (q *condition) keep(c *ctx, rows, cols int) {
	if q.C1+cols-1 > grid.MaxCols || q.R1+rows-1 > maxRows {
		return
	}
	q.block = c.e.columnsOf(q.sheet, Area{q.R1, q.C1, q.R1 + rows - 1, q.C1 + cols - 1}, false)
	if len(q.block) == 1 {
		q.k = q.block[0]
		q.at = q.R1 - q.k.r1
	}
}

// pure tells whether no cell of rows a to b (of the range) that the criterion is asked
// about leaves a mark: is unknown, or makes the result hang on a language or a system.
func (q *condition) pure(c *ctx, a, b int) bool {
	if q.k == nil || q.k.oddIn(q.R1+a, q.R1+b) > 0 {
		return false
	}
	switch q.kind {
	case Empty, Bool, Error:
		return true
	case Text:
		return q.op == "=" || q.op == "<>"
	}
	if q.op != "=" && q.op != "<>" {
		return true // it reads no text as a number
	}
	if q.why != "" || !q.read.certain {
		return false
	}
	// A text beside it that is a number in some languages.
	return len(q.k.readRows(c.e).rows) == 0 && len(q.k.read.any) == 0 && len(q.k.read.met) == 0
}

// mayMeet are the rows a to b of the range that may meet the criterion, all of them, and
// those whose value is unknown; ok is false where nothing finds them but going through.
func (q *condition) mayMeet(c *ctx, a, b int) (rows []int32, ok bool) {
	k := q.k
	if k == nil || q.op != "=" {
		return nil, false
	}
	e := c.e
	switch q.kind {
	case Text:
		if q.wild {
			rows = k.like(e, q.text, q.pattern)
		} else {
			rows = k.foldedRows(e).of(q.text)
		}
	case Empty:
		rows, _, _ = k.otherRows()
	case Bool:
		_, rows, _ = k.otherRows()
	case Error:
		_, _, rows = k.otherRows()
	case Number:
		if q.read.any {
			return nil, false
		}
		var lists [][]int32
		if q.why == "" {
			lists = append(lists, k.nearRows(e).of(nearKey(q.num)))
		}
		texts := k.readRows(e)
		if len(texts.rows) > 0 || len(k.read.any) > 0 || len(k.read.met) > 0 {
			lists = append(lists, k.read.any)
		}
		days := func(day uint32, serial bool) { // serial: the criterion's day is that of a number
			if len(texts.rows) > 0 {
				lists = append(lists, texts.of(readKey{2, uint64(day)}))
			}
			if !serial {
				lists = append(lists, texts.of(readKey{3, uint64(day)}), k.serialRows(e).of(day))
			}
		}
		if len(texts.rows) > 0 || !q.read.certain {
			q.read.keysOf(q.d1904, func(key readKey) {
				if key.kind < 2 {
					lists = append(lists, texts.of(key))
					if !q.read.certain {
						lists = append(lists, k.nearRows(e).of(key.of))
					}
					return
				}
				m, d, serial := int(key.of)/32, int(key.of)%32, key.kind == 3
				if m > 0 {
					days(dayKey(m, d), serial)
					days(dayKey(0, d), serial)
					return
				}
				for m := range 13 {
					days(dayKey(m, d), serial)
				}
			})
		}
		for i := range lists {
			lists[i] = within(lists[i], q.at+a, q.at+b)
		}
		rows = merged(lists...)
	default:
		return nil, false
	}
	rows = within(rows, q.at+a, q.at+b)
	if q.k.oddIn(q.R1+a, q.R1+b) > 0 {
		rows = merged(rows, within(k.odd, q.at+a, q.at+b))
	}
	return rows, true
}

// metIn tells whether a text of rows a to b hangs on the language (see matchText).
func (q *condition) metIn(c *ctx, a, b int) bool {
	if q.kind != Number || q.op != "=" && q.op != "<>" || q.k == nil {
		return false
	}
	q.k.readRows(c.e)
	return len(within(q.k.read.met, q.at+a, q.at+b)) > 0
}

// totalKey names what a total is of, but for how far down it goes; "" where it is not kept.
func (c *ctx) totalKey(target *condition, cs []condition, given []Value, cols int) string {
	var b strings.Builder
	if target != nil {
		b.WriteString(c.e.lower(target.sheet))
		b.WriteByte(0)
		writeInts(&b, target.R1, target.C1)
	}
	writeInts(&b, cols, int(c.e.texts.system))
	for i := range cs {
		q := &cs[i]
		b.WriteString(c.e.lower(q.sheet))
		b.WriteByte(0)
		writeInts(&b, q.R1, q.C1)
		if !writeValue(&b, given[i]) {
			return ""
		}
	}
	return b.String()
}

func writeInts(b *strings.Builder, ns ...int) {
	var buf [20]byte
	for _, n := range ns {
		b.Write(strconv.AppendInt(buf[:0], int64(n), 36))
		b.WriteByte(' ')
	}
}

// writeValue writes one value so that no other is written alike; false for one that is
// not a single value.
func writeValue(b *strings.Builder, v Value) bool {
	switch v.Kind {
	case Empty, Text, Error:
		if v.ofNumber {
			b.WriteByte('w')
		}
		b.WriteByte('0' + byte(v.Kind))
		writeInts(b, len(v.Str))
		b.WriteString(v.Str)
	case Number:
		b.WriteByte('n')
		b.WriteString(strconv.FormatUint(math.Float64bits(v.Num), 36))
		b.WriteByte(' ')
	case Bool:
		b.WriteByte('b')
		b.WriteString(strconv.FormatBool(v.Bool))
	default:
		return false
	}
	return true
}

// totalled goes through rows 0 to rows-1 of the ranges, cols wide, and gives what meets
// the criteria, given as the values they were read from.
func (c *ctx) totalled(target *condition, cs []condition, given []Value, rows, cols int) *total {
	quick := !c.e.Plain && rows >= keptFrom
	t, key := &total{}, ""
	if quick {
		key = c.totalKey(target, cs, given, cols)
		if had := c.e.kept.totals[key]; key != "" && had != nil && had.upto <= rows {
			if t = had; t.upto == rows || t.err != nil {
				return t
			}
			next := *had // it may meet what cannot be kept
			t = &next
		}
	}
	for i := range cs {
		cs[i].lang, cs[i].unordered, cs[i].e = &t.lang, &t.unordered, c.e
	}
	was := c.stopped()
	seen := c.through(t, target, cs, rows, cols, quick)
	t.upto = rows
	if key != "" && !was && !c.stopped() && seen > 8 {
		if c.e.kept.totals == nil || len(c.e.kept.totals) >= 1<<17 {
			c.e.kept.totals = map[string]*total{}
		}
		c.e.kept.totals[key] = t
		for i := range cs {
			c.e.kept.standsOn(blockKey{c.e.lower(cs[i].sheet), Area{cs[i].R1, cs[i].C1, maxRows, cs[i].C1 + cols - 1}})
		}
		if target != nil {
			c.e.kept.standsOn(blockKey{c.e.lower(target.sheet), Area{target.R1, target.C1, maxRows, target.C1 + cols - 1}})
		}
	}
	return t
}

// through goes through rows t.upto to rows-1, and tells how many cells it looked at.
func (c *ctx) through(t *total, target *condition, cs []condition, rows, cols int, quick bool) (seen int) {
	one := func(i, j int) (on bool) {
		for k := range cs {
			if !cs[k].match(cs[k].value(c, i, j)) {
				return true
			}
		}
		t.count++
		if target == nil {
			return true
		}
		if target.R1+i > maxRows || target.C1+j > grid.MaxCols {
			return true // stretched past the sheet's edge
		}
		switch v := target.value(c, i, j); v.Kind {
		case Error:
			t.err = &v
			return false
		case Number:
			t.add(v.Num)
		}
		return true
	}
	from := t.upto
	if quick {
		if n, ok := c.sparseTotal(t, target, cs, rows, cols, one); ok {
			return n
		}
		for i := range cs {
			cs[i].keep(c, rows, cols)
		}
		if target != nil {
			target.keep(c, rows, cols)
		}
	}
	if quick && cols == 1 && from < rows {
		if n, ok := c.countedIn(target, cs, from, rows); ok {
			t.count += n
			return rows
		}
		// The criterion that leaves the fewest rows leads, where those before it, which
		// would be asked first, have nothing to say of the rows passed over.
		var lead *condition
		var some []int32
		for k := range cs {
			q := &cs[k]
			if q.k != nil && q.k.ready() {
				if r, ok := q.mayMeet(c, from, rows-1); ok && (lead == nil || len(r) < len(some)) && (k == 0 || !q.metIn(c, from, rows-1)) {
					lead, some = q, r
				}
			}
			if !q.pure(c, from, rows-1) {
				break
			}
		}
		if lead != nil {
			c.e.tick(len(some))
			for n, r := range some {
				if !one(int(r)-lead.at, 0) {
					if lead == &cs[0] && lead.metIn(c, from, int(r)-lead.at) {
						t.lang.met = true
					}
					return n + 1
				}
			}
			if lead == &cs[0] && lead.metIn(c, from, rows-1) {
				t.lang.met = true
			}
			return len(some)
		}
		if n, ok := c.counted1(target, cs, from, rows); ok {
			t.count += n
			return rows
		}
	}
	for i := from; i < rows; i++ {
		c.e.tick(cols)
		for j := 0; j < cols; j++ {
			if !one(i, j) {
				return (i-from)*cols + j + 1
			}
		}
	}
	return (rows - from) * cols
}

// Try the first range's present cells before building dense columns.
// Where its blanks do not match, nothing else would be read there. Where
// they do, we can count the gaps, but cannot skip a different range that
// could hold a value or an error.
func (c *ctx) sparseTotal(t *total, target *condition, cs []condition, rows, cols int, one func(int, int) bool) (int, bool) {
	q := &cs[0]
	b, ok := c.e.book.(PresentBook)
	if !ok || isExternal(q.sheet) || cols == 0 {
		return 0, false
	}
	blank := q.match(Value{})
	if blank && (len(cs) > 1 || target != nil && (target.sheet != q.sheet || target.R1 != q.R1 || target.C1 != q.C1)) {
		return 0, false
	}
	a := Area{q.R1 + t.upto, q.C1, q.R1 + rows - 1, q.C1 + cols - 1}
	seen := 0
	if !c.e.present(b, q.sheet, a, func(r, col int) bool {
		seen++
		c.e.tick(1)
		return one(r-q.R1, col-q.C1)
	}) {
		return 0, false
	}
	if blank && target == nil {
		t.count += a.Rows()*a.Cols() - seen
	}
	return seen, true
}

// countedIn counts the numbers over one and under another, of one column, in the rows
// where another equals something: COUNTIFS(A$2:A$9,A2,B$2:B$9,">"&B2), a rank within a
// group, and COUNTIFS(B$2:B$9,">="&B2,B$2:B$9,"<"&B2+7). The numbers of each group are kept
// sorted once they are asked for again.
func (c *ctx) countedIn(target *condition, cs []condition, from, rows int) (n int, ok bool) {
	if target != nil || from != 0 || len(cs) < 2 || len(cs) > 3 {
		return 0, false
	}
	var group, of *condition
	for i := range cs {
		q := &cs[i]
		switch {
		case q.k == nil:
			return 0, false
		case q.op == "=" && group == nil && (q.kind == Text && !q.wild || q.kind == Number):
			group = q
		case q.kind != Number || q.op == "=" || q.op == "<>" || of != nil && (q.k != of.k || q.at != of.at):
			return 0, false
		default:
			of = q
		}
	}
	if of == nil || of.k.asked <= 2 && !of.k.ready() {
		return 0, false
	}
	for i := range cs {
		if !cs[i].pure(c, 0, rows-1) || cs[i].metIn(c, 0, rows-1) {
			return 0, false
		}
	}
	var xs []float64
	if group == nil {
		if of.at != 0 || rows != len(of.k.v) {
			return 0, false
		}
		xs, _ = of.k.numbersInOrder(c.e)
	} else {
		some, found := group.mayMeet(c, 0, rows-1)
		if !found || len(some) < 4*fewRows {
			return 0, false // as quick one by one
		}
		var b strings.Builder
		b.WriteString("in ")
		for _, q := range []*condition{group, of} {
			b.WriteString(c.e.lower(q.sheet))
			b.WriteByte(0)
			writeInts(&b, q.R1, q.C1)
		}
		writeInts(&b, rows, int(group.kind), int(c.e.texts.system))
		if group.kind == Number {
			writeValue(&b, num(group.num))
		} else {
			b.WriteString(group.text)
		}
		key := b.String()
		kept, again := c.e.kept.sorted[key]
		if kept == nil {
			if again {
				kept = &sortedNumbers{}
				c.e.tick(len(some) * 2)
				for _, r := range some {
					i := int(r) - group.at
					if v := of.k.v[of.at+i]; v.Kind == Number && group.match(group.k.v[r]) {
						kept.xs = append(kept.xs, v.Num)
					}
				}
				sort.Float64s(kept.xs)
			}
			for _, q := range []*condition{group, of} {
				c.e.kept.standsOn(blockKey{c.e.lower(q.sheet), Area{q.R1, q.C1, maxRows, q.C1}})
			}
			if c.e.kept.sorted == nil || len(c.e.kept.sorted) >= 1<<14 {
				c.e.kept.sorted = map[string]*sortedNumbers{}
			}
			if c.e.kept.sorted[key] = kept; kept == nil {
				return 0, false // the first time: a range that grows is never asked for again
			}
		}
		xs = kept.xs
	}
	lo, hi := 0, len(xs)
	for i := range cs {
		q := &cs[i]
		if q == group {
			continue
		}
		below, upto := around(xs, q.num)
		switch q.op {
		case "<":
			hi = min(hi, below)
		case "<=":
			hi = min(hi, upto)
		case ">":
			lo = max(lo, upto)
		default:
			lo = max(lo, below)
		}
	}
	return max(hi-lo, 0), true
}

// around tells how many of some numbers in order are below x, and how many below or equal.
func around(xs []float64, x float64) (below, upto int) {
	below = sort.Search(len(xs), func(i int) bool { return cmpFloat(xs[i], x) >= 0 })
	return below, below + sort.Search(len(xs)-below, func(i int) bool { return cmpFloat(xs[below+i], x) > 0 })
}

// counted1 counts numbers or texts over or under one, in the whole of a kept column.
func (c *ctx) counted1(target *condition, cs []condition, from, rows int) (n int, ok bool) {
	q := &cs[0]
	if target != nil || len(cs) != 1 || from != 0 || q.k == nil || q.at != 0 || rows != len(q.k.v) ||
		q.op == "=" || q.op == "<>" || q.k.asked <= 2 || len(q.k.odd) != 0 {
		return 0, false
	}
	var below, upto, size int
	switch q.kind {
	case Number:
		xs, _ := q.k.numbersInOrder(c.e)
		below, upto = around(xs, q.num)
		size = len(xs)
	case Text:
		return q.countWords(c.e)
	default:
		return 0, false
	}
	switch q.op {
	case "<":
		return below, true
	case "<=":
		return upto, true
	case ">":
		return size - upto, true
	}
	return size - below, true
}

// countWords searches the same side of a tie in each order. On the
// first pass compareText gives the Mac order, marking any disagreement
// so evalCell can try the whole formula once in each order.
func (q *condition) countWords(e *Engine) (int, bool) {
	if !e.texts.sortableWord(q.text) {
		return 0, false
	}
	w := q.k.wordsInOrder(e)
	if w == nil {
		return 0, false
	}
	cut := func(rows []int32, system textSystem) int {
		o := e.texts
		o.system = system
		return sort.Search(len(rows), func(i int) bool {
			e.tick(1)
			r, _ := o.compareText(q.k.v[rows[i]].Str, q.text)
			return r > 0 || r == 0 && (q.op == "<" || q.op == ">=")
		})
	}
	last := int32(-1)
	var n int
	if system := e.texts.system; system != bothSystems {
		n = cut(w.orders[system].other, system)
	} else {
		n = cut(w.orders[macSystem].mac, macSystem)
		for system := windowsSystem; system < systemCount; system++ {
			p := &w.orders[system]
			last = max(last, p.disagreement(e, len(q.k.v), n, cut(p.other, system)))
		}
	}
	if q.op == ">" || q.op == ">=" {
		n = len(w.orders[macSystem].mac) - n
	}
	for _, r := range w.other {
		e.tick(1)
		match, sure := q.orderedText(q.k.v[r].Str)
		if match {
			n++
		}
		if sure != certain {
			last = max(last, r)
		}
	}
	if last >= 0 {
		*q.unordered = [2]string{q.k.v[last].Str, q.text}
	}
	return n, true
}
