package engine

import (
	"math"
	stdslices "slices"
	"sort"
	"strings"
	"unicode/utf8"
)

// finder finds values of a column. Each part is made when it is first asked for, and goes
// on where it stopped when the column has grown. What it finds are candidates: rows
// that may be equal, all of them, in order. Whether they are is asked of the code that
// the plain way goes by, row by row, so an index can be too generous and never wrong.
// Rows are counted from the column's first, which is 0.
type finder struct {
	asked int // how often something was looked for by going through the values

	folded  rowsBy[string] // texts, by foldCase
	ordered rowsBy[string] // texts, by what they share when compareText may find them equal
	alike   []alike        // of each key of ordered, whether its texts are one
	strange []int32        // texts that compareText may not tell from ones quite unlike them
	exact   rowsBy[uint64] // numbers, to the last bit
	near    rowsBy[uint64] // numbers, by 15 digits: cmpFloat
	serials rowsBy[uint32] // numbers, by the day they are as dates (see dayKey)
	read    struct {       // texts that some language reads as a number or date
		by       rowsBy[readKey]
		any, met []int32 // those not taken apart; those whose reading hangs on the language
	}
	others struct { // blanks and "", TRUE and FALSE, errors
		upto                int
		blank, bools, wrong []int32
	}
	numbers struct { // sorted, with their rows
		upto int
		x    []float64
		row  []int32
	}
	words  wordIndex
	unlike struct { // see unlikeNumbers
		upto                int
		texts, wrong, large []int32
	}
	plain struct { // see plainSum
		upto  int
		x     []float64
		n     []int32 // how many numbers there are up to each row
		first int     // the first row of an error, -1 for none
	}
	wilds map[string]wildRows
	names []string // the keys of folded, sorted, for patterns
}

// alike is the text of some rows, folded, and whether there is another among them.
type alike struct {
	folded string
	mixed  bool
}

type wildRows struct {
	upto int
	rows []int32
}

// rowsBy are rows by a key, those of each in order.
type rowsBy[K comparable] struct {
	upto int
	at   map[K]int32
	rows [][]int32
}

func (x *rowsBy[K]) add(k K, row int) {
	if x.at == nil {
		x.at = map[K]int32{}
	}
	i, ok := x.at[k]
	if !ok {
		i = int32(len(x.rows))
		x.at[k] = i
		x.rows = append(x.rows, nil)
	}
	if g := x.rows[i]; len(g) == 0 || g[len(g)-1] != int32(row) {
		x.rows[i] = append(g, int32(row))
	}
}

func (x *rowsBy[K]) of(k K) []int32 {
	if i, ok := x.at[k]; ok {
		return x.rows[i]
	}
	return nil
}

// ready tells whether the column was gone through often enough for an index to pay.
func (k *column) ready() bool {
	k.asked++
	return k.asked > 2
}

func exactKey(x float64) uint64 {
	if x == 0 {
		return 0 // -0 too
	}
	return math.Float64bits(x)
}

// nearKey is one for numbers that cmpFloat finds equal.
func nearKey(x float64) uint64 {
	if x == math.Trunc(x) && math.Abs(x) < 1e15 {
		return exactKey(x)
	}
	return exactKey(roundSig(x, 15))
}

// readKey is a number a text may be read as, by the mark it is read with, or a day.
type readKey struct {
	kind uint8 // 0 and 1: a number with that mark; 2: the day of a date; 3: the day a number is as a serial
	of   uint64
}

func dayKey(m, d int) uint32 { return uint32(m*32 + d) }

// keysOf are the keys of a reading. Two readings that meet share one, but that the day of a
// date meets a serial's too; two serials meet as numbers, or not at all. Where the month is
// not known (0) that is asked by who looks.
func (r *textRead) keysOf(d1904 bool, fn func(readKey)) {
	for i, list := range r.nums {
		for _, n := range list {
			fn(readKey{uint8(i), nearKey(n)})
			if _, m, d, ok := serialDay(n, d1904); ok {
				fn(readKey{3, uint64(dayKey(m, d))})
			}
		}
	}
	for _, list := range r.dates {
		for _, x := range list {
			fn(readKey{2, uint64(dayKey(x.m, x.d))})
		}
	}
}

func (k *column) foldedRows(e *Engine) *rowsBy[string] {
	x := &k.folded
	for ; x.upto < len(k.v); x.upto++ {
		if v := &k.v[x.upto]; v.Kind == Text {
			e.tick(1)
			x.add(foldCase(v.Str), x.upto)
		}
	}
	return x
}

func (k *column) orderedRows(e *Engine) *rowsBy[string] {
	x := &k.ordered
	for ; x.upto < len(k.v); x.upto++ {
		if v := &k.v[x.upto]; v.Kind == Text {
			e.tick(1)
			_, maybe := textKeys(v.Str)
			x.add(maybe, x.upto)
			if i, folded := int(x.at[maybe]), foldCase(v.Str); i == len(k.alike) {
				k.alike = append(k.alike, alike{folded: folded})
			} else if k.alike[i].folded != folded {
				k.alike[i].mixed = true
			}
			if strangeText(v.Str) {
				k.strange = append(k.strange, int32(x.upto))
			}
		}
	}
	return x
}

func (k *column) exactRows(e *Engine) *rowsBy[uint64] {
	x := &k.exact
	for ; x.upto < len(k.v); x.upto++ {
		if v := &k.v[x.upto]; v.Kind == Number {
			e.tick(1)
			x.add(exactKey(v.Num), x.upto)
		}
	}
	return x
}

func (k *column) nearRows(e *Engine) *rowsBy[uint64] {
	x := &k.near
	for ; x.upto < len(k.v); x.upto++ {
		if v := &k.v[x.upto]; v.Kind == Number {
			e.tick(1)
			x.add(nearKey(v.Num), x.upto)
		}
	}
	return x
}

func (k *column) serialRows(e *Engine) *rowsBy[uint32] {
	x := &k.serials
	for ; x.upto < len(k.v); x.upto++ {
		if v := &k.v[x.upto]; v.Kind == Number {
			e.tick(1)
			if _, m, d, ok := serialDay(v.Num, e.Date1904); ok {
				x.add(dayKey(m, d), x.upto)
			}
		}
	}
	return x
}

func (k *column) readRows(e *Engine) *rowsBy[readKey] {
	x := &k.read.by
	for ; x.upto < len(k.v); x.upto++ {
		v := &k.v[x.upto]
		if v.Kind != Text {
			continue
		}
		e.tick(4)
		r := e.readText(v.Str)
		if r == noRead {
			continue
		}
		if r.dependent {
			k.read.met = append(k.read.met, int32(x.upto))
		}
		if r.any {
			k.read.any = append(k.read.any, int32(x.upto))
		}
		r.keysOf(e.Date1904, func(key readKey) { x.add(key, x.upto) })
	}
	return x
}

func (k *column) otherRows() (blank, bools, wrong []int32) {
	x := &k.others
	for ; x.upto < len(k.v); x.upto++ {
		switch v := &k.v[x.upto]; {
		case v.Kind == Empty, v.Kind == Text && v.Str == "":
			x.blank = append(x.blank, int32(x.upto))
		case v.Kind == Bool:
			x.bools = append(x.bools, int32(x.upto))
		case v.Kind == Error:
			x.wrong = append(x.wrong, int32(x.upto))
		}
	}
	return x.blank, x.bools, x.wrong
}

// A word can go into the indexes if each system gives it a definite
// order among the others, and they agree on ties. See orderElements:
// an accent on a hyphen, for instance, is lost on Windows alone.
func (o *textOrder) sortableWord(s string) bool {
	for i := 0; i < len(s); i++ {
		if s[i] >= utf8.RuneSelf {
			for _, a := range o.split(s) {
				if a.variant || a.r == 'þ' || a.class <= classControl || a.class == classOther {
					return false
				}
				if a.class == classSymbol && (!strings.ContainsRune(macSymbols, a.r) || !a.dash && !strings.ContainsRune(winSymbols, a.r)) {
					return false
				}
				if a.accents != "" && (a.dash || utf8.RuneCountInString(a.accents) != 1 ||
					!strings.Contains(macAccents, a.accents) || !strings.Contains(winAccents, a.accents)) {
					return false
				}
			}
			return true
		}
		if macWeight[s[i]] == 0 {
			return false
		}
	}
	return true
}

type wordIndex struct {
	upto   int
	orders *[systemCount]wordPair // each compared with the recorded Mac order
	other  []int32                // texts to ask one by one
}

type wordPair struct {
	mac, other         []int32 // rows, once per occurrence
	apart              bool
	macOnly, otherOnly wordCuts
}

// Wait for the same length twice: sorting each new prefix of a growing
// range costs more than reading it.
func (k *column) wordsInOrder(e *Engine) *wordIndex {
	w := &k.words
	if w.upto != len(k.v) {
		*w = wordIndex{upto: len(k.v)}
		return nil
	}
	if w.orders != nil {
		return w
	}
	mac := make([]int32, 0)
	var other []int32
	for i, v := range k.v {
		e.tick(1)
		if v.Kind == Text {
			if e.texts.sortableWord(v.Str) {
				mac = append(mac, int32(i))
			} else {
				other = append(other, int32(i))
			}
		}
	}
	o := e.texts
	compare := func(a, b int32) int {
		e.tick(1)
		if r, _ := o.compareText(k.v[a].Str, k.v[b].Str); r != 0 {
			return r
		}
		return int(a - b)
	}
	o.system = macSystem
	stdslices.SortFunc(mac, compare)
	var orders [systemCount]wordPair
	for system := macSystem; system < systemCount; system++ {
		o.system = system
		p := &orders[system]
		p.mac, p.other = mac, mac
		if system != macSystem && !stdslices.IsSortedFunc(mac, compare) {
			p.other = stdslices.Clone(mac)
			stdslices.SortFunc(p.other, compare)
			p.apart = true
		}
	}
	w.orders, w.other = &orders, other
	return w
}

// When the two prefixes differ, the plain reading reports the LAST row
// in just one of them. Even prefixes of equal length can differ. To find
// that row without rereading the column, index a prefix of one order by
// positions in the other. Only needed when the orders actually differ.
//
// Each Fenwick tree block keeps, going up the sheet from the bottom,
// only new highs of the other position. The first to reach the other
// cut is thus the last row of this block outside the other prefix.
type wordCuts [][]int32

func (cuts wordCuts) add(e *Engine, i, other int32) {
	for ; int(i) < len(cuts); i += i & -i {
		e.tick(1)
		x := cuts[i]
		if len(x) == 0 || x[len(x)-1] < other {
			cuts[i] = append(x, other)
		}
	}
}

func (cuts wordCuts) last(e *Engine, n, m int, other []int32) int32 {
	last := int32(-1)
	for ; n > 0; n &= n - 1 {
		x := cuts[n]
		i := sort.Search(len(x), func(i int) bool {
			e.tick(1)
			return int(x[i]) > m
		})
		if i < len(x) {
			last = max(last, other[x[i]-1])
		}
	}
	return last
}

func (w *wordPair) disagreement(e *Engine, rows, mac, other int) int32 {
	if !w.apart && mac == other {
		return -1
	}
	if w.macOnly == nil {
		// Positions start at 1; a row without a position is not indexed.
		pos := make([][2]int32, rows)
		for i, r := range w.mac {
			e.tick(1)
			pos[r][0], pos[w.other[i]][1] = int32(i+1), int32(i+1)
		}
		a, b := make(wordCuts, len(w.mac)+1), make(wordCuts, len(w.other)+1)
		for i := len(pos) - 1; i >= 0; i-- {
			e.tick(1)
			if p := pos[i]; p[0] != 0 {
				a.add(e, p[0], p[1])
				b.add(e, p[1], p[0])
			}
		}
		w.macOnly, w.otherOnly = a, b
	}
	return max(w.macOnly.last(e, mac, other, w.other), w.otherOnly.last(e, other, mac, w.mac))
}

// numbersInOrder are the numbers of the column from the lowest up, equal ones by row.
func (k *column) numbersInOrder(e *Engine) (x []float64, row []int32) {
	n := &k.numbers
	if n.upto < len(k.v) {
		n.upto, n.x, n.row = len(k.v), nil, nil
		for i := range k.v {
			if k.v[i].Kind == Number {
				n.row = append(n.row, int32(i))
			}
		}
		e.tick(len(n.row) * 4)
		stdslices.SortStableFunc(n.row, func(a, b int32) int {
			switch p, q := k.v[a].Num, k.v[b].Num; {
			case p < q:
				return -1
			case p > q:
				return 1
			}
			return 0
		})
		n.x = make([]float64, len(n.row))
		for i, r := range n.row {
			n.x[i] = k.v[r].Num
		}
	}
	return n.x, n.row
}

// like are the rows whose text matches a pattern, which is folded.
func (k *column) like(e *Engine, pattern string, w wild) []int32 {
	if s, ok := w.plain(); ok {
		return k.foldedRows(e).of(s)
	}
	if r, ok := k.wilds[pattern]; ok && r.upto == len(k.v) {
		return r.rows
	}
	x := k.foldedRows(e)
	if len(k.names) != len(x.rows) {
		k.names = make([]string, 0, len(x.rows))
		for s := range x.at {
			k.names = append(k.names, s)
		}
		e.tick(len(k.names) * 4)
		stdslices.Sort(k.names)
	}
	// Those that begin as the pattern does stand together.
	some := k.names
	if start := w.start(); start != "" {
		i := sort.SearchStrings(some, start)
		n := sort.Search(len(some)-i, func(n int) bool { return !strings.HasPrefix(some[i+n], start) })
		some = some[i : i+n]
	}
	var out []int32
	match := w.matcher()
	e.tick(len(some) / 4)
	for _, s := range some {
		if match(s) {
			out = append(out, x.of(s)...)
		}
	}
	stdslices.Sort(out)
	if k.wilds == nil || len(k.wilds) >= 1<<12 {
		k.wilds = map[string]wildRows{}
	}
	k.wilds[pattern] = wildRows{len(k.v), out}
	return out
}

// plain is the one text a pattern without * and ? matches.
func (w wild) plain() (string, bool) {
	if len(w) != 1 || stdslices.Contains(w[0], anyOne) || stdslices.Contains(w[0], utf8.RuneError) {
		return "", false
	}
	return string(w[0]), true
}

// start is what every text a pattern matches begins with.
func (w wild) start() string {
	p := w[0]
	if i := stdslices.IndexFunc(p, func(r rune) bool { return r == anyOne || r == utf8.RuneError }); i >= 0 {
		p = p[:i]
	}
	return string(p)
}

// matcher is match, quicker for a pattern whose only signs are stars.
func (w wild) matcher() func(string) bool {
	parts := make([]string, len(w))
	for i, p := range w {
		if stdslices.Contains(p, anyOne) || stdslices.Contains(p, utf8.RuneError) {
			return w.match
		}
		parts[i] = string(p)
	}
	return func(s string) bool {
		if !utf8.ValidString(s) {
			return w.match(s)
		}
		if len(parts) == 1 {
			return s == parts[0]
		}
		rest, ok := strings.CutPrefix(s, parts[0])
		if !ok {
			return false
		}
		for _, p := range parts[1 : len(parts)-1] {
			if _, rest, ok = strings.Cut(rest, p); !ok {
				return false
			}
		}
		return strings.HasSuffix(rest, parts[len(parts)-1])
	}
}

// within cuts rows in order to those from a to b.
func within(rows []int32, a, b int) []int32 {
	i := sort.Search(len(rows), func(i int) bool { return int(rows[i]) >= a })
	j := i + sort.Search(len(rows)-i, func(j int) bool { return int(rows[i+j]) > b })
	return rows[i:j]
}

// merged joins lists of rows into one, in order, each row once.
func merged(lists ...[]int32) []int32 {
	var out []int32
	n := 0
	for _, l := range lists {
		if len(l) > 0 {
			n++
			out = l
		}
	}
	if n < 2 {
		return out
	}
	out = stdslices.Concat(lists...)
	stdslices.Sort(out)
	return stdslices.Compact(out)
}

// ---- exact lookups ----

// matchAt finds a lookup's value as lookupEq does in rows a to b of the column (counted
// from its first), the first of them or the last, -1 for none. ok is false where there
// is no quicker way than going through them.
func (k *column) matchAt(e *Engine, x Value, wildly bool, a, b int, last bool) (at int, ok bool) {
	if x.Kind == Empty {
		x = num(0)
	}
	if !k.ready() {
		return 0, false
	}
	var rows []int32
	switch x.Kind {
	case Text:
		s := foldCase(x.Str)
		if wildly && strings.ContainsAny(x.Str, "*?~") {
			s = dropTildes(s)
			rows = k.like(e, s, wildOf(s))
			break
		}
		rows = k.foldedRows(e).of(s)
	case Number:
		rows = k.exactRows(e).of(exactKey(x.Num))
	case Bool:
		_, bools, _ := k.otherRows()
		for _, r := range within(bools, a, b) {
			if k.v[r].Bool == x.Bool {
				rows = append(rows, r)
			}
		}
	default:
		return -1, true // lookupEq finds nothing equal to it
	}
	return oneOf(within(rows, a, b), last), true
}

func oneOf(rows []int32, last bool) int {
	switch {
	case len(rows) == 0:
		return -1
	case last:
		return int(rows[len(rows)-1])
	}
	return int(rows[0])
}

// find is where a lookup finds its value in vals, going by lookupEq; k is the column
// they are of, and first where in it, nil for none.
func (c *ctx) find(k *column, first int, vals []Value, x Value, wildly bool) int {
	if k != nil {
		if at, ok := k.matchAt(c.e, x, wildly, first, first+len(vals)-1, false); ok {
			if at < 0 {
				return -1
			}
			return at - first
		}
	}
	c.e.tick(len(vals) / 4)
	eq := equalTo(x, wildly)
	for i := range vals {
		if eq(vals[i]) {
			return i
		}
	}
	return -1
}

// equalTo is lookupEq with its first value taken apart once.
func equalTo(x Value, wildly bool) func(v Value) bool {
	if x.Kind != Text {
		return func(v Value) bool { return lookupEq(x, v, wildly) }
	}
	s := foldCase(x.Str)
	if wildly && strings.ContainsAny(x.Str, "*?~") {
		match := wildOf(dropTildes(s)).matcher()
		return func(v Value) bool { return v.Kind == Text && match(foldCase(v.Str)) }
	}
	return func(v Value) bool { return v.Kind == Text && foldCase(v.Str) == s }
}

// columnOf is the kept column a reference to one column's cells reads, and which of
// its rows is the reference's first.
func (c *ctx) columnOf(v Value) (*column, int) {
	if k := c.madeColumn(v); k != nil {
		return k, 0
	}
	if v.Kind != Ref || len(v.Ref.Areas) != 1 || c.e.Plain {
		return nil, 0
	}
	a := c.bounded(v.Ref.Sheet, v.Ref.Areas[0])
	if a.C1 != a.C2 || a.Rows() < keptFrom {
		return nil, 0
	}
	k := c.e.kept.columns[columnKey{c.e.lower(v.Ref.Sheet), a.C1}]
	if k == nil || a.R1 < k.r1 || a.R2 > k.r2() {
		return nil, 0
	}
	return k, a.R1 - k.r1
}

// mayEqual are the rows a to b of a column that XLOOKUP and XMATCH may find equal to x,
// in order, or cannot tell from it; ok is false where they are to go through them all.
func (c *ctx) mayEqual(k *column, x Value, wildly bool, a, b int) (rows []int32, ok bool) {
	if k == nil || !k.ready() {
		return nil, false
	}
	switch x.Kind {
	case Empty:
		blank, _, _ := k.otherRows() // "" among them
		rows = blank
	case Text:
		if wildly {
			s := foldCase(x.Str)
			if !strings.ContainsAny(x.Str, "*?~") {
				rows = k.foldedRows(c.e).of(s)
				break
			}
			s = dropTildes(s)
			rows = k.like(c.e, s, wildOf(s))
			break
		}
		if strangeText(x.Str) {
			return nil, false
		}
		_, maybe := textKeys(x.Str)
		rows = k.orderedRows(c.e).of(maybe)
		rows = merged(rows, k.strange)
	case Number:
		rows = k.exactRows(c.e).of(exactKey(x.Num))
	case Bool:
		_, rows, _ = k.otherRows()
	default:
		return nil, false
	}
	return within(rows, a, b), true
}

// nearest is the row of the next smaller number than x, or the next larger, where nothing
// equals it: the first of its equals in the direction looked in, counted from row a.
// ok is false where another way is needed.
func (c *ctx) nearest(k *column, x Value, mode, search, a, b int) (at int, ok bool) {
	if k == nil || x.Kind != Number || !k.ready() || a != 0 || b != len(k.v)-1 {
		return 0, false
	}
	if len(k.foldedRows(c.e).rows) > 1 {
		return 0, false // where two texts are of unknown order the plain way says so
	}
	xs, rows := k.numbersInOrder(c.e)
	i := sort.SearchFloat64s(xs, x.Num)
	if i < len(xs) && xs[i] == x.Num {
		return 0, false
	}
	if mode == -1 {
		if i--; i < 0 {
			return -1, true // nothing else is less than a number
		}
	} else if i == len(xs) {
		return 0, false // a text may be next
	}
	lo := sort.SearchFloat64s(xs, xs[i])
	hi := lo + sort.Search(len(xs)-lo, func(j int) bool { return xs[lo+j] > xs[i] })
	if search == -1 {
		return int(rows[hi-1]), true
	}
	return int(rows[lo]), true
}

// lookedUp is VLOOKUP over columns that are kept; ok is false where there are none.
func (c *ctx) lookedUp(table, x Value, n int, approx bool) (v Value, ok bool) {
	if table.Kind != Ref || len(table.Ref.Areas) != 1 {
		return Value{}, false
	}
	a := c.bounded(table.Ref.Sheet, table.Ref.Areas[0])
	if a.Rows() < keptFrom || a.Cols() < 1 {
		return Value{}, false
	}
	ks := c.e.columnsOf(table.Ref.Sheet, a, true)
	if ks == nil {
		return Value{}, false
	}
	if r, col := oddest(ks, a); r > 0 {
		return c.fail(ks[col].v[r-ks[col].r1]), true
	}
	key := ks[0].rows(a.R1, a.R2)
	pos := -1
	if approx {
		// As in toArr, the keys stop at the last filled row. approxOver
		// tries the trailing blanks itself: a longer length here would
		// repeat the last key all the way down.
		pos = c.approxOver(table, key, len(key), x)
	} else {
		pos = c.find(ks[0], a.R1-ks[0].r1, key, x, true)
	}
	switch { // see vh
	case pos < 0:
		return errv(ErrNA), true
	case n < 1:
		return errv(ErrValue), true
	case n > a.Cols():
		return errv(ErrRef), true
	}
	return ks[n-1].v[a.R1+pos-ks[n-1].r1], true
}
