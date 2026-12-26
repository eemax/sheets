package query

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// item is one of the values a SELECT gives.
type item struct {
	value span
	alias string
	star  bool
}

// group is the tokens between the brackets around token i, or all of them.
func (l *looked) group(i int) (from, to int) {
	for from = i; from > 0; from-- {
		t := l.ts[from-1]
		if o, ok := l.pair[from-1]; ok && o < from-1 {
			from = o + 1 // over what stands in brackets of its own
			continue
		}
		if to, ok := l.pair[from-1]; ok && t.is("(") {
			return from, to
		}
	}
	return 0, len(l.ts)
}

// upTo gives the tokens from i on that stand in no brackets of their own, until fn has enough.
func (l *looked) upTo(i, to int, fn func(i int) bool) int {
	for ; i < to; i++ {
		if !fn(i) {
			return i
		}
		if end, ok := l.pair[i]; ok && end > i {
			i = end
		}
	}
	return to
}

// split parts a list at its commas.
func (l *looked) split(from, to int) []span {
	var out []span
	start := from
	l.upTo(from, to, func(i int) bool {
		if l.ts[i].is(",") {
			out, start = append(out, span{start, i - 1}), i+1
		}
		return true
	})
	out = append(out, span{start, to - 1})
	for _, s := range out {
		if s.to < s.from {
			return nil // not finished
		}
	}
	return out
}

// selects gives the values of each SELECT between two tokens: several with UNION and the like.
func (l *looked) selects(from, to int) [][]item {
	var out [][]item
	l.upTo(from, to, func(i int) bool {
		if !l.ts[i].is("select") {
			return true
		}
		first := i + 1
		if first < to && l.ts[first].is("distinct", "all") {
			first++
		}
		end := l.upTo(first, to, func(i int) bool {
			return !l.ts[i].is("from", "where", "group", "having", "order", "limit", "window", "union", "except", "intersect", ";")
		})
		var items []item
		for _, s := range l.split(first, end) {
			it := item{value: s, star: l.ts[s.to].is("*") && (s.from == s.to || l.ts[s.to-1].is("."))}
			if t := l.ts[s.to]; s.from < s.to && t.isName() {
				if _, value := l.before(s.to - 1); value {
					it.alias, it.value.to = t.low, s.to-1
				} else if l.ts[s.to-1].is("as") && s.to-2 >= s.from {
					it.alias, it.value.to = t.low, s.to-2
				}
			}
			items = append(items, it)
		}
		out = append(out, items)
		return true
	})
	return out
}

// bare is a value without the brackets around it.
func (l *looked) bare(s span) span {
	for s.from < s.to && l.ts[s.from].is("(") && l.pair[s.from] == s.to {
		s = span{s.from + 1, s.to - 1}
	}
	return s
}

// text is what a span says, as the person wrote it.
func (l *looked) text(s span) string { return l.q[l.ts[s.from].at:l.ts[s.to].to] }

// meant finds the value of a SELECT that a term of its GROUP BY or ORDER BY names, by its
// number or by a name given to it. known is false for a number nobody can tell the value of.
func (l *looked) meant(term span, items []item) (is span, known bool) {
	if term.from != term.to {
		return term, true
	}
	t := l.ts[term.from]
	if t.kind == '0' {
		var n int
		if _, err := fmt.Sscanf(t.low, "%d", &n); err != nil || n < 1 {
			return term, true // which SQL refuses, or takes for no column
		}
		for i, it := range items {
			if it.star {
				return term, false
			}
			if i == n-1 {
				return l.bare(it.value), true
			}
		}
		return term, true
	}
	if t.isName() {
		for _, it := range items {
			if it.alias == t.low {
				return l.bare(it.value), true
			}
		}
	}
	return term, true
}

// wordy gives the columns named in a value that hold words among numbers or dates.
func (l *looked) wordy(s span) []*source {
	var out []*source
	for i := s.from; i <= s.to; i++ {
		for _, c := range l.name(i) {
			if c.words > 0 && c.numbers+c.moments > 0 && !slices.Contains(out, c) {
				out = append(out, c)
			}
		}
	}
	return out
}

// starred is the column that an ORDER BY names by its number after SELECT * from one table.
func (l *looked) starred(term span, items []item, from int) *source {
	var n int
	if len(items) != 1 || len(l.read) != 1 || from+1 >= len(l.ts) || !l.ts[from].is("from") || l.ts[from+1].low != strings.ToLower(l.read[0].Name) ||
		from+2 < len(l.ts) && l.ts[from+2].is(",", ".", "join") {
		return nil
	}
	fmt.Sscanf(l.ts[term.from].low, "%d", &n)
	t := l.read[0]
	if t.Sections != nil {
		n--
	}
	if of := l.sources[t]; n >= 1 && n <= len(of) {
		return of[n-1]
	}
	return nil
}

// ordered has a sort put words after the numbers or the dates they stand among, also from the
// greatest down, where SQL takes them for the greatest. A key before the one given says which
// they are, so that what is sorted by stays what it is.
func (l *looked) ordered(order int) {
	from, to := l.group(order)
	selects := l.selects(from, order) // none for a window, or what stands in a function
	var items []item
	if len(selects) > 0 {
		items = selects[0]
	}
	ranged := false
	end := l.upTo(order+2, to, func(i int) bool {
		t := l.ts[i]
		ranged = ranged || t.is("range") && items == nil
		return !(t.is("limit", ";", "window") || items == nil && t.is("rows", "range", "groups", "exclude"))
	})
	for _, term := range l.split(order+2, end) {
		start, down, nulls := term.from, false, ""
		for more := true; more && term.from < term.to; {
			switch last := l.ts[term.to]; {
			case last.is("desc"):
				down = true
				term.to--
			case last.is("asc"):
				term.to--
			case l.ts[term.to-1].is("nulls") && term.to-2 >= term.from:
				nulls = last.low
				term.to -= 2
			case l.ts[term.to-1].is("collate") && term.to-2 >= term.from:
				term.to -= 2
			default:
				more = false
			}
		}
		value, known := l.meant(l.bare(term), items)
		if len(selects) > 1 {
			l.afterUnion(term, value, selects, down)
			continue
		}
		key := sortKey{at: l.ts[start].at, of: value}
		var of []*source
		kind := unsure
		if known {
			if kind, of = l.sortOf(value); kind == isNumber || kind == isText || kind == isMoments {
				continue
			}
			of = l.wordy(value)
		} else {
			c := l.starred(term, items, l.upTo(from, order, func(i int) bool { return !l.ts[i].is("from") }))
			if c == nil {
				if mixed := slices.IndexFunc(l.list, func(c *source) bool { return c.used && c.mixed() }); down && mixed >= 0 {
					l.note("ORDER BY %s DESC puts text among numbers before them (%s holds some): name the column, and it comes after them", l.text(term), l.list[mixed].said())
				}
				continue
			}
			if c.words > 0 && c.numbers+c.moments > 0 {
				of, key.name = []*source{c}, Quote(c.c.Name)
			}
			kind = isMixed
		}
		dates := slices.ContainsFunc(of, func(c *source) bool { return c.moments > 0 })
		if len(of) == 0 || !down && !dates {
			continue
		}
		if kind == isMixed || kind == isDays || l.ts[value.from].is("case", "coalesce", "ifnull", "iif", "nullif") {
			l.passes(of)
		}
		if ranged {
			if down {
				l.note("a window by RANGE takes text among numbers for the greatest: a WHERE that compares with a number leaves it out")
			}
			continue
		}
		key.after, key.dates = down, dates
		if nulls != "" {
			key.after = nulls == "last"
		}
		l.keys = append(l.keys, key)
	}
}

// sortKey is what a sort goes by first: whether a value is a word.
type sortKey struct {
	at    int    // where it stands in the SQL
	of    span   // the value
	name  string // or the column
	after bool   // where a blank goes: after the words, or before all
	dates bool   // it stands among dates, so that a text that says one is no word
}

// keyed puts the keys in the SQL, once the rest of it is as SQLite gets it.
func (l *looked) keyed() {
	for _, k := range l.keys {
		if k.name == "" {
			from, to := l.ts[k.of.from].at, l.ts[k.of.to].to
			var b strings.Builder
			for _, e := range l.edits {
				if e.at >= from && e.at <= to {
					b.WriteString(l.q[from:e.at])
					b.WriteString(e.text)
					from = e.at + e.cut
				}
			}
			k.name = b.String() + l.q[from:to]
		}
		l.edits = append(l.edits, edit{at: k.at, order: -1 << 40, text: fmt.Sprintf("%s(%s, %d, %d), ", wordsLast, k.name, map[bool]int{true: 1}[k.after], map[bool]int{true: 1}[k.dates])})
		l.sortEdits()
	}
}

// afterUnion says of a sort of what several SELECTs give, which SQL lets go by nothing but
// their columns, that it takes words for the greatest.
func (l *looked) afterUnion(term, value span, selects [][]item, down bool) {
	at := slices.IndexFunc(selects[0], func(it item) bool { return l.bare(it.value) == value })
	for _, items := range selects {
		if !down || at < 0 || at >= len(items) {
			continue
		}
		if kind, _ := l.sortOf(l.bare(items[at].value)); kind != isMixed && kind != isDays {
			continue
		}
		for _, c := range l.wordy(items[at].value) {
			l.note("%s holds text among its %s (%s), which ORDER BY %s DESC puts first after a UNION: SELECT * FROM (...) ORDER BY %s DESC, with the column named, puts it last",
				c.said(), c.among(), strings.Join(c.first, ", "), l.text(term), c.said())
		}
	}
}

// among is what the texts of a column stand among.
func (s *source) among() string {
	if s.numbers == 0 {
		return "dates"
	}
	return "numbers"
}

// binned says of a GROUP BY that divides whole numbers by one that it goes by fractions: in
// SQL elsewhere units/10 is how to group by tens.
func (l *looked) binned(group int) {
	from, to := l.group(group)
	selects := l.selects(from, group)
	if len(selects) == 0 {
		return
	}
	end := l.upTo(group+2, to, func(i int) bool {
		return !l.ts[i].is("having", "order", "limit", "window", "union", "except", "intersect", ";")
	})
	for _, term := range l.split(group+2, end) {
		value, _ := l.meant(l.bare(term), selects[len(selects)-1])
		l.upTo(value.from, value.to+1, func(i int) bool {
			if !l.ts[i].is("/") || i+1 > value.to || l.ts[i+1].kind != '0' || strings.Trim(l.ts[i+1].low, "0123456789") != "" {
				return true
			}
			left, ok := l.before(i - 1)
			if !ok || left.from < value.from {
				return true
			}
			of := l.name(left.to)
			if len(of) == 0 || l.ts[left.to].is(")") || slices.ContainsFunc(of, func(c *source) bool { return c.fractions > 0 || c.numbers == 0 }) {
				return true
			}
			part := l.text(span{left.from, i + 1})
			l.note("GROUP BY %s goes by each fraction, for 12/10 is 1.2 here, as in a sheet: CAST(%s AS INTEGER) goes by the whole part", part, part)
			return true
		})
	}
}

// elapsed tells in which unit a value of the result counts time, where it is a column of
// elapsed time, or the sum, the average, the least or the most of one.
func (l *looked) elapsed(col int) grid.Elapsed {
	unit := grid.NotElapsed
	for _, items := range l.selects(0, len(l.ts)) {
		if col >= len(items) || slices.ContainsFunc(items[:col+1], func(it item) bool { return it.star }) {
			return grid.NotElapsed
		}
		value := l.bare(items[col].value)
		if t := l.ts[value.from]; t.is("sum", "total", "avg", "min", "max") && value.from+2 < value.to && l.ts[value.from+1].is("(") {
			if whole, ok := l.after(value.from); !ok || whole != value {
				return grid.NotElapsed
			}
			value = l.bare(span{value.from + 2, l.pair[value.from+1] - 1})
		} else if value.from < value.to && t.is("sum", "total", "avg", "min", "max") {
			return grid.NotElapsed
		}
		if value.from < value.to && !(l.ts[value.to-1].is(".") && value.to-value.from == 2) {
			return grid.NotElapsed
		}
		of := l.columns[l.ts[value.to].low]
		if len(of) == 0 || len(l.name(value.to)) != len(of) {
			return grid.NotElapsed
		}
		for _, c := range of {
			if c.numbers == 0 || c.elapsed < c.numbers {
				return grid.NotElapsed
			}
			if unit == grid.NotElapsed {
				unit = c.c.Elapsed
			}
		}
	}
	return unit
}
