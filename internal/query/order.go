package query

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// item is one of the values a SELECT gives.
type item struct {
	value    span
	alias    string
	aliasSQL string // as written, including quotes
	star     bool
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
			if it.alias != "" {
				it.aliasSQL = l.text(span{s.to, s.to})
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
func (l *looked) meant(clause int, term span, items []item) (is span, known bool) {
	if term.from != term.to {
		return term, true
	}
	t := l.ts[term.from]
	if t.kind == '0' {
		var n int
		if _, err := fmt.Sscanf(t.low, "%d", &n); err != nil || n < 1 {
			return term, true // which SQL refuses, or takes for no column
		}
		l.asKey(clause, n)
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

// starTable finds the single table behind a *, including FROM book.sheet.
// As in attach, an unqualified name goes to the first workbook that has it.
func (l *looked) starTable(star, to int) *Table {
	from := l.upTo(star+1, to, func(i int) bool { return !l.ts[i].is("from") })
	if from+1 >= to || l.joined(from, to) {
		return nil
	}
	book, name := "", l.ts[from+1].low
	if from+3 < to && l.ts[from+2].is(".") {
		book, name = name, l.ts[from+3].low
	}
	for _, t := range l.read {
		if strings.ToLower(t.Name) == name && (book == "" || strings.ToLower(t.Book) == book) {
			return t
		}
	}
	return nil
}

// A star over a single CTE has the names projected by its first arm.
// Do not guess the scope of a nested WITH or of a join.
func (l *looked) starCTE(star, to int) []given {
	if len(l.ctes) == 0 || star+2 >= to || !l.ts[star+1].is("from") || star+3 < to && l.ts[star+3].is(".") || l.joined(star+1, to) {
		return nil
	}
	if from, _ := l.group(star); from != 0 {
		return nil
	}
	return l.ctes[l.ts[star+2].low]
}

// starred finds the column named by number after SELECT *.
func (l *looked) starred(term span, items []item, order int) (string, []*source) {
	if len(items) != 1 {
		return "", nil
	}
	cols, ok := l.gives(items, order)
	var n int
	fmt.Sscanf(l.ts[term.from].low, "%d", &n)
	if !ok || n < 1 || n > len(cols) {
		return "", nil
	}
	return cols[n-1].sqlName, cols[n-1].of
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
	terms := l.split(order+2, end)
	if len(selects) > 1 {
		l.afterUnion(terms, from, order)
		return
	}
	for _, term := range terms {
		term, down, nulls := l.orderTerm(term)
		value, known := l.meant(order, l.bare(term), items)
		key := sortKey{at: l.ts[term.from].at, of: value}
		var of []*source
		kind := unsure
		if known {
			if kind, of = l.sortOf(value); kind == isNumber || kind == isText || kind == isMoments {
				continue
			}
			of = l.wordy(value)
		} else {
			name, sources := l.starred(term, items, order)
			if name == "" {
				if mixed := slices.IndexFunc(l.list, func(c *source) bool { return c.used && c.mixed() }); down && mixed >= 0 {
					l.note("ORDER BY %s DESC puts text among numbers before them (%s holds some): name the column, and it comes after them", l.text(term), l.list[mixed].said())
				}
				continue
			}
			for _, c := range sources {
				if c.words > 0 && c.numbers+c.moments > 0 {
					of = append(of, c)
				}
			}
			key.name = name
			kind = isMixed
		}
		dates := slices.ContainsFunc(of, func(c *source) bool { return c.moments > 0 })
		if len(of) == 0 || !down && !dates {
			continue
		}
		if kind == isMixed || kind == isDays || l.chooses(value) {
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

// orderTerm sets aside what follows a sort expression.
func (l *looked) orderTerm(term span) (span, bool, string) {
	down, nulls := false, ""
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
	return term, down, nulls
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

// given is a column of what a SELECT gives: its name and the columns it passes on.
// A later use of the name may depend on a missing value even in a column of numbers alone.
type given struct {
	name      string
	sqlName   string // SQLite folds ASCII alone; keep e.g. [År] as given
	qualified string // e.g. t.price when selected by that name
	kind      stands
	of        []*source
}

// gives tells what each column of a SELECT brings. ok is false where a * stands for columns
// nobody can tell here: those after it are left out.
func (l *looked) gives(items []item, to int) (out []given, ok bool) {
	for _, it := range items {
		if !it.star {
			v := l.bare(it.value)
			g := given{name: it.alias, sqlName: it.aliasSQL}
			g.kind, g.of = l.sortOf(v)
			if l.ts[v.from].is("null") {
				g.kind = unsure
			}
			if last := l.ts[v.to]; last.isName() && (v.from == v.to || v.to-v.from == 2 && l.ts[v.from+1].is(".")) {
				if g.name == "" {
					g.name, g.sqlName = last.low, l.text(span{v.to, v.to})
				}
				if v.from != v.to {
					g.qualified = l.text(v)
				}
			}
			if l.chooses(v) {
				g.kind = l.operand(v).kind
				g.of = l.wordy(v)
			}
			out = append(out, g)
			continue
		}
		if cols := l.starCTE(it.value.to, to); len(cols) > 0 {
			out = append(out, cols...)
			continue
		}
		table := l.starTable(it.value.to, to)
		if table == nil {
			return out, false
		}
		if table.Sections != nil {
			out = append(out, given{name: SectionColumn, sqlName: SectionColumn})
		}
		for _, c := range l.sources[table] {
			out = append(out, given{name: strings.ToLower(c.c.Name), sqlName: Quote(c.c.Name), of: []*source{c}})
		}
	}
	return out, true
}

// joined tells whether a SELECT reads more than the table after its FROM.
func (l *looked) joined(from, to int) bool {
	end := l.upTo(from+1, to, func(i int) bool {
		return !l.ts[i].is(",", "join", "where", "group", "order", "limit", "union", "except", "intersect")
	})
	return end < to && l.ts[end].is(",", "join")
}

// chooses tells whether a value is one of several, as a CASE gives.
func (l *looked) chooses(s span) bool {
	return l.ts[s.from].is("case", "coalesce", "ifnull", "iif", "nullif")
}

// arms gives what each SELECT between two tokens brings, those a UNION joins.
func (l *looked) arms(from, to int) (out [][]given, ok bool) {
	ok = true
	for _, items := range l.selects(from, to) {
		if len(items) == 0 {
			return nil, false
		}
		end := l.upTo(items[len(items)-1].value.to+1, to, func(i int) bool { return !l.ts[i].is("union", "except", "intersect") })
		g, all := l.gives(items, end)
		out, ok = append(out, g), ok && all
	}
	return out, ok
}

// through has the names that a UNION gives its columns, or a WITH that lists them (x(a, b) AS),
// stand for all that comes out under them.
func (l *looked) through(seen []bool) {
	l.literal = map[string]bool{}
	l.ctes = map[string][]given{}
	for pass := range 3 { // one within another
		for i, t := range l.ts {
			to, paired := l.pair[i]
			if !paired || to < i || !t.is("(") || i+1 >= to || !l.ts[i+1].is("select", "values") {
				continue
			}
			as := i - 1
			for as > 0 && l.ts[as].is("not", "materialized") {
				as--
			}
			listed := as > 0 && l.ts[as].is("as") && l.ts[as-1].is(")")
			var names []string
			if listed {
				for _, s := range l.split(l.pair[as-1]+1, as-1) {
					names = append(names, l.ts[s.from].low)
					seen[s.from] = true // a declaration, not a use
				}
			}
			if l.ts[i+1].is("values") {
				if listed && pass == 0 {
					l.literalValues(names, i+2, to)
				}
				continue
			}
			arms, all := l.arms(i+1, to)
			if len(arms) == 0 {
				continue
			}
			if !listed {
				for _, g := range arms[0] {
					names = append(names, g.name)
				}
			}
			if pass == 2 && all && as > 0 && l.ts[as].is("as") {
				l.rememberCTE(as, listed, arms)
			}
			for _, arm := range arms {
				for k, g := range arm {
					if k >= len(names) || names[k] == "" {
						continue
					}
					if g.kind == isText && len(g.of) == 0 {
						l.literal[names[k]] = true
					}
					if !listed && len(arms) == 1 {
						continue
					}
					for _, c := range g.of {
						if !slices.Contains(l.named[names[k]], c) {
							l.named[names[k]] = append(l.named[names[k]], c)
						}
					}
				}
			}
		}
	}
}

// Expand only unambiguous stars. The declared names take precedence
// over those of the first SELECT and may have different spelling.
func (l *looked) rememberCTE(as int, listed bool, arms [][]given) {
	name := as - 1
	var names []span
	if listed {
		name = l.pair[name] - 1
		if name < 0 {
			return
		}
		names = l.split(name+2, as-1)
		if len(names) != len(arms[0]) {
			return
		}
	}
	if name < 1 || !l.ts[name].isName() || !l.ts[name-1].is("with", ",") {
		return
	}
	if scope, _ := l.group(name); scope != 0 {
		return
	}
	cols := slices.Clone(arms[0])
	seen := map[string]bool{}
	for k := range cols {
		if listed {
			if names[k].from != names[k].to {
				return
			}
			cols[k].name = l.ts[names[k].from].low
			cols[k].sqlName = l.text(names[k])
		}
		if cols[k].name == "" || seen[cols[k].name] {
			return
		}
		seen[cols[k].name] = true
		cols[k].of = slices.Clone(cols[k].of)
		for _, other := range arms[1:] {
			if k >= len(other) {
				return
			}
			for _, c := range other[k].of {
				if !slices.Contains(cols[k].of, c) {
					cols[k].of = append(cols[k].of, c)
				}
			}
		}
	}
	l.ctes[l.ts[name].low] = cols
}

// literalValues follows the names given to the columns of a VALUES
// table, as through does for a SELECT.
func (l *looked) literalValues(names []string, from, to int) {
	for _, row := range l.split(from, to) {
		if row.to <= row.from+1 || l.pair[row.from] != row.to {
			return
		}
		for k, col := range l.split(row.from+1, row.to) {
			v := l.bare(col)
			if k < len(names) && v.from == v.to && l.ts[v.from].kind == '\'' {
				l.literal[names[k]] = true
			}
		}
	}
}

// asKey marks what decides the result without being named: column n of a
// SELECT in ORDER BY or GROUP BY, or the whole row (n = 0) for DISTINCT and
// set operations. A mark in place of NULL can give the same answer even where
// the real value could change the order or tie.
func (l *looked) asKey(i, n int) {
	if !l.lacks() {
		return
	}
	from, to := l.group(i)
	for _, items := range l.selects(from, to) {
		cols, known := l.gives(items, to)
		if !known && (n == 0 || n > len(cols)) { // a * that cannot be expanded here
			for _, c := range l.list {
				l.decides[c] = true
			}
		}
		for j, col := range cols {
			if n == 0 || n == j+1 {
				for _, c := range col.of {
					l.decides[c] = true
				}
			}
		}
	}
}

// SQLite only lets a compound SELECT order by its output columns.
// Sort that same result in an outer SELECT to put the usual key before
// each mixed column, with the original LIMIT and OFFSET still last.
const (
	setStart = "SELECT * FROM (/*sheets_set*/"
	setEnd   = ")/*sheets_set*/ "
)

func (l *looked) afterUnion(terms []span, from, order int) {
	arms, all := l.arms(from, order)
	if len(arms) == 0 {
		return
	}
	type key struct {
		sortKey
		term span
		of   []*source
	}
	var keys []key
	var aliases []edit
	// An outer SELECT gives duplicate names suffixes, and only the
	// names from the first arm survive. Never change the result's names.
	canWrap := true
	seen := map[string]bool{}
	for _, g := range arms[0] {
		if g.name != "" && seen[g.name] {
			canWrap = false
		}
		seen[g.name] = true
	}
	for _, term := range terms {
		term, down, nulls := l.orderTerm(term)
		bare := l.bare(term)
		last, at := l.ts[bare.to], -1
		if bare.from != bare.to {
			// A table qualifier, unlike an output alias, does not
			// survive the outer SELECT. Match the projection exactly.
			for _, arm := range arms {
				if at = slices.IndexFunc(arm, func(g given) bool { return g.qualified != "" && g.qualified == l.text(bare) }); at >= 0 {
					break
				}
			}
		} else if last.kind == '0' {
			fmt.Sscanf(last.low, "%d", &at)
			at--
		} else {
			for _, arm := range arms {
				if at = slices.IndexFunc(arm, func(g given) bool { return g.name != "" && g.name == last.low }); at >= 0 {
					break
				}
			}
		}
		switch {
		case at < 0 || at >= len(arms[0]):
			canWrap = false
		case bare.from != bare.to || last.kind != '0' && last.low != arms[0][at].name:
			// A name from a later arm has no place outside. Use the
			// column number it named; keep its spelling for unwrapped.
			if strings.Contains(l.text(bare), "*/") {
				canWrap = false
			} else {
				aliases = append(aliases, edit{at: l.ts[bare.from].at, cut: last.to - l.ts[bare.from].at, text: fmt.Sprintf("%d/*sheets_name:%s*/", at+1, l.text(bare))})
			}
		}
		k := key{term: term}
		k.at, k.after = l.ts[term.from].at, nulls == "last" || nulls == "" && down
		var numbers, words bool
		for i, arm := range arms {
			if at < 0 || at >= len(arm) {
				continue
			}
			if i == 0 && arm[at].name != "" {
				k.name = arm[at].sqlName
			}
			numbers = numbers || arm[at].kind == isNumber || arm[at].kind == isMixed
			words = words || arm[at].kind == isText || arm[at].kind == isMixed
			for _, c := range arm[at].of {
				numbers = numbers || c.numbers > 0
				k.dates = k.dates || c.moments > 0
				words = words || c.words > 0
				if c.words > 0 && !slices.Contains(k.of, c) {
					k.of = append(k.of, c)
				}
			}
		}
		if !all && len(k.of) == 0 {
			for _, c := range l.list {
				if c.used && c.mixed() && (last.kind == '0' || strings.ToLower(c.c.Name) == last.low) {
					k.of = append(k.of, c)
					numbers, words = true, true
				}
			}
		}
		if !words || !k.dates && (!numbers || !down) {
			continue
		}
		canWrap = canWrap && k.name != ""
		keys = append(keys, k)
	}
	if len(keys) == 0 {
		return
	}
	if canWrap {
		l.edits = append(l.edits, aliases...)
		l.edits = append(l.edits, edit{at: l.ts[from].at, text: setStart}, edit{at: l.ts[order].at, text: setEnd})
		for _, k := range keys {
			l.passes(k.of)
			if !slices.ContainsFunc(k.of, func(c *source) bool { return c.mixed() || c.moments > 0 }) {
				l.note("ORDER BY %s puts text after numbers", l.text(k.term))
			}
			l.keys = append(l.keys, k.sortKey)
		}
		return
	}
	for _, k := range keys {
		way := "SELECT * FROM (...) ORDER BY " + k.name + " DESC puts it last"
		if k.name == "" {
			way = "give the column a name in the first SELECT, and SELECT * FROM (...) ORDER BY that name DESC puts it last"
		}
		if len(k.of) == 0 || k.dates {
			l.note("ORDER BY %s after a UNION uses SQLite order: give each output column a distinct name and sort outside the UNION", l.text(k.term))
			continue
		}
		for _, c := range k.of {
			l.note("%s, which ORDER BY %s DESC puts first after a UNION: %s%s", c.aboutText(), l.text(k.term), way, c.castHint())
		}
	}
}

// among is what the texts of a column stand among.
func (s *source) among() string {
	if s.numbers == 0 && s.moments > 0 {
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
		value, _ := l.meant(group, l.bare(term), selects[len(selects)-1])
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
