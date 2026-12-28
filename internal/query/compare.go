package query

import "slices"

// For a plain lookup, count cells of the other type with the same number while
// examining the column. Count cells, not rows a different SQL might give:
// a CAST can also take numeric prefixes, and a query can do more than filter.
type lookupCount struct {
	literal      string
	quoted       bool
	value        float64
	count, first int
}

func (l *looked) soughtKey() (string, *lookupCount) {
	ts := l.ts
	if len(ts) > 0 && ts[len(ts)-1].is(";") {
		ts = ts[:len(ts)-1]
	}
	if len(l.read) != 1 || len(ts) < 8 || !ts[0].is("select") {
		return "", nil
	}
	// Only FROM table WHERE column = literal (or literal = column).
	tail := ts[len(ts)-6:]
	if !tail[0].is("from") || !tail[2].is("where") || !tail[4].is("=", "==") {
		return "", nil
	}
	col, n := tail[3], tail[5]
	if col.kind == '0' || col.kind == '\'' {
		col, n = n, col
	}
	if !col.isName() || n.kind != '0' && n.kind != '\'' || len(n.low) > 20 {
		return "", nil
	}
	x, ok := asFloat(numberIn(n.low))
	if !ok || x >= 1<<53 || x <= -(1<<53) { // adjacent integers need to remain distinct
		return "", nil
	}
	return col.low, &lookupCount{literal: n.low, value: x, quoted: n.kind == '\''}
}

func (t *lookupCount) see(n any, row int, numericCell bool) {
	if t == nil || t.quoted != numericCell {
		return
	}
	if x, ok := asFloat(n); ok && x == t.value {
		if t.count == 0 {
			t.first = row
		}
		t.count++
	}
}

// An operand is wrapped as a whole, even when what tells us its kind stands
// inside brackets or a SELECT.
type operand struct {
	span
	kind     stands
	of       []*source
	branches bool // chooses between numbers and text
	named    bool // a name given to a text literal by a subquery
	quoted   bool // a text literal that reads as a number
}

func (l *looked) leftOperand(i int) (span, bool) {
	if i >= 2 && l.ts[i-1].is("collate") {
		i -= 2
	}
	return l.before(i)
}

func (l *looked) operand(s span) operand {
	v := l.bare(s)
	if v.to >= v.from+2 && l.ts[v.to-1].is("collate") {
		v = l.bare(span{v.from, v.to - 2})
	}
	if l.ts[v.from].is("select", "with") {
		if rows := l.selects(v.from, v.to+1); len(rows) == 1 && len(rows[0]) == 1 {
			v = l.bare(rows[0][0].value)
		}
	}
	if v.from < v.to && l.unsigned(v.from) == v.to && l.ts[v.to].kind == '0' {
		return operand{span: s, kind: isNumber}
	}
	if v.from == v.to && l.ts[v.to].kind == '\'' && numberIn(l.ts[v.to].low) != nil {
		return operand{span: s, kind: isText, quoted: true}
	}
	// An explicit text expression is just as much a word as a literal.
	var results []span
	if v.from < v.to && l.ts[v.from+1].is("(") && l.pair[v.from+1] == v.to {
		switch fn := l.ts[v.from]; {
		case fn.is("cast") && !castsToNumber(l.ts[v.to-1].low),
			fn.is("lower", "upper", "trim", "ltrim", "rtrim", "substr", "substring", "replace", "concat", "concat_ws",
				"printf", "format", "group_concat", "string_agg", "typeof", "date", "time", "datetime", "strftime"):
			return operand{span: s, kind: isText}
		case fn.is("min", "max", "ifnull", "coalesce", "iif", "nullif"):
			results = l.split(v.from+2, v.to)
			if fn.is("iif") && len(results) > 1 {
				results = results[1:]
			} else if fn.is("nullif") && len(results) > 0 {
				results = results[:1]
			}
		}
	} else if l.ts[v.from].is("case") && l.pair[v.from] == v.to {
		_, _, results = l.caseParts(v.from)
	} else if l.upTo(v.from, v.to+1, func(i int) bool { return !l.ts[i].is("||") }) <= v.to {
		return operand{span: s, kind: isText}
	}
	// Only a value that can come out of a CASE matters here, not a
	// column it tests on the way to choosing it.
	var sources []*source
	var text, number, mixed, dates bool
	for _, r := range results {
		if r.from == r.to && l.ts[r.from].is("null") {
			continue
		}
		b := l.operand(r)
		sources = append(sources, b.of...)
		mixed = mixed || b.kind == isMixed
		text = text || b.kind == isText
		number = number || b.kind == isNumber
		dates = dates || b.kind == isDays
	}
	if l.chooses(v) {
		switch {
		case mixed || text && number:
			return operand{span: s, kind: isMixed, of: sources, branches: text && number}
		case dates:
			return operand{span: s, kind: isDays, of: sources}
		}
	}
	if text {
		return operand{span: s, kind: isText, of: sources}
	}
	k, of := l.sortOf(v)
	// A literal can also come from a table made in the SQL, such as
	// WITH keys(code) AS (VALUES ('007')). Don't guess it is numeric.
	name := v.from == v.to || v.to >= v.from+2 && l.ts[v.to-1].is(".")
	if name && k == unsure && len(of) == 0 && l.literal[l.ts[v.to].low] {
		return operand{span: s, kind: isText, named: true}
	}
	if k == unsure && len(of) > 0 && !slices.ContainsFunc(of, func(c *source) bool { return c.numbers > 0 }) {
		k = isText // a name given to a text column
	}
	return operand{span: s, kind: k, of: of}
}

// Equality can also match words, including keys in a join. Keep such
// comparisons as written. An expression of uncertain kind beside a mixed
// column (e.g. MAX(n, 1)) counts as numeric, just as for < and >.
func (a operand) numericWith(b operand) bool {
	return a.kind == isMixed && (b.kind == isNumber || b.kind == unsure) ||
		(a.textNumbers() || a.named) && b.kind == isNumber
}

func (a operand) textNumbers() bool {
	return a.kind == isText && slices.ContainsFunc(a.of, func(c *source) bool { return c.numericText > 0 })
}

// A NUMERIC column tells SQLite to convert the other side of an
// equality, even across a JOIN USING, where there is no expression
// to wrap. Keep both keys as stored: text can still match text.
func (l *looked) matchKeys(of []*source) {
	if len(of) >= 2 && slices.ContainsFunc(of, func(c *source) bool { return c.numbers > 0 }) {
		l.keepKeys(of)
	}
}

// The numbers on one side can also come from an expression (CASE ...
// ELSE 7 END). A text column on the other would turn those into text.
func (l *looked) compareKeys(a, b operand) {
	switch {
	case a.kind == isMixed && b.kind == isMixed:
		l.keepKeys(slices.Concat(a.of, b.of))
	case (a.kind == isMixed || a.named) && b.kind == isText:
		l.keepKeys(b.of)
	case (b.kind == isMixed || b.named) && a.kind == isText:
		l.keepKeys(a.of)
	}
}

func (l *looked) keepKeys(of []*source) {
	if !slices.ContainsFunc(of, func(c *source) bool { return c.numericText > 0 }) {
		return
	}
	for _, c := range of {
		c.keepTypes = true
		if c.numericText > 0 {
			l.note("%s: text matches text, not numbers%s", c.aboutText(), c.castHint())
		}
	}
}

func (l *looked) compared(a, b operand, equality bool) {
	// A quoted code is a text key, even when it reads as a number.
	// Only an ordered test (score > '9') takes it for a threshold.
	if !equality && (a.kind == isMixed && b.quoted || b.kind == isMixed && a.quoted) ||
		a.numericWith(b) || b.numericWith(a) {
		l.number(a)
		l.number(b)
		return
	}
	if equality {
		l.compareKeys(a, b)
		return
	}
	if a.kind == isMixed && b.kind == isText || b.kind == isMixed && a.kind == isText {
		return
	}
	one := func(a, b operand) {
		switch {
		case a.kind == isNumber, a.kind == isMoments:
		case a.kind == isText && l.ts[l.bare(a.span).to].kind == '\'':
		case b.kind == isNumber || b.kind == isMixed:
			l.number(a)
		case a.kind == isDays:
			l.passes(a.of)
			l.wrap(a.span, asDay)
		}
	}
	one(a, b)
	one(b, a)
}

func (l *looked) number(a operand) {
	if a.quoted {
		l.wrap(a.span, asLiteral)
	} else if a.kind != isNumber {
		l.passes(a.of)
		if a.branches {
			l.note("mixed results can give numbers and text: numeric calculations and comparisons leave text out; CAST the result AS REAL to include numeric text")
		}
		l.wrap(a.span, asNumber)
	}
}

// IN and simple CASE compare one value with several. Don't turn the
// selector into a number when a word is itself one of the choices.
func (l *looked) choices(a operand, choices []span) {
	if len(choices) == 0 {
		return
	}
	var bs []operand
	var numbers, words bool
	for _, s := range choices {
		b := l.operand(s)
		numbers = numbers || b.kind == isNumber || b.kind == unsure || b.kind == isMixed || b.numericWith(a)
		words = words || (b.kind == isText || b.kind == isMixed) && !b.numericWith(a)
		bs = append(bs, b)
	}
	if numbers && words {
		// A word may itself be a wanted key. Do not let a column's
		// affinity convert a text to a number on either side.
		const why = "mixed choices compare text too, including words outside the list; text does not match numbers"
		noted := false
		for _, key := range append(bs, a) {
			if len(key.of) > 0 || l.ts[l.bare(key.span).from].is("cast") {
				l.wrap(key.span, asKeyValue)
			}
			for _, c := range key.of {
				if c.mixed() || c.numericText > 0 {
					l.note("%s: %s%s", c.aboutText(), why, c.castHint())
					noted = true
				}
			}
		}
		if !noted {
			l.note(why)
		}
		return
	}
	// A numeric comparison with a word gives NULL. In a simple CASE,
	// that skips the WHEN, not the ELSE (as in CASE WHEN a=b).
	for _, b := range bs {
		l.compared(a, b, true)
	}
}

func (l *looked) in(i int) {
	end := i - 1
	if end >= 0 && l.ts[end].is("not") {
		end--
	}
	left, ok := l.leftOperand(end)
	to, paired := l.pair[i+1]
	if !ok || !paired || !l.ts[i+1].is("(") || to <= i+2 {
		return
	}
	a := l.operand(left)
	if l.ts[i+2].is("values") {
		// Keep the brackets of each VALUES row around the expression.
		rows := l.split(i+3, to)
		for i, row := range rows {
			if row.to <= row.from+1 || l.pair[row.from] != row.to {
				return
			}
			rows[i] = span{row.from + 1, row.to - 1}
		}
		l.choices(a, rows)
		return
	}
	if l.ts[i+2].is("select", "with") {
		// Wrapping the subquery itself would take only its first row.
		var values []span
		for _, row := range l.selects(i+2, to) {
			if len(row) != 1 || row[0].star {
				return
			}
			values = append(values, row[0].value)
		}
		l.choices(a, values)
		return
	}
	l.choices(a, l.split(i+2, to))
}

// caseParts separates a CASE selector, its WHEN values, and the results
// it can give. Skip nested expressions, in particular any CASE of their own.
func (l *looked) caseParts(i int) (selector span, choices, results []span) {
	end := l.pair[i]
	start := i
	l.upTo(i+1, end+1, func(j int) bool {
		if l.ts[j].is("when", "then", "else", "end") {
			part := span{start + 1, j - 1}
			switch {
			case start == i:
				selector = part
			case part.from > part.to:
			case l.ts[start].is("when"):
				choices = append(choices, part)
			default:
				results = append(results, part)
			}
			start = j
		}
		return true
	})
	return
}

func (l *looked) simpleCase(i int) {
	selector, choices, _ := l.caseParts(i)
	if selector.from <= selector.to && len(choices) > 0 {
		l.choices(l.operand(selector), choices)
	}
}

// IS NOT is SQLite's null-safe inequality. Turning words into NULL here
// would still count them, and would also change what IS NULL finds.
func (l *looked) isTest(i int) {
	if i+1 >= len(l.ts) {
		return
	}
	j := i + 1
	not := l.ts[j].is("not")
	if not {
		j++
	}
	if j+1 < len(l.ts) && l.ts[j].is("distinct") && l.ts[j+1].is("from") {
		not = !not
		j += 2
	}
	left, ok := l.leftOperand(i - 1)
	right, ok2 := l.after(l.unsigned(j))
	if !ok || !ok2 || l.ts[right.from].is("null") {
		return
	}
	a, b := l.operand(left), l.operand(right)
	if b.numericWith(a) {
		a, b = b, a
	}
	if a.numericWith(b) {
		l.wrap(a.span, asKeyValue)
		l.wrap(b.span, asKeyValue)
		if !not {
			l.passes(a.of)
			return
		}
		for _, c := range a.of {
			if c.mixed() || c.numericText > 0 {
				l.note("%s: %s counts it too; <> leaves it out%s", c.aboutText(), l.text(span{i, j - 1}), c.castHint())
			}
		}
	} else {
		l.compareKeys(a, b)
	}
}
