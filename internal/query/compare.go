package query

import (
	"slices"
	"strings"
)

// An operand is wrapped as a whole, even when what tells us its kind stands
// inside brackets or a SELECT.
type operand struct {
	span
	kind     stands
	of       []*source
	branches bool // chooses between numbers and text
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
	if k == unsure && len(of) > 0 && !slices.ContainsFunc(of, func(c *source) bool { return c.numbers > 0 }) {
		k = isText // a name given to a text column
	}
	return operand{span: s, kind: k, of: of}
}

// Equality can also match words, including keys in a join. Keep such
// comparisons as written. An expression of uncertain kind beside a mixed
// column (e.g. MAX(n, 1)) counts as numeric, just as for < and >.
func (a operand) numericWith(b operand) bool {
	return a.kind == isMixed && (b.kind == isNumber || b.quoted || b.kind == unsure) ||
		a.textNumbers() && b.kind == isNumber
}

func (a operand) textNumbers() bool {
	return a.kind == isText && slices.ContainsFunc(a.of, func(c *source) bool { return c.numericText > 0 })
}

// A NUMERIC column tells SQLite to convert the other side of an
// equality, even across a JOIN USING, where there is no expression
// to wrap. Keep both keys as stored: text can still match text.
func (l *looked) matchKeys(of []*source) {
	if len(of) < 2 || !slices.ContainsFunc(of, func(c *source) bool { return c.numbers > 0 }) ||
		!slices.ContainsFunc(of, func(c *source) bool { return c.numericText > 0 }) {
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
	if a.numericWith(b) || b.numericWith(a) {
		l.number(a)
		l.number(b)
		return
	}
	if equality && (a.kind == isMixed || b.kind == isMixed) {
		l.matchKeys(slices.Concat(a.of, b.of))
	}
	if equality || a.kind == isMixed && b.kind == isText || b.kind == isMixed && a.kind == isText {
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
func (l *looked) choices(a operand, choices []span, simpleCase bool) (whenColumns []string) {
	if len(choices) == 0 {
		return
	}
	var bs []operand
	var numbers, words, compareNumbers bool
	for _, s := range choices {
		b := l.operand(s)
		compareNumbers = compareNumbers || a.numericWith(b)
		numbers = numbers || b.kind == isNumber || b.quoted || b.kind == unsure || b.kind == isMixed || b.numericWith(a)
		words = words || (b.kind == isText && !b.quoted || b.kind == isMixed) && !b.numericWith(a)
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
	if simpleCase && compareNumbers {
		// A NULL selector still takes the ELSE arm. Give a word a
		// branch of its own instead, without evaluating the selector twice.
		l.passes(a.of)
		l.wrap(a.span, asSelector)
		l.edits = append(l.edits, edit{at: l.ts[a.to].to, text: wordBranch})
	}
	for _, b := range bs {
		l.compared(a, b, true)
		if simpleCase && b.numericWith(a) {
			v := l.bare(b.span)
			if v.from == v.to || v.from+2 == v.to && l.ts[v.from+1].is(".") {
				whenColumns = append(whenColumns, l.text(v))
			}
		}
	}
	return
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
		l.choices(a, rows, false)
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
		l.choices(a, values, false)
		return
	}
	l.choices(a, l.split(i+2, to), false)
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
	selector, choices, results := l.caseParts(i)
	if selector.from > selector.to || len(choices) == 0 {
		return
	}
	names := l.choices(l.operand(selector), choices, true)
	// In the reverse spelling (CASE 10 WHEN score ...), another WHEN
	// may still match. Guard only ELSE, and only read plain column names
	// again, never repeat a calculation or subquery.
	if len(names) == 0 || len(results) == 0 {
		return
	}
	last := results[len(results)-1]
	if !l.ts[last.from-1].is("else") {
		return
	}
	l.edits = append(l.edits,
		edit{at: l.ts[last.from].at, text: asElse + "(" + strings.Join(names, ",") + ","},
		edit{at: l.ts[last.to].to, text: ")"})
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
		if b.quoted {
			l.wrap(b.span, asLiteral)
		} else {
			l.wrap(b.span, asKeyValue)
		}
		if !not {
			l.passes(a.of)
			return
		}
		for _, c := range a.of {
			if c.mixed() || c.numericText > 0 {
				l.note("%s: %s counts it too; <> leaves it out%s", c.aboutText(), l.text(span{i, j - 1}), c.castHint())
			}
		}
	}
}
