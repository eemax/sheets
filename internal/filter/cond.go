package filter

import (
	"cmp"
	"fmt"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// Split parts "Units > 100" into the header it starts with, one of the labels
// (as many as the filter has columns), and the condition. A column may be named by
// its letter too, or its header stand in brackets: [Net = gross] > 5.
func Split(s string, labels []string, first int) (col int, cond string, err error) {
	s = strings.TrimSpace(s)
	best, at := -1, 0
	var twice []string // the columns of that name
	try := func(i int, name string) {
		if len(name) == 0 || len(name) < at || len(s) < len(name) || !strings.EqualFold(s[:len(name)], name) {
			return
		}
		rest := s[len(name):]
		if rest != "" && !strings.ContainsAny(rest[:1], " =<>") {
			return // a longer word
		}
		if len(name) == at && i != best {
			twice = append(twice, grid.ColName(first+i))
			return
		}
		best, at, twice = i, len(name), []string{grid.ColName(first + i)}
	}
	for i, l := range labels {
		l = strings.Join(strings.Fields(l), " ")
		try(i, l)
		try(i, "["+l+"]")
		try(i, l+" ("+grid.ColName(first+i)+")")
	}
	if best < 0 {
		word := s
		if i := strings.IndexAny(s, " =<>"); i > 0 {
			word = s[:i]
		}
		if c, ok := grid.ColIndex(strings.ToUpper(word)); ok && c >= first && c < first+len(labels) {
			best, at = c-first, len(word)
		}
	}
	if best < 0 {
		var have []string
		for i, l := range labels {
			if l == "" {
				l = grid.ColName(first + i)
			}
			have = append(have, l)
		}
		return 0, "", fmt.Errorf("%q starts with no column of the filter; they are: %s", s, strings.Join(have, ", "))
	}
	if len(twice) > 1 {
		name := strings.Trim(s[:at], "[]")
		return 0, "", fmt.Errorf("%d columns are called %s: %s; say which, like '%s (%s)%s'", len(twice), name, strings.Join(twice, ", "), name, twice[0], s[at:])
	}
	return best, strings.TrimSpace(s[at:]), nil
}

const grammar = "a condition is one of: = X, <> X, > X, >= X, < X, <= X (two of them with and, or), between X and Y, in A, B, C, in 2026-03, in March, in Q1, contains X, not contains X, begins with X, ends with X, blank, not blank, top 10, bottom 5, top 10%, above average, below average"

var (
	opAt     = regexp.MustCompile(`(?s)^(<>|>=|<=|=|<|>)\s*(.*)$`)
	topAt    = regexp.MustCompile(`(?i)^(top|bottom)\s+(\d+)\s*(%|percent)?$`)
	joinAt   = regexp.MustCompile(`(?i)\s+(and|or)\s+`)
	betweenA = regexp.MustCompile(`(?is)^between\s+(.+?)\s+and\s+(.+)$`)
	yearAt   = regexp.MustCompile(`^(\d{4})(?:-(\d{2})(?:-(\d{2}))?)?$`)
	dateLike = regexp.MustCompile(`^\d{1,4}[/.]\d{1,2}([/.]\d{2,4})?$`)
	quarterA = regexp.MustCompile(`(?i)^Q([1-4])$`)
	wordsAt  = regexp.MustCompile(`(?is)^(not\s+contains|contains|begins\s+with|ends\s+with)\s+(.+)$`)
)

var months = []string{"January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"}

// month reads the name of a month, whole or its first three letters.
func month(s string) int {
	for i, m := range months {
		if strings.EqualFold(s, m) || strings.EqualFold(s, m[:3]) {
			return i + 1
		}
	}
	return 0
}

// Build makes a column's choice of a condition in words, over its cells: which
// value Excel's list would show for a number depends on them. notes say what is
// not plain from the condition.
func Build(id int, cond string, cells []Cell, d1904 bool) (Column, []string, error) {
	c := Column{ID: id}
	b := builder{cells: cells, d1904: d1904}
	text := strings.TrimSpace(cond)
	low := strings.ToLower(strings.Join(strings.Fields(text), " "))
	switch {
	case low == "":
		return c, nil, fmt.Errorf("no condition; %s", grammar)
	case low == "blank":
		c.Blank = true
		return c, nil, nil
	case low == "not blank":
		c.Tests = []Test{{"<>", " "}}
		return c, nil, nil
	case low == "above average" || low == "below average":
		c.Dynamic = &Dynamic{Type: strings.Replace(low, " a", "A", 1)}
		return c, nil, nil
	case topAt.MatchString(low):
		g := topAt.FindStringSubmatch(low)
		n, _ := strconv.Atoi(g[2])
		if limit := map[bool]int{true: 100, false: 500}[g[3] != ""]; n < 1 || n > limit {
			return c, nil, fmt.Errorf("%s: Excel takes 1 to %d", text, limit)
		}
		c.Top = &Top{N: float64(n), Percent: g[3] != "", Bottom: g[1] == "bottom"}
		return c, nil, nil
	case strings.HasPrefix(low, "in "):
		if err := b.oneNumber(text[3:]); err != nil {
			return c, nil, err
		}
		err := b.list(&c, items(text[3:]))
		return c, b.notes, err
	}
	if g := betweenA.FindStringSubmatch(text); g != nil {
		lo, err := b.value(">=", g[1])
		if err != nil {
			return c, nil, err
		}
		hi, err := b.value("<=", g[2])
		c.Tests, c.And = []Test{{">=", lo}, {"<=", hi}}, true
		return c, b.notes, err
	}
	parts, and, err := tests(text)
	if err != nil {
		return c, nil, err
	}
	c.And = and
	// Equal to one value, or to either of two, is Excel's list of values.
	if !and || len(parts) == 1 {
		if !slices.ContainsFunc(parts, func(p [2]string) bool { return p[0] != "=" || isWild(p[1]) && !quotedText(p[1]) }) {
			var vals []string
			for _, p := range parts {
				vals = append(vals, cmp.Or(p[1], "blank"))
			}
			err := b.list(&c, vals)
			return c, b.notes, err
		}
	}
	for _, p := range parts {
		op, v := p[0], p[1]
		switch op {
		case "contains", "not contains", "begins with", "ends with":
			v = literal(unquote(v))
			switch op {
			case "begins with":
				v += "*"
			case "ends with":
				v = "*" + v
			default:
				v = "*" + v + "*"
			}
			c.Tests = append(c.Tests, Test{map[bool]string{true: "<>", false: "="}[op == "not contains"], v})
			b.textOnly(v)
			continue
		case "=":
			if v == "" {
				return c, nil, unjudged("blank beside another test is not a pair Excel was asked about")
			}
			if isWild(v) && !quotedText(v) {
				b.textOnly(v)
				break
			}
			// Beside another test too Excel compares what cells show.
			var one Column
			if err := b.list(&one, []string{v}); err != nil {
				return c, nil, err
			}
			if len(one.Values) != 1 || len(one.Dates) > 0 || isWild(one.Values[0]) {
				return c, nil, unjudged("= %s beside another test is more than one value in Excel's list, which it cannot hold there", v)
			}
			v = one.Values[0]
		default:
			if v == "" {
				b.textBlank()
				v = " " // not blank
				break
			}
			quoted := quotedText(v)
			if v, err = b.value(op, v); err != nil {
				return c, nil, err
			}
			if quoted && op == "<>" { // that text, as under =
				v = literal(v)
			}
		}
		c.Tests = append(c.Tests, Test{op, v})
	}
	return c, b.notes, nil
}

// Join puts a second condition on a column beside the first: both are to hold.
func Join(a, b Column) (Column, error) {
	if len(a.Tests) == 1 && len(b.Tests) == 1 {
		a.Tests, a.And = append(slices.Clone(a.Tests), b.Tests[0]), true
		return a, nil
	}
	return a, fmt.Errorf("Excel holds one choice for a column: one list of values, or two comparisons at most")
}

type builder struct {
	cells []Cell
	d1904 bool
	notes []string
}

func (b *builder) note(format string, args ...any) {
	b.notes = append(b.notes, fmt.Sprintf(format, args...))
}

// literal is a pattern that a text alone meets.
func literal(s string) string { return strings.NewReplacer("~", "~~", "*", "~*", "?", "~?").Replace(s) }

func quotedText(s string) bool { return len(s) > 1 && s[0] == '"' && s[len(s)-1] == '"' }

func unquote(s string) string {
	s = strings.TrimSpace(s)
	if quotedText(s) {
		return strings.ReplaceAll(s[1:len(s)-1], `""`, `"`)
	}
	return s
}

var groupedAt = regexp.MustCompile(`(?:^|[ ,])(\d{1,3}(?:,\d{3})+(?:\.\d+)?)(?:$|[ ,])`)

// oneNumber refuses a list like 1,234.5 where the column holds that number: it
// may be the one value meant, or two.
func (b *builder) oneNumber(s string) error {
	for _, g := range groupedAt.FindAllStringSubmatch(quotedAt.ReplaceAllString(s, `"`), -1) {
		plain := strings.ReplaceAll(g[1], ",", "")
		n, err := strconv.ParseFloat(plain, 64)
		if err == nil && slices.ContainsFunc(b.cells, func(c Cell) bool { return c.Kind == grid.Number && Same(c.Num, n) }) {
			return fmt.Errorf("in %s: %s is one number or a list; write %s for the number, or a space after each comma for the list", s, g[1], plain)
		}
	}
	return nil
}

// quotesAt is a value in quotes, "" standing for one in it.
var quotesAt = regexp.MustCompile(`(?:^|[\s=<>])("(?:[^"]|"")*")`)

var quotedAt = regexp.MustCompile(`"[^"]*"`)

// items parts a list at its commas, but those in quotes.
func items(s string) []string {
	var out []string
	start, in := 0, false
	for i := 0; i < len(s); i++ {
		switch {
		case s[i] == '"':
			in = !in
		case s[i] == ',' && !in:
			out = append(out, strings.TrimSpace(s[start:i]))
			start = i + 1
		}
	}
	return slices.DeleteFunc(append(out, strings.TrimSpace(s[start:])), func(s string) bool { return s == "" })
}

// tests parts "> 5 and <= 9" into its one or two tests.
func tests(s string) (parts [][2]string, and bool, err error) {
	read := func(s string) ([2]string, bool) {
		s = strings.TrimSpace(s)
		switch strings.ToLower(strings.Join(strings.Fields(s), " ")) { // beside another test
		case "blank":
			return [2]string{"=", ""}, true
		case "not blank":
			return [2]string{"<>", ""}, true
		}
		if g := opAt.FindStringSubmatch(s); g != nil {
			v := strings.TrimSpace(g[2])
			if (g[1] == "=" || g[1] == "<>") && strings.EqualFold(v, "blank") {
				v = ""
			}
			return [2]string{g[1], v}, true
		}
		if g := wordsAt.FindStringSubmatch(s); g != nil {
			return [2]string{strings.ToLower(strings.Join(strings.Fields(g[1]), " ")), strings.TrimSpace(g[2])}, true
		}
		return [2]string{}, false
	}
	nothing := func(p [2]string, s string) bool {
		w := strings.Fields(s)
		return p[1] == "" && !strings.EqualFold(strings.TrimLeft(w[len(w)-1], "=<>"), "blank")
	}
	// "= Salt and pepper" is one value: it parts only where a test follows.
	quoted := quotesAt.FindAllStringSubmatchIndex(s, -1)
	for _, at := range joinAt.FindAllStringSubmatchIndex(s, -1) {
		if slices.ContainsFunc(quoted, func(q []int) bool { return q[2] < at[2] && at[3] < q[3] }) {
			continue // it is in a value
		}
		a, ok1 := read(s[:at[0]])
		b, ok2 := read(s[at[1]:])
		if !ok1 || !ok2 {
			continue
		}
		for _, more := range joinAt.FindAllStringIndex(s[at[1]:], -1) {
			if _, third := read(s[at[1]+more[1]:]); third {
				return nil, false, fmt.Errorf("%s: Excel takes two tests on a column at most; for several values: in A, B, C", s)
			}
		}
		for i, p := range [][2]string{a, b} {
			if nothing(p, []string{s[:at[0]], s[at[1]:]}[i]) {
				return nil, false, fmt.Errorf("%q needs a value to compare with (e.g. > 10). To test for empty cells use blank or not blank", s)
			}
		}
		parts, and = [][2]string{a, b}, strings.EqualFold(s[at[2]:at[3]], "and")
		break
	}
	if parts == nil {
		one, ok := read(s)
		if !ok {
			return nil, false, fmt.Errorf("cannot read the condition %q; %s", s, grammar)
		}
		if nothing(one, s) {
			return nil, false, fmt.Errorf("%q needs a value to compare with (e.g. > 10). To test for empty cells use blank or not blank", s)
		}
		parts = [][2]string{one}
	}
	return parts, and, nil
}

// numberOf reads a number, a date or a percentage, as set does.
func (b *builder) numberOf(s string) (float64, input.Value, bool) {
	if quotedText(s) {
		return 0, input.Value{}, false
	}
	v := input.Parse(strings.TrimSpace(s), false)
	if v.Kind != grid.Number {
		return 0, v, false
	}
	n := v.Num
	if b.d1904 && (v.Fmt.Kind == grid.Date || v.Fmt.Kind == grid.DateTime) {
		n -= 1462
	}
	return n, v, true
}

// textBlank notes cells that hold the text blank, where the word was read as the empty ones.
func (b *builder) textBlank() {
	n := 0
	for _, c := range b.cells {
		if strings.EqualFold(trimmed(c.Shown), "blank") {
			n++
		}
	}
	if n > 0 {
		b.note(`blank is the empty cells; %s %s the text blank, which is written "blank"`, count(n, "cell"), map[bool]string{true: "shows", false: "show"}[n == 1])
	}
}

// value is what a comparison's value is in the file.
func (b *builder) value(op, s string) (string, error) {
	n, v, ok := b.numberOf(s)
	texts, nums, later := 0, 0, 0
	for _, c := range b.cells {
		switch c.Kind {
		case grid.Text:
			if !c.blank() {
				texts++
			}
		case grid.Number:
			nums++
			if ok && n == float64(int(n)) && c.Num > n && c.Num < n+1 {
				later++
			}
		}
	}
	if !ok {
		s = unquote(s)
		if op != "<>" && nums > 0 && texts == 0 {
			return "", fmt.Errorf("%s %s compares with a text, and the column holds numbers; dates are written 2026-03-31", op, s)
		}
		if dateLike.MatchString(s) {
			return "", fmt.Errorf("%s %s: which is the month cannot be told; dates are written 2026-03-31", op, s)
		}
		if yearAt.MatchString(s) && op != "<>" {
			return "", fmt.Errorf("%s %s: write the whole date, like %s-01", op, s, s)
		}
		return s, nil
	}
	if op != "<>" && texts > 0 {
		b.note("%s of the column %s text, which %s compares with no number", count(texts, "cell"), map[bool]string{true: "holds", false: "hold"}[texts == 1], op)
	}
	if v.Fmt.Kind == grid.Date && (op == "<=" || op == "<>") && later > 0 {
		b.note("%s later that day (a date with a time) %s after %s to Excel: < the next day takes the whole day in", count(later, "cell"), map[bool]string{true: "is", false: "are"}[later == 1], strings.TrimSpace(s))
	}
	return number(n), nil
}

func count(n int, what string) string {
	if n != 1 {
		what += "s"
	}
	return fmt.Sprintf("%d %s", n, what)
}

// textOnly notes numbers a test on text passes over.
func (b *builder) textOnly(pattern string) {
	n := 0
	for _, c := range b.cells {
		if c.Kind == grid.Number {
			n++
		}
	}
	if n > 0 {
		b.note("%s of the column %s a number or a date, which Excel's text conditions never match", count(n, "cell"), map[bool]string{true: "holds", false: "hold"}[n == 1])
	}
}

// list chooses values as a person ticks them: Excel's list holds what the
// cells show, and dates by year, month and day.
func (b *builder) list(c *Column, vals []string) error {
	if len(vals) == 0 {
		return fmt.Errorf("in: name the values, like in North, South")
	}
	dated := 0
	for _, x := range b.cells {
		if x.Dated {
			dated++
		}
	}
	all := kindsOf(b.near(vals))
	if len(vals) == 1 && dated > 0 && !quotedText(vals[0]) {
		m := month(vals[0])
		if g := quarterA.FindStringSubmatch(vals[0]); g != nil {
			c.Dynamic = &Dynamic{Type: "Q" + g[1]}
			return nil
		} else if m > 0 && !all.shown.has(vals[0]) {
			c.Dynamic = &Dynamic{Type: "M" + strconv.Itoa(m)}
			return nil
		}
	}
	var in textIndex // c.Values
	var missing []string
	for _, v := range vals {
		if strings.EqualFold(v, "blank") { // in quotes it is that text
			b.textBlank()
			c.Blank = true
			continue
		}
		found := false
		if d, ok := datesIn(v); ok && all.dates[d] {
			c.Dates, found = append(c.Dates, d), true
		}
		// What the cells that hold the number show, or that very text.
		n, _, isNum := b.numberOf(v)
		want := trimmed(unquote(v))
		here := all.shown.like(want)
		var alike []int // the cells that hold the number
		if isNum {
			alike = all.nums[digits(n)]
			here = append(here, alike...)
			slices.Sort(here)
		}
		for _, i := range slices.Compact(here) {
			x := all.cells[i]
			if found && x.Dated {
				continue
			}
			if s := trimmed(x.Shown); !in.has(s) {
				in.add(s, 0)
				c.Values = append(c.Values, s)
			}
			found = true
		}
		if isNum && found {
			var others []int // that show as one of those does
			for _, i := range alike {
				for _, k := range all.shown.like(all.cells[i].Shown) {
					if x := all.cells[k]; x.Kind == grid.Number && !x.Dated && !Same(x.Num, n) && x.Shown == all.cells[i].Shown && in.has(x.Shown) {
						others = append(others, k)
					}
				}
			}
			slices.Sort(others)
			var beside []string
			for _, k := range slices.Compact(others) {
				if s := grid.ShowNumber(all.cells[k].Num); !slices.Contains(beside, s) {
					beside = append(beside, s)
				}
			}
			if len(beside) > 0 {
				b.note("Excel's list goes by what cells show: %s shows as %s too, and is let through", strings.Join(beside[:min(len(beside), 3)], ", "), v)
			}
		}
		if !found {
			missing = append(missing, v)
		}
	}
	if len(missing) == 0 {
		return nil
	}
	if len(missing) == len(vals) {
		return fmt.Errorf("no cell of the column shows %s; it shows %s", strings.Join(missing, " or "), b.sample())
	}
	b.note("no cell shows %s", strings.Join(missing, " or "))
	return nil
}

// datesIn reads 2026, 2026-03 or 2026-03-05.
func datesIn(v string) (Dates, bool) {
	g := yearAt.FindStringSubmatch(v)
	if g == nil {
		return Dates{}, false
	}
	d := Dates{Unit: "year"}
	for i, p := range g[1:] {
		if p != "" {
			d.Parts[i], _ = strconv.Atoi(p)
			d.Unit = units[i]
		}
	}
	return d, true
}

// near are the cells that values of a list may be about, or that show what one of
// those does; of a large column mostly few.
func (b *builder) near(vals []string) []Cell {
	var texts textIndex
	var dates dateIndex
	nums := map[string]bool{}
	for i, v := range vals {
		texts.add(unquote(v), i)
		if n, _, ok := b.numberOf(v); ok {
			nums[digits(n)] = true
		}
		if d, ok := datesIn(v); ok {
			dates.add(d)
		}
	}
	in := make([]bool, len(b.cells))
	_ = inParts(len(in), func(from, to int) error {
		for i := from; i < to; i++ {
			c := &b.cells[i]
			in[i] = !c.blank() && (len(nums) > 0 && c.Kind == grid.Number && nums[digits(c.Num)] || c.Dated && dates.has(c.When) || texts.has(c.Shown))
		}
		return nil
	})
	show := map[string]bool{}
	for i, yes := range in {
		if yes {
			show[b.cells[i].Shown] = true
		}
	}
	var out []Cell
	for i, c := range b.cells {
		if in[i] || len(nums) > 0 && show[c.Shown] {
			out = append(out, c)
		}
	}
	return out
}

// sample lists the first few values a column shows.
func (b *builder) sample() string {
	var out []string
	more := 0
	for _, c := range b.cells {
		s := trimmed(c.Shown)
		if s == "" || slices.Contains(out, s) {
			continue
		}
		if len(out) == 8 {
			more++
			continue
		}
		out = append(out, s)
	}
	if len(out) == 0 {
		return "nothing"
	}
	s := strings.Join(out, ", ")
	if more > 0 {
		s += ", …"
	}
	return s
}

// value writes a file's number for people: a date where the column holds dates.
func shownValue(v string, dated, d1904 bool) string {
	n, err := strconv.ParseFloat(v, 64)
	if err != nil {
		return v
	}
	if dated && n >= 1 && n < 2958466 {
		return grid.FormatTemporal(n, grid.Format{Kind: grid.DateTime}, d1904)
	}
	return grid.ShowNumber(n)
}

// Words say a column's choice, as Build reads it, but for a long list, of which they
// say how many more values it has. dated tells that the column holds dates.
func (c *Column) Words(dated, d1904 bool) string { return c.words(dated, d1904, 8, false) }

// words has the first most values of a list, all where that is 0, and those in quotes
// where a condition would read them otherwise, or with quoted all of them.
func (c *Column) words(dated, d1904 bool, most int, quoted bool) string {
	switch {
	case c.Other != "":
		return "by " + c.Other
	case c.Top != nil:
		s := map[bool]string{true: "bottom ", false: "top "}[c.Top.Bottom] + number(c.Top.N)
		if c.Top.Percent {
			s += "%"
		}
		return s
	case c.Dynamic != nil:
		return c.Dynamic.Words()
	case len(c.Tests) == 2 && c.And && c.Tests[0].Op == ">=" && c.Tests[1].Op == "<=":
		return "between " + shownValue(c.Tests[0].Val, dated, d1904) + " and " + shownValue(c.Tests[1].Val, dated, d1904)
	case len(c.Tests) > 0:
		var out []string
		for _, t := range c.Tests {
			out = append(out, t.words(dated, d1904, quoted))
		}
		return strings.Join(out, map[bool]string{true: " and ", false: " or "}[c.And])
	}
	var out []string
	for _, v := range c.Values {
		if quoted || strings.ContainsAny(v, `,"*?`) || strings.EqualFold(v, "blank") {
			v = `"` + strings.ReplaceAll(v, `"`, `""`) + `"`
		}
		out = append(out, v)
	}
	for _, d := range c.Dates {
		s := fmt.Sprintf("%04d", d.Parts[0])
		for i, f := range []string{"", "-%02d", "-%02d", " %02d", ":%02d", ":%02d"} {
			if i > 0 && slices.Index(units, d.Unit) >= i {
				s += fmt.Sprintf(f, d.Parts[i])
			}
		}
		out = append(out, s)
	}
	if c.Blank {
		out = append(out, "blank")
	}
	switch {
	case len(out) == 1 && c.Blank:
		return "blank"
	case len(out) == 1 && len(c.Dates) == 0:
		return "= " + out[0]
	}
	if most > 0 && len(out) > most {
		out = append(out[:most], fmt.Sprintf("… (%d more)", len(out)-most))
	}
	return "in " + strings.Join(out, ", ")
}

// words has the text in quotes where that is asked, for one that would be read
// otherwise without: a number, a condition, a space at its end.
func (t Test) words(dated, d1904, quoted bool) string {
	if t.Op == "<>" && trimmed(t.Val) == "" {
		return "not blank"
	}
	inner := strings.TrimSuffix(strings.TrimPrefix(t.Val, "*"), "*")
	plain := !strings.ContainsAny(strings.NewReplacer("~~", "", "~*", "", "~?", "").Replace(inner), "*?") && inner != "" && !strings.HasSuffix(inner, "~")
	text := strings.NewReplacer("~~", "~", "~*", "*", "~?", "?").Replace(inner)
	starts, ends := strings.HasPrefix(t.Val, "*"), strings.HasSuffix(t.Val, "*") && len(t.Val) > 1
	if quoted || !starts && !ends && strings.EqualFold(text, "blank") {
		text, quoted = `"`+strings.ReplaceAll(text, `"`, `""`)+`"`, true
	}
	switch {
	case plain && starts && ends && t.Op == "=":
		return "contains " + text
	case plain && starts && ends && t.Op == "<>":
		return "not contains " + text
	case plain && ends && t.Op == "=":
		return "begins with " + text
	case plain && starts && t.Op == "=":
		return "ends with " + text
	case plain && quoted && !starts && !ends:
		return t.Op + " " + text
	}
	return t.Op + " " + shownValue(t.Val, dated, d1904)
}

// Words say what Excel works out.
func (d *Dynamic) Words() string {
	switch {
	case d.Type == "aboveAverage":
		return "above average"
	case d.Type == "belowAverage":
		return "below average"
	case len(d.Type) > 1 && d.Type[0] == 'M':
		if m, err := strconv.Atoi(d.Type[1:]); err == nil && m >= 1 && m <= 12 {
			return "in " + months[m-1]
		}
	case len(d.Type) == 2 && d.Type[0] == 'Q':
		return "in " + d.Type
	}
	var b strings.Builder // thisMonth, yearToDate
	for _, r := range d.Type {
		if r >= 'A' && r <= 'Z' {
			b.WriteByte(' ')
			r += 'a' - 'A'
		}
		b.WriteRune(r)
	}
	return b.String()
}
