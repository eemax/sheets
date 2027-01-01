package query

import (
	"bytes"
	"context"
	"database/sql"
	"fmt"
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/work"
)

// NoValue is a cell a query read that has no value.
type NoValue struct {
	Cell string `json:"cell"`
	Is   string `json:"is"` // "unknown", or the error it holds: "#N/A"
	// At is where the result shows it, as [row, column] of its rows from 0; nil where it only
	// had a part in what the result is.
	At *[2]int `json:"at,omitempty"`
}

// Unknown is what NoValue says of a cell whose value nobody knows.
const Unknown = "unknown"

// source is a column of a table as a query finds it.
type source struct {
	t    *Table
	c    Column
	n    int  // its number among those of the query
	used bool // whether the SQL may read it: others are not loaded

	numbers, texts, moments int  // moments: dates and times
	booleans                int  // of the numbers: TRUE and FALSE
	elapsed                 int  // of the numbers: time that counts on
	fractions               int  // of the numbers: those that are not whole
	words                   int  // texts other than dates among dates
	numericText             int  // texts that look like numbers
	qualify                 bool // another table has the same column
	keepTypes               bool // no SQLite affinity between join keys
	dated                   bool
	offset                  bool // text timestamp with a UTC offset
	sought                  *lookupCount
	first                   []string // of the words, for a note
	none                    []noneAt

	kinds map[any]*Kind
}

// noneAt is a cell that has no value, or (is "") one with a value that another of its column
// has as something else: 1 and TRUE, a date and a text that says the same.
type noneAt struct {
	row int
	is  string
}

// looked is what a query is about to read.
type looked struct {
	q       string
	ts      []token
	pair    map[int]int
	read    []*Table
	sources map[*Table][]*source
	list    []*source
	ctes    map[string][]given   // named columns of top-level common table expressions
	literal map[string]bool      // aliases that can give a text literal
	named   map[string][]*source // by the names of columns, and those the SQL gives them
	columns map[string][]*source
	byTable map[string]*Table // names or aliases that stand for just one table
	decides map[*source]bool  // more hangs on it than what one column of the result shows
	several bool              // UNION and the like: a column of the result has more than one source
	saidOf  []string
	edits   []edit
	wrapped map[span]bool
	keys    []sortKey
}

type edit struct {
	at, order int
	cut       int
	text      string
}

func (s *source) mixed() bool { return s.numbers > 0 && s.words > 0 }

// clean tells of a column that holds nothing but numbers.
func (s *source) clean() bool { return s.texts == 0 && s.moments == 0 }

// declared is the type the column has in SQL, which says how SQLite takes its values, with its
// number: a result says of which column it is.
func (s *source) declared() string {
	kind := "BLOB" // as they come
	switch {
	case s.keepTypes:
	case s.numbers == 0 && s.texts+s.moments > 0:
		kind = "TEXT"
	case s.numbers > 0 && s.texts+s.moments == 0:
		kind = "NUMERIC"
	}
	return fmt.Sprintf("%s K%d", kind, s.n)
}

func (l *looked) sourceOf(declared string) *source {
	_, n, ok := strings.Cut(declared, " K")
	if i, err := strconv.Atoi(n); ok && err == nil && i < len(l.list) {
		return l.list[i]
	}
	return nil
}

// mark stands for a cell without a value, in the run that finds where such cells come out.
func (s *source) mark(row int) any {
	i, ok := slices.BinarySearchFunc(s.none, row, func(n noneAt, row int) int { return n.row - row })
	if !ok {
		return nil
	}
	return []byte(fmt.Sprintf("%s%d %d", marking, s.n, i))
}

const marking = "\x00sheets "

// marked is the cell a mark stands for.
func (l *looked) marked(v any) (NoValue, Kind, bool) {
	b, ok := v.([]byte)
	if !ok || !bytes.HasPrefix(b, []byte(marking)) {
		return NoValue{}, Kind{}, false
	}
	var n, i int
	if _, err := fmt.Sscanf(string(b[len(marking):]), "%d %d", &n, &i); err != nil {
		return NoValue{}, Kind{}, false
	}
	s := l.list[n]
	return s.noValue(i), s.kind(s.none[i].row), true
}

func (s *source) noValue(i int) NoValue {
	at := s.none[i]
	return NoValue{Cell: s.cell(at.row), Is: at.is}
}

func (s *source) cell(row int) string {
	sheet := s.t.Sheet
	if s.t.Book != "" {
		sheet = "[" + s.t.Book + "]" + sheet
	}
	return grid.FormatRef(sheet, grid.Range{R1: row, C1: s.c.col, R2: row, C2: s.c.col})
}

// examine looks at what a query reads before SQLite does: what its columns hold, and how the
// SQL uses them.
func examine(ctx context.Context, q string, read []*Table) *looked {
	l := &looked{q: q, ts: tokens(q), read: read, sources: map[*Table][]*source{}, columns: map[string][]*source{},
		named: map[string][]*source{}, decides: map[*source]bool{}, wrapped: map[span]bool{}}
	l.pair = matching(l.ts)
	names, all := map[string]bool{}, false
	for i, t := range l.ts {
		switch {
		case t.kind != 'o':
			names[strings.ToLower(t.low)] = true
			all = all || t.is("natural")
			l.several = l.several || t.is("union", "except", "intersect")
		case t.low == "*":
			_, times := l.before(i - 1)
			all = all || !times && !(i > 1 && l.ts[i-1].is("(") && l.ts[i-2].low == "count")
		}
	}
	column, target := l.soughtKey()
	for _, t := range read {
		for _, c := range t.Columns {
			s := &source{t: t, c: c, n: len(l.list), used: all || names[strings.ToLower(c.Name)]}
			l.list = append(l.list, s)
			l.sources[t] = append(l.sources[t], s)
			k := strings.ToLower(c.Name)
			if k == column {
				s.sought = target
			}
			l.columns[k] = append(l.columns[k], s)
			l.named[k] = append(l.named[k], s)
		}
		t.look(ctx, l.sources[t])
		if ctx.Err() != nil {
			return l
		}
	}
	for _, of := range l.columns {
		for _, c := range of {
			c.qualify = len(of) > 1
			if n := c.sought; n != nil && n.quoted && n.count > 0 && c.texts+c.moments > 0 {
				l.note("%s: quoted keys match text in a mixed column. Numeric cells equal to %g: %d, first at %s. Use an unquoted number to match them", c.said(), n.value, n.count, grid.CellName(n.first, c.c.col))
			}
		}
	}
	if len(l.read) > 1 {
		l.tableNames()
	}
	l.follow()
	l.rewrite()
	return l
}

// look counts what the columns hold.
func (t *Table) look(ctx context.Context, sources []*source) {
	defer t.locked()()
	for _, s := range sources {
		if !s.used {
			continue
		}
		classes := map[class]bool{}
		var days []string // examples of texts that say a date
		nDays := 0
		for _, p := range t.parts {
			for r := p.body.R1; r <= p.body.R2; r++ {
				if r%1024 == 0 && ctx.Err() != nil {
					return
				}
				cell := t.wb.Value(t.sheet, r, s.c.col)
				v := value(t.wb, t.sheet, r, s.c)
				if v != nil {
					classes[t.classOf(r, s.c.col)] = true
				}
				switch v := v.(type) {
				case nil:
					switch {
					case cell == nil:
					case cell.Pending:
						s.none = append(s.none, noneAt{r, Unknown})
					case cell.Kind == grid.Picture:
						s.none = append(s.none, noneAt{r, cell.PictureLabel()})
					case cell.Kind == grid.Error:
						s.none = append(s.none, noneAt{r, cell.Text})
					}
				case string:
					if cell.Kind != grid.Text {
						s.moments++
						continue
					}
					s.texts++
					if !s.offset && input.OffsetTime(v) {
						s.offset = true
					}
					example := func() string {
						return fmt.Sprintf("%s %q", grid.CellName(r, s.c.col), grid.Truncate(v, 20))
					}
					if isMoment(v) {
						s.dated = true
						if nDays++; nDays <= 2 {
							days = append(days, example())
						}
						continue
					}
					if n := numberIn(v); n != nil {
						s.numericText++
						s.sought.see(n, r, false)
					}
					if s.words++; s.words <= 2 {
						s.first = append(s.first, example())
					}
				default:
					s.numbers++
					if cell.Kind == grid.Number {
						s.sought.see(v, r, true)
					} else if cell.Kind == grid.Bool {
						s.booleans++
					}
					if _, whole := v.(int64); !whole {
						s.fractions++
					}
					if cell.Kind == grid.Number && s.c.countsOn(t.wb.FormatOf(cell)) {
						s.elapsed++
					}
				}
			}
		}
		if s.numbers > 0 || s.moments == 0 {
			s.words += nDays
			s.first = append(s.first, days[:min(len(days), max(0, 2-len(s.first)))]...)
		}
		if len(classes) > 1 {
			s.alike()
		}
		sort.Slice(s.none, func(i, j int) bool { return s.none[i].row < s.none[j].row })
	}
}

// class is what a cell is beside its value.
type class struct {
	is      grid.Kind
	format  grid.FormatKind
	elapsed grid.Elapsed
}

func (t *Table) classOf(row, col int) class {
	cell := t.wb.Value(t.sheet, row, col)
	c := class{is: cell.Kind}
	if cell.Kind == grid.Number {
		f := t.wb.FormatOf(cell)
		c.format, c.elapsed = f.Kind, f.Elapsed
	}
	return c
}

// alike notes the cells that only their place tells from others of the column.
func (s *source) alike() {
	t := s.t
	each := func(fn func(row int, v any, is class)) {
		for _, p := range t.parts {
			for r := p.body.R1; r <= p.body.R2; r++ {
				if v := value(t.wb, t.sheet, r, s.c); v != nil {
					fn(r, v, t.classOf(r, s.c.col))
				}
			}
		}
	}
	first, several := map[any]class{}, map[any]bool{}
	each(func(_ int, v any, is class) {
		if was, ok := first[v]; !ok {
			first[v] = is
		} else if was != is {
			several[v] = true
		}
	})
	if len(several) > 0 {
		each(func(row int, v any, _ class) {
			if several[v] {
				s.none = append(s.none, noneAt{row: row})
			}
		})
	}
}

var moment = regexp.MustCompile(`^(\d{4}-\d{2}-\d{2}([ T]\d{2}:\d{2}(:\d{2}(\.\d+)?)?)?|-?\d+:\d{2}(:\d{2}(\.\d+)?)?)$`)

// isMoment tells whether a text looks as a date or a time does in SQL.
func isMoment(s string) bool { return len(s) >= 4 && s[len(s)-1] <= '9' && moment.MatchString(s) }

// name gives the columns a token may name: in quotes too, as SQLite takes it.
func (l *looked) name(i int) []*source {
	if t := l.ts[i]; t.kind == '"' || t.kind == 'w' {
		if i+1 < len(l.ts) && l.ts[i+1].is("(", ".") {
			return nil
		}
		return l.named[t.low]
	}
	return nil
}

// follow finds what names the SQL gives to columns, and which columns do more than come out as
// they are.
func (l *looked) follow() {
	type level struct {
		clause string
		inside bool // of a value, not a table: what is selected there is calculated with
	}
	aliases := map[string][]*source{}
	seen := make([]bool, len(l.ts)) // names that only pass their column on
	give := func(alias string, from, to int) {
		// A cast gives the alias a new kind. Its input still decides
		// the result (and missing cells are traced), but its text no
		// longer comes out under this name.
		if to > 0 && l.ts[to-1].is(")") {
			if open := l.pair[to-1]; open > 0 && l.ts[open-1].is("cast") {
				return
			}
		}
		var of []*source
		for i := from; i < to; i++ {
			of = append(of, l.name(i)...)
		}
		for _, s := range of {
			if !slices.Contains(aliases[alias], s) {
				aliases[alias] = append(aliases[alias], s)
			}
		}
	}
	walk := func(first bool) { // the first time for the names given, which may stand after their use
		at := []level{{}}
		last := 0 // where the value a list is at begins
		for i, t := range l.ts {
			top := &at[len(at)-1]
			prev := token{}
			if i > 0 {
				prev = l.ts[i-1]
			}
			switch {
			case t.is("("):
				table := prev.is("from", "join", "as", "materialized", "(") || prev.is(",") && top.clause == "from" || i == 0
				at = append(at, level{inside: top.inside || !table})
				last = i + 1
			case t.is(")"):
				if len(at) > 1 {
					at = at[:len(at)-1]
				}
			case t.is(","):
				if top.clause == "select" {
					last = i + 1
				}
			case t.is("select", "from", "where", "group", "having", "order", "window", "limit", "on", "using", "values"):
				top.clause = t.low
				last = i + 1
			case t.is("distinct", "all"):
				last = i + 1
			case t.is("natural"):
				for _, s := range l.list {
					l.decides[s] = true
				}
			}
			of := l.name(i)
			if first && top.clause == "select" && t.isName() && i > last {
				end := i
				if prev.is("as") {
					end--
				}
				if _, value := l.before(end - 1); prev.is("as") || value {
					give(t.low, l.selected(last, end), end)
					seen[i] = true
				}
			}
			if first || seen[i] || len(of) == 0 || top.clause != "select" || top.inside {
				continue
			}
			begins := i
			for begins >= 2 && l.ts[begins-1].is(".") {
				begins -= 2
			}
			if begins == last && (i+1 == len(l.ts) || l.ts[i+1].isName() || l.ts[i+1].is(",", "from", "as", ")", ";", "union", "except", "intersect")) {
				seen[i] = true
			}
		}
	}
	walk(true)
	for alias, of := range aliases {
		for _, s := range of {
			if !slices.Contains(l.named[alias], s) {
				l.named[alias] = append(l.named[alias], s)
			}
		}
	}
	l.through(seen)
	walk(false)
	for i := range l.ts {
		if !seen[i] {
			for _, s := range l.name(i) {
				l.decides[s] = true
			}
		}
	}
}

// selected is where the value that ends before a name given to it begins.
func (l *looked) selected(last, end int) int {
	depth := 0
	for i := end - 1; i >= last; i-- {
		switch t := l.ts[i]; {
		case t.is(")"):
			depth++
		case t.is("("):
			depth--
		case depth == 0 && t.is(",", "select"):
			return i + 1
		}
		if depth < 0 {
			return i + 1
		}
	}
	return min(last, end)
}

// what a value in the SQL is
type stands int

const (
	unsure stands = iota
	isNumber
	isText
	isMixed // a column with texts among numbers
	isDays  // a column with texts among dates
	isMoments
)

var numeric = map[string]bool{"sum": true, "avg": true, "total": true, "count": true, "abs": true, "round": true, "length": true, "julianday": true,
	"unixepoch": true, "row_number": true, "rank": true, "dense_rank": true, "ntile": true, "instr": true, "cast": true, "sign": true, "sqrt": true, "power": true,
	"pow": true, "ceil": true, "ceiling": true, "floor": true, "trunc": true, "mod": true, "random": true}

// In a join, a heading may stand for a different kind on each
// side. Use the qualifier where it tells which table a value is of.
// Leave name() itself conservative when tracing missing cells.
func (l *looked) tableNames() {
	l.byTable = map[string]*Table{}
	for i, t := range l.ts {
		if !t.is("from", "join") || i+1 >= len(l.ts) {
			continue
		}
		col := i + 1
		book := ""
		if col+2 < len(l.ts) && l.ts[col+1].is(".") {
			book, col = l.ts[col].low, col+2
		}
		name := l.ts[col].low
		next := col + 1
		if next < len(l.ts) && l.ts[next].is("as") {
			next++
		}
		if next < len(l.ts) && l.ts[next].isName() {
			name = l.ts[next].low
		}
		for _, table := range l.read {
			if !strings.EqualFold(table.Name, l.ts[col].low) || book != "" && !strings.EqualFold(table.Book, book) {
				continue
			}
			if was, ok := l.byTable[name]; ok && was != table {
				l.byTable[name] = nil
			} else {
				l.byTable[name] = table
			}
		}
	}
}

// sortOf tells what stands in a span, and the columns where it is one.
func (l *looked) sortOf(s span) (stands, []*source) {
	switch t := l.ts[s.from]; {
	case s.from == s.to && (t.kind == '0' || t.is("null")):
		return isNumber, nil
	case s.from == s.to && t.kind == '\'':
		return isText, nil
	case t.kind == 'w' && numeric[t.low] && s.from < s.to && l.ts[s.from+1].is("("):
		if t.low == "cast" && s.to > 1 && !castsToNumber(l.ts[s.to-1].low) {
			return unsure, nil
		}
		return isNumber, nil
	}
	if s.from < s.to && !l.ts[s.to-1].is(".") {
		return unsure, nil
	}
	if low := l.ts[s.to].low; low == RowColumn || low == rowID {
		return isNumber, nil
	}
	of := l.name(s.to)
	if len(of) > 1 && s.to >= s.from+2 && l.ts[s.to-1].is(".") {
		if table := l.byTable[l.ts[s.to-2].low]; table != nil {
			for _, c := range of {
				if c.t == table && strings.EqualFold(c.c.Name, l.ts[s.to].low) {
					of = []*source{c}
					break
				}
			}
		}
	}
	if len(of) == 0 {
		return unsure, nil
	}
	numbers, words, texts, moments := 0, 0, 0, 0
	for _, c := range of {
		numbers, words, texts, moments = numbers+c.numbers, words+c.words, texts+c.texts, moments+c.moments
	}
	switch {
	case len(l.columns[l.ts[s.to].low]) == 0 && (words > 0 || moments > 0):
		// a name the SQL gives: what is worked out may be neither
		if numbers > 0 && words > 0 {
			return isMixed, of
		}
		return unsure, of
	case texts+moments == 0:
		return isNumber, of
	case numbers > 0:
		return isMixed, of
	case moments > 0 && texts > 0:
		return isDays, of
	case moments > 0:
		return isMoments, of
	}
	return isText, of
}

func castsToNumber(kind string) bool {
	for _, k := range []string{"int", "real", "num", "floa", "doub", "dec"} {
		if strings.Contains(kind, k) {
			return true
		}
	}
	return false
}

func (l *looked) wrap(s span, fn string) {
	from, to := l.ts[s.from].at, l.ts[s.to].to
	if l.wrapped[s] {
		return // between two operators
	}
	l.wrapped[s] = true
	l.edits = append(l.edits, edit{at: from, order: 1<<30 - (to - from), text: fn + "("}, edit{at: to, order: to - from - 1<<30, text: ")"})
}

func (l *looked) note(format string, args ...any) {
	if s := fmt.Sprintf(format, args...); !slices.Contains(l.saidOf, s) {
		l.saidOf = append(l.saidOf, s)
	}
}

// passes says of columns that their texts have no part in what is calculated.
func (l *looked) passes(of []*source) {
	for _, s := range of {
		if s.numericText > 0 {
			l.note("%s: numeric calculations and comparisons leave text out%s", s.aboutText(), s.castHint())
		} else if s.words > 0 && s.numbers+s.moments > 0 {
			l.note("%s: calculations and comparisons with them leave it out, a sort puts it after them", s.aboutText())
		}
	}
}

func (s *source) aboutText() string {
	what := s.said() + " holds text"
	if s.numbers+s.moments > 0 {
		what += " among its " + s.among()
	}
	examples := strings.Join(s.first, ", ")
	if n := s.words - len(s.first); n > 0 {
		examples += fmt.Sprintf(" and %d more", n)
	}
	if s.numericText > 0 {
		examples += fmt.Sprintf("; text cells: %d, numeric-looking: %d", s.words, s.numericText)
		if n := s.sought; n != nil && !n.quoted && n.count > 0 {
			examples += fmt.Sprintf("; read as %s: %d, first at %s", n.literal, n.count, grid.CellName(n.first, s.c.col))
		}
	}
	return what + " (" + examples + ")"
}

func (s *source) castHint() string {
	if s.numericText == 0 {
		return ""
	}
	return "; CAST(" + s.said() + " AS REAL) includes numeric text (also reads numeric prefixes)"
}

func (s *source) said() string {
	if s.t.Book != "" || s.qualify {
		return s.t.Said() + "." + Quote(s.c.Name)
	}
	return Quote(s.c.Name)
}

// calculated wraps what an operator calculates with.
func (l *looked) calculated(s span) {
	kind, of := l.sortOf(s)
	for _, c := range of {
		if c.moments > 0 && len(l.columns[l.ts[s.to].low]) > 0 {
			l.note("%s holds dates, which are texts in SQL and not calculated with: julianday(%s) is a number of days, date(%s, '+1 day') a date", c.said(), Quote(c.c.Name), Quote(c.c.Name))
		}
	}
	if kind == isNumber {
		return
	}
	l.passes(of)
	l.wrap(s, asNumber)
}

// rewrite has the SQL take texts for no number, and divide as a sheet does.
func (l *looked) rewrite() {
	for i, t := range l.ts {
		switch {
		case t.is("+", "-", "*", "/", "%"):
			left, two := l.before(i - 1)
			if !two && t.is("*", "/", "%") {
				continue
			}
			if two && t.is("/") {
				l.edits = append(l.edits, edit{at: t.at, cut: 1, text: divided})
			}
			if two {
				l.calculated(left)
			}
			if right, ok := l.after(i + 1); ok {
				l.calculated(right)
			}
		case t.is("<", ">", "<=", ">=", "<>", "!=", "=", "=="):
			left, ok := l.leftOperand(i - 1)
			right, ok2 := l.after(l.unsigned(i + 1))
			if ok && ok2 {
				l.compared(l.operand(left), l.operand(right), t.is("<>", "!=", "=", "=="))
			}
		case t.is("in"):
			l.in(i)
		case t.is("using") && i+1 < len(l.ts) && l.ts[i+1].is("("):
			for _, col := range l.split(i+2, l.pair[i+1]) {
				l.matchKeys(l.name(col.from))
			}
		case t.is("natural"):
			for _, c := range l.list {
				l.matchKeys(l.columns[strings.ToLower(c.c.Name)])
			}
		case t.is("case"):
			l.simpleCase(i)
		case t.is("is"):
			l.isTest(i)
		case t.is("between"):
			end := i - 1
			if end >= 0 && l.ts[end].is("not") {
				end--
			}
			left, ok := l.leftOperand(end)
			right, ok2 := l.after(l.unsigned(i + 1))
			if ok && ok2 {
				a := l.operand(left)
				l.compared(a, l.operand(right), false)
				if and := right.to + 1; and < len(l.ts) && l.ts[and].is("and") {
					if high, ok := l.after(l.unsigned(and + 1)); ok {
						l.compared(a, l.operand(high), false)
					}
				}
			}
		case t.is("distinct") && i > 0 && l.ts[i-1].is("select"),
			t.is("intersect", "except"), t.is("union") && i+1 < len(l.ts) && !l.ts[i+1].is("all"):
			l.asKey(i, 0)
		case t.is("order", "group") && i+2 < len(l.ts) && l.ts[i+1].is("by"):
			if t.is("order") {
				l.ordered(i)
			} else {
				l.binned(i)
			}
		case t.is("(") && i > 0:
			l.called(i)
		}
	}
	l.sortEdits()
	l.keyed()
	for _, s := range l.list {
		if s.offset {
			l.note("%s: timestamps with a UTC offset compare and sort by spelling, not by instant. SQL date functions can return NULL (e.g. for +0000). Convert to one UTC format first", s.said())
		}
		if s.used && s.elapsed > 0 && l.decides[s] {
			l.note("%s holds elapsed time, which is a number of days in what SQL calculates: %s*24 is hours", s.said(), Quote(s.c.Name))
		}
		if s.booleans > 0 && s.booleans < s.numbers+s.texts+s.moments && l.decides[s] {
			l.note("%s: SQL takes TRUE as 1 and FALSE as 0; Excel's SUM over cells skips both", s.said())
		}
	}
}

func (l *looked) sortEdits() {
	sort.SliceStable(l.edits, func(i, j int) bool {
		if l.edits[i].at != l.edits[j].at {
			return l.edits[i].at < l.edits[j].at
		}
		return l.edits[i].order < l.edits[j].order
	})
}

func (l *looked) unsigned(i int) int {
	for i < len(l.ts) && l.ts[i].is("-", "+") {
		i++
	}
	return i
}

// called looks after what a function that takes numbers is given.
func (l *looked) called(open int) {
	to, ok := l.pair[open]
	fn := l.ts[open-1]
	from := open + 1
	if !ok || to == from || fn.kind != 'w' {
		return
	}
	if fn.low == "round" {
		l.edits = append(l.edits, edit{at: fn.at, order: 1 << 31, text: ours})
	}
	if l.ts[from].is("distinct", "all") {
		from++
	}
	depth := 0
	several := false
	end := to - 1
	for i := from; i < to; i++ {
		switch t := l.ts[i]; {
		case t.is("(", "case"):
			depth++
		case t.is(")", "end"):
			depth--
		case t.is(",") && depth == 0:
			several = true
		case t.is("order") && depth == 0:
			to, end = i, i-1
		case t.is("as") && depth == 0 && fn.low == "cast":
			end = i - 1
		}
	}
	if end < from || several && fn.low != "max" && fn.low != "min" && fn.low != "round" {
		return
	}
	whole := span{from, end}
	kind, of := l.sortOf(whole)
	switch fn.low {
	case "sum", "avg", "total":
		if kind != isNumber && !l.ts[from].is("*") {
			a := l.operand(whole)
			a.quoted = false // a quoted number is not a number in a sum
			l.number(a)
			for _, c := range of {
				if c.moments > 0 {
					l.note("%s holds dates, which are texts in SQL and not calculated with: julianday(%s) is a number of days", c.said(), Quote(c.c.Name))
				}
			}
		}
	case "cast":
		if castsToNumber(l.ts[end+2].low) && kind != isNumber {
			l.wrap(whole, asLeading)
		}
	case "abs", "round":
		for _, arg := range l.split(from, to) {
			l.passes(l.operand(arg).of)
		}
	case "count":
		for _, c := range of {
			if c.numericText == 0 && (kind != isMixed && kind != isDays || c.words == 0 || c.numbers+c.moments == 0) {
				continue
			}
			alone := l.text(whole) + "+0"
			if kind == isDays {
				alone = "date(" + l.text(whole) + ")"
			}
			if from > open+1 {
				alone = l.ts[open+1].low + " " + alone
			}
			said := l.text(span{open - 1, to})
			l.note("%s, and %s counts it too: COUNT(%s) counts the %s alone%s", c.aboutText(), said, alone, c.among(), c.castHint())
		}
	case "max", "min":
		// Judge a choice by its result, not the columns tested to
		// choose it. In particular COALESCE(text, 0) is text, not 0.
		for _, arg := range l.split(from, to) {
			a := l.operand(arg)
			switch {
			case a.kind == isMixed || a.textNumbers():
				l.number(a)
			case a.kind == isDays:
				l.passes(a.of)
				l.wrap(arg, asDay)
			}
		}
	}
}

// asked is the SQL as SQLite gets it.
func (l *looked) asked() string {
	var out strings.Builder
	done := 0
	for _, e := range l.edits {
		if e.at < done {
			// Malformed SQL can give overlapping operands. Let SQLite diagnose the original text.
			return l.q
		}
		out.WriteString(l.q[done:e.at])
		out.WriteString(e.text)
		done = e.at + e.cut
	}
	return out.String() + l.q[done:]
}

func (l *looked) notes() []string { return l.saidOf }

func (l *looked) lacks() bool {
	return slices.ContainsFunc(l.list, func(s *source) bool { return s.used && len(s.none) > 0 })
}

// lacking finds which cells without a value a result has to do with: those it shows, with
// marks run in their place, and those it hangs on.
func (res *Result) lacking(l *looked, again func() (*Result, error)) {
	marks, err := again()
	work.Poll()
	var shown []NoValue
	exact := map[[2]int]Kind{}
	same := err == nil && len(marks.Rows) == len(res.Rows) && marks.More == res.More
	for r := 0; same && r < len(res.Rows); r++ {
		for c, v := range marks.Rows[r] {
			none, at, is := l.marked(v)
			switch {
			case is && none.Is == "":
				if res.Rows[r][c] == nil {
					same = false
				}
				exact[[2]int{r, c}] = at
			case is && res.Rows[r][c] == nil:
				none.At = &[2]int{r, c}
				shown = append(shown, none)
			case !is && v == res.Rows[r][c]:
			default:
				same = false
			}
		}
	}
	if !same {
		shown = nil
	} else {
		res.exact = exact
	}
	seen := map[string]bool{}
	for _, n := range shown {
		seen[n.Cell] = true
	}
	res.NoValue = shown
	for _, s := range l.list {
		if !s.used || same && !l.decides[s] {
			continue
		}
		for i, none := range s.none {
			if none.is == "" {
				continue
			}
			res.Hangs = true
			if n := s.noValue(i); !seen[n.Cell] {
				res.NoValue = append(res.NoValue, n)
			}
		}
	}
}

// SaysLacking names the cells that have no value.
func (res *Result) SaysLacking() string {
	if len(res.NoValue) == 0 {
		return ""
	}
	var names []string
	for _, n := range res.NoValue[:min(5, len(res.NoValue))] {
		names = append(names, fmt.Sprintf("%s (%s)", n.Cell, n.Is))
	}
	if n := len(res.NoValue) - len(names); n > 0 {
		names = append(names, fmt.Sprintf("%d more", n))
	}
	if len(res.NoValue) == 1 {
		return "one cell this reads has no value: " + names[0]
	}
	return fmt.Sprintf("%d cells this reads have no value: %s", len(res.NoValue), strings.Join(names, ", "))
}

// show has a result as a person is to see it.
func (res *Result) show(l *looked) {
	res.look = l
	if said := res.SaysLacking(); said != "" {
		if res.Hangs {
			said += "; NULL to the SQL, so what it counts, compares or calculates leaves them out"
		}
		res.Notes = append(res.Notes, said)
	}
	res.raw = res.Rows
	copied := false
	for c, s := range res.from {
		if s == nil || s.elapsed == 0 || l.several {
			continue
		}
		if !copied {
			copied = true
			res.Rows = make([][]any, len(res.raw))
			for i, r := range res.raw {
				res.Rows[i] = slices.Clone(r)
			}
		}
		for i, r := range res.Rows {
			days, ok := asFloat(r[c])
			if _, text := r[c].(string); !ok || text {
				continue
			}
			if s.elapsed < s.numbers {
				if k, _, found := res.Kind(i, c); !found || k.Several || !s.c.countsOn(k.Format) {
					continue
				}
			}
			r[c] = grid.ExactTemporal(days, grid.Format{Kind: grid.Time, Elapsed: max(s.c.Elapsed, grid.Hours)}, false)
		}
	}
}

// Kind is what a value of a result is in the sheets it came from.
type Kind struct {
	Is     grid.Kind
	Num    float64
	Format grid.Format
	// Several: the same value stands there as something else too.
	Several bool
}

// Kind tells what a value of a result is, where a cell the SQL read has it: a text or a date,
// TRUE or 1. ok is false where none has. passed tells that the column is one of a table's.
func (res *Result) Kind(row, col int) (k Kind, passed, ok bool) {
	if k, ok := res.exact[[2]int{row, col}]; ok {
		return k, true, true
	}
	v := res.raw[row][col]
	from := []*source{res.from[col]}
	if passed = from[0] != nil && !res.look.several; !passed {
		if from = res.look.list; from == nil {
			return Kind{}, false, false
		}
	}
	for _, s := range from {
		if !s.used {
			continue
		}
		if s.kinds == nil {
			s.keep()
		}
		has := s.kinds[v]
		switch {
		case has == nil:
		case !ok:
			k, ok = *has, true
		case has.Several || has.Is != k.Is || has.Format.Kind != k.Format.Kind || has.Format.Elapsed != k.Format.Elapsed:
			k.Several = true
		}
	}
	return k, passed, ok
}

// Raw is a value as SQL has it.
func (res *Result) Raw(row, col int) any { return res.raw[row][col] }

// Read gives the tables the SQL read.
func (res *Result) Read() []*Table { return res.look.read }

// Elapsed is the unit in which a column of the result counts time: that of the column of a
// table it is, or whose sum, average, least or most.
func (res *Result) Elapsed(col int) grid.Elapsed { return res.look.elapsed(col) }

// Dated tells whether a column the SQL read holds texts that look like dates.
func (res *Result) Dated() bool {
	return slices.ContainsFunc(res.look.list, func(s *source) bool { return s.used && s.dated })
}

func (s *source) kind(row int) Kind {
	defer s.t.locked()()
	return s.kindAt(row)
}

func (s *source) kindAt(row int) Kind {
	cell := s.t.wb.Value(s.t.sheet, row, s.c.col)
	k := Kind{Is: cell.Kind, Num: cell.Num}
	if cell.Kind == grid.Number {
		k.Format = s.t.wb.FormatOf(cell)
	}
	return k
}

func (s *source) keep() {
	t := s.t
	defer t.locked()()
	s.kinds = map[any]*Kind{}
	for _, p := range t.parts {
		for r := p.body.R1; r <= p.body.R2; r++ {
			v := value(t.wb, t.sheet, r, s.c)
			if v == nil {
				continue
			}
			k := s.kindAt(r)
			if was := s.kinds[v]; was == nil {
				s.kinds[v] = &k
			} else if was.Is != k.Is || was.Format.Kind != k.Format.Kind || was.Format.Elapsed != k.Format.Elapsed {
				was.Several = true
			}
		}
	}
}

// markedAgain runs a query again with marks for what has no value.
func (l *looked) markedAgain(ctx context.Context, q string, limit int, tables []*Table, numbers *rowNumbers, shared [][]*Table) (*Result, error) {
	db, err := sql.Open("sqlite", ":memory:")
	if err != nil {
		return nil, err
	}
	defer db.Close()
	db.SetMaxOpenConns(1)
	if err := attach(db, l.read, shared); err != nil {
		return nil, err
	}
	return run(ctx, db, q, limit, l, tables, numbers, true)
}
