// Package query runs SQL over the tables of a workbook, using an embedded
// SQLite (pure Go, so sheets stays a single binary).
package query

import (
	"cmp"
	"context"
	"database/sql"
	"errors"
	"fmt"
	"math"
	"reflect"
	"regexp"
	"slices"
	"sort"
	"strings"
	"sync"
	"time"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/work"
	"modernc.org/sqlite"
	sqlite3 "modernc.org/sqlite/lib"
)

// Table is a block of a sheet exposed to SQL.
type Table struct {
	// Book is the name its workbook goes by, where a query reads several: the
	// table is prices.List then. "" for the only one.
	Book  string `json:"book,omitempty"`
	Name  string `json:"name"`
	Sheet string `json:"sheet"`
	Range string `json:"range"` // the whole table, header included
	Rows  int    `json:"rows"`
	Total bool   `json:"total_row_excluded,omitempty"`
	// Sections are the headings of a report's sections, when the table
	// runs on in blocks under its header; a _section column names each
	// record's.
	Sections []string `json:"sections,omitempty"`
	Pivots   []string `json:"pivot_tables,omitempty"`
	Columns  []Column `json:"columns"`

	wb       *grid.Workbook
	lock     sync.Locker // held while its cells are read; nil for none
	sheet    *grid.Sheet
	parts    []part // the blocks of data rows, the table's own first
	header   int
	totals   []int      // rows left out, as totals
	inferred grid.Range // extent through the last section, only for a plain table
}

// part is a block of a table's data rows, under its section heading.
type part struct {
	body    grid.Range
	heading string
}

// Body is the data rows of the table's first block (header and total row
// excluded).
func (t *Table) Body() grid.Range { return t.parts[0].body }

// HeaderRow is the row holding the column labels.
func (t *Table) HeaderRow() int { return t.header }

// Index is the sheet column a table column comes from.
func (c Column) Index() int { return c.col }

// Column is one SQL column of a table.
type Column struct {
	Name   string `json:"name"`
	Type   string `json:"type"` // INTEGER, REAL, TEXT, or "" for mixed values
	Kind   string `json:"kind"` // what the cells hold: integer, currency, date, ...
	Symbol string `json:"symbol,omitempty"`
	// Elapsed: time that counts on past a day, as 36:00. In SQL a number of days.
	Elapsed grid.Elapsed `json:"elapsed,omitempty"`
	col     int
}

// RowColumn holds the sheet row of each record; SectionColumn the heading
// of its section, in reports laid out in sections.
const (
	RowColumn     = "_row"
	SectionColumn = "_section"
)

// Extra defines a table by range, for blocks sheets does not detect as
// tables. The first row of the range is the header.
type Extra struct {
	Name  string
	Sheet string
	Range grid.Range
}

// Tables lists the tables of a workbook: every detected table, named after
// its Excel table, or its sheet ("Sheet", then "Sheet_2", ...).
func Tables(wb *grid.Workbook, extras []Extra) ([]*Table, error) {
	var out []*Table
	used := map[string]bool{}
	unique := func(name string) string {
		n := name
		for i := 2; used[strings.ToLower(n)]; i++ {
			n = fmt.Sprintf("%s_%d", name, i)
		}
		used[strings.ToLower(n)] = true
		return n
	}
	for _, e := range extras {
		s := wb.Sheet(e.Sheet)
		if s == nil {
			return nil, fmt.Errorf("--table %s: sheet %q not found (sheets: %s)", e.Name, e.Sheet, strings.Join(wb.SheetNames(), ", "))
		}
		if e.Range.Rows() < 1 {
			return nil, fmt.Errorf("--table %s: range %s is empty", e.Name, e.Range)
		}
		reg := analyze.Region{Range: e.Range, HeaderRow: e.Range.R1, Body: grid.Range{R1: e.Range.R1 + 1, C1: e.Range.C1, R2: e.Range.R2, C2: e.Range.C2}}
		if strings.ContainsAny(e.Name, "\"") || e.Name == "" {
			return nil, fmt.Errorf("--table %q: give a plain name", e.Name)
		}
		out = append(out, build(wb, s, reg, unique(e.Name)))
	}
	for _, s := range wb.Sheets {
		n := 0
		regs := analyze.Regions(wb, s)
		for i, reg := range regs {
			if !reg.IsTable() {
				continue
			}
			name := s.Name
			if t := s.TableAt(reg.Range); t != nil {
				name = t.Name
			} else if n > 0 {
				name = fmt.Sprintf("%s_%d", s.Name, n+1)
			}
			n++
			// The sections carrying the table on below it.
			var more []analyze.Region
			for _, c := range regs[i+1:] {
				if c.Continues == reg.HeaderRow && c.Range.C1 == reg.Range.C1 {
					more = append(more, c)
				}
			}
			t := build(wb, s, reg, unique(name), more...)
			if s.TableAt(reg.Range) == nil {
				t.inferred = reg.Range
				for _, section := range more {
					t.inferred = t.inferred.Union(section.Range)
				}
			}
			out = append(out, t)
		}
	}
	return out, nil
}

func build(wb *grid.Workbook, s *grid.Sheet, reg analyze.Region, name string, more ...analyze.Region) *Table {
	t := &Table{Name: name, Sheet: s.Name, Range: reg.Range.String(), Total: reg.TotalRow > 0, wb: wb, sheet: s, header: reg.HeaderRow}
	whole := reg.Range
	for _, r := range append([]analyze.Region{reg}, more...) {
		whole = whole.Union(r.Range)
		if r.TotalRow > 0 {
			t.totals = append(t.totals, r.TotalRow)
		}
		t.Total = t.Total || r.TotalRow > 0
		if r.Body.Empty() {
			continue // a grand total
		}
		p := part{body: r.Body, heading: analyze.HeadingText(s, r)}
		t.parts = append(t.parts, p)
		t.Rows += r.Body.Rows()
		if p.heading != "" {
			t.Sections = append(t.Sections, p.heading)
		}
	}
	t.Range = whole.String()
	for _, p := range s.Pivots {
		if !p.Range.Intersect(whole).Empty() {
			t.Pivots = append(t.Pivots, p.Name+" ("+grid.FormatRef(s.Name, p.Range)+")")
		}
	}
	if len(t.Sections) == 0 {
		t.Sections = nil
	}
	cols := analyze.Profile(wb, s, reg)
	seen := map[string]bool{strings.ToLower(RowColumn): true, strings.ToLower(SectionColumn): t.Sections != nil}
	for _, c := range cols {
		base := strings.TrimSpace(c.Header)
		if base == "" {
			base = grid.ColName(c.Col)
		}
		label := base
		for i := 2; seen[strings.ToLower(label)]; i++ {
			label = fmt.Sprintf("%s_%d", base, i)
		}
		seen[strings.ToLower(label)] = true
		col := Column{Name: label, Kind: c.Type, Symbol: c.Symbol, Elapsed: c.Elapsed, col: c.Col}
		switch c.Type {
		case "integer", "bool":
			col.Type = "INTEGER"
		case "decimal", "currency", "percent":
			col.Type = "REAL"
		case "date", "datetime", "time", "text":
			col.Type = "TEXT"
		}
		if c.Elapsed != grid.NotElapsed {
			col.Type = "REAL"
		}
		if col.Kind == "" {
			col.Kind = "empty"
		}
		t.Columns = append(t.Columns, col)
	}
	return t
}

// Quote quotes an SQL identifier when it needs it.
func Quote(name string) string {
	plain := name != "" && !(name[0] >= '0' && name[0] <= '9')
	for _, r := range name {
		if !(r == '_' || r >= 'a' && r <= 'z' || r >= 'A' && r <= 'Z' || r >= '0' && r <= '9') {
			plain = false
			break
		}
	}
	if plain && !reserved[strings.ToUpper(name)] {
		return name
	}
	return `"` + strings.ReplaceAll(name, `"`, `""`) + `"`
}

var reserved = map[string]bool{}

func init() {
	for _, w := range strings.Fields(`ADD ALL ALTER AND AS ASC BETWEEN BY CASE CHECK COLLATE COLUMN CREATE CROSS
		CURRENT_DATE CURRENT_TIME CURRENT_TIMESTAMP DEFAULT DELETE DESC DISTINCT DROP ELSE END ESCAPE EXCEPT
		EXISTS FROM FULL GLOB GROUP HAVING IN INDEX INNER INSERT INTERSECT INTO IS ISNULL JOIN KEY LEFT LIKE
		LIMIT MATCH NATURAL NOT NOTNULL NULL OFFSET ON OR ORDER OUTER PRIMARY REFERENCES REGEXP RIGHT ROW
		ROWS SELECT SET TABLE THEN TO UNION UNIQUE UPDATE USING VALUES WHEN WHERE WINDOW WITH`) {
		reserved[w] = true
	}
}

// Result holds the rows a query returned.
type Result struct {
	Columns []string `json:"columns"`
	Rows    [][]any  `json:"rows"`
	More    int      `json:"more,omitempty"` // rows beyond the limit
	// NoValue are the cells the SQL read that have none.
	NoValue []NoValue `json:"no_value,omitempty"`
	// Notes tell what the SQL took in that a person does not see.
	Notes []string `json:"notes,omitempty"`

	// Hangs tells that more hangs on cells without a value than what is shown in their place.
	Hangs bool `json:"-"`

	from []*source // of each column, where it is a table's as it stands
	raw  [][]any   // the rows as SQL has them
	look *looked
	// exact is what a value is where its text alone does not tell, by its place.
	exact map[[2]int]Kind
}

// hidden says of a table a query reads that it is filtered: its hidden rows are
// read with the rest.
func (t *Table) hidden() []string {
	var out []string
	if t.sheet != nil && len(t.parts) > 0 {
		body := t.parts[0].body
		h := filter.HidingOf(t.wb, t.sheet).Within(body.R1, body.R2)
		for _, on := range h.By {
			n := filter.CountRuns(on.Hidden)
			if n == 0 {
				continue
			}
			rows := map[bool]string{true: "row", false: fmt.Sprintf("%d rows", n)}[n == 1]
			if on.Rows().Intersect(body).Empty() {
				out = append(out, fmt.Sprintf("the filter on %s (%s) hides %s of %s too: read all the same, unless the WHERE leaves %s out", on.Name(), on.Words(), map[bool]string{true: "a row", false: rows}[n == 1], t.Said(), map[bool]string{true: "it", false: "them"}[n == 1]))
				continue
			}
			out = append(out, fmt.Sprintf("%s is filtered (%s): the %s it hides %s read too, unless the WHERE leaves %s out", t.Said(), on.Words(), rows, map[bool]string{true: "is", false: "are"}[n == 1], map[bool]string{true: "it", false: "them"}[n == 1]))
		}
	}
	return out
}

// named is a name in SQL, or what could be one, and the one before it with a dot
// between, both in lower case. of: a dot comes after it too, so it says whose the next is.
type named struct {
	before, name string
	of           bool
}

// namesIn are the names a query holds: words, and what stands in quotes, 'these' too,
// which SQLite takes for a name where one has to stand. Comments hold none.
func namesIn(q string) []named {
	var out []named
	last, dot := "", false // the name just before, and whether a dot came after it
	eachToken(q, func(_ int, name string, _ bool, c byte) {
		switch {
		case c == '.':
			if dot = last != ""; dot {
				out[len(out)-1].of = true
			}
		case c != 0:
			last, dot = "", false
		default:
			n := named{name: strings.ToLower(name)}
			if dot {
				n.before = last
			}
			out = append(out, n)
			last, dot = n.name, false
		}
	})
	return out
}

// eachToken gives what SQL is made of but for blanks and comments: names, in quotes or
// not, and with c other characters one by one, each with where it begins.
func eachToken(q string, fn func(at int, name string, quoted bool, c byte)) {
	eachTokenTo(q, func(at, _ int, name string, quoted bool, c byte) { fn(at, name, quoted, c) })
}

// eachTokenTo tells where each ends too.
func eachTokenTo(q string, fn func(at, to int, name string, quoted bool, c byte)) {
	for i := 0; i < len(q); {
		c := q[i]
		skip := func(end string, from int) int { // to after what ends it
			if n := strings.Index(q[from:], end); n >= 0 {
				return from + n + len(end)
			}
			return len(q)
		}
		switch {
		case strings.HasPrefix(q[i:], "--"):
			i = skip("\n", i+2)
		case strings.HasPrefix(q[i:], "/*"):
			i = skip("*/", i+2)
		case strings.IndexByte(" \t\r\n\f", c) >= 0:
			i++
		case c == '[':
			end := skip("]", i+1)
			fn(i, end, strings.TrimSuffix(q[i+1:end], "]"), true, 0)
			i = end
		case c == '"' || c == '`' || c == '\'':
			var name strings.Builder
			from := i
			for i++; i < len(q); i++ {
				if q[i] == c {
					if i+1 == len(q) || q[i+1] != c {
						break
					}
					i++ // a doubled quote is one of the name
				}
				name.WriteByte(q[i])
			}
			i++
			fn(from, min(i, len(q)), name.String(), true, 0)
		case inName(c):
			from := i
			for i < len(q) && inName(q[i]) {
				i++
			}
			fn(from, i, q[from:i], false, 0)
		default:
			i++
			fn(i-1, i, "", false, c)
		}
	}
}

func inName(c byte) bool {
	return c == '_' || c == '$' || c >= 0x80 || c >= '0' && c <= '9' || c >= 'a' && c <= 'z' || c >= 'A' && c <= 'Z'
}

// Said is the table as SQL names it.
func (t *Table) Said() string {
	if t.Book == "" {
		return Quote(t.Name)
	}
	return Quote(t.Book) + "." + Quote(t.Name)
}

// locked has the table's workbook to itself until what it returns is called.
func (t *Table) locked() (done func()) {
	if t.lock == nil {
		return func() {}
	}
	t.lock.Lock()
	return t.lock.Unlock
}

// Taken tells whether SQL itself has a use for a name, so that no workbook can go by it.
func Taken(name string) bool {
	return strings.EqualFold(name, "main") || strings.EqualFold(name, "temp")
}

// Name gives the tables of a workbook the name it goes by among others. lock, if
// any, is held while its cells are read.
func Name(name string, tables []*Table, lock sync.Locker) error {
	switch {
	case strings.TrimSpace(name) == "" || strings.ContainsRune(name, 0):
		return errors.New("a workbook a query reads needs a name to go by")
	case Taken(name):
		return fmt.Errorf("a workbook a query reads cannot go by %q, which SQL has a use for: give it another name", name)
	}
	for _, t := range tables {
		t.Book, t.lock = name, lock
	}
	return nil
}

// reads tells which tables a query may read: only those are loaded. shared are
// those of several workbooks alike in name, where a query that does not say whose it
// means has no answer: own, the workbook it is asked of, comes before the others.
func reads(tables []*Table, q, own string) (read []*Table, shared [][]*Table) {
	any, whose := map[string]bool{}, map[named]bool{}
	for _, n := range namesIn(q) {
		if !n.of { // else the table it is of stands in the SQL by itself too
			any[n.name], whose[n] = true, true
		}
	}
	alike := map[string][]*Table{}
	for _, t := range tables {
		k := strings.ToLower(t.Name)
		alike[k] = append(alike[k], t)
	}
	for _, t := range tables {
		k := strings.ToLower(t.Name)
		if any[k] && (len(alike[k]) == 1 || t.Book == own && whose[named{name: k}] || whose[named{before: strings.ToLower(t.Book), name: k}]) {
			read = append(read, t)
		}
		if of := alike[k]; any[k] && len(of) > 1 && t == of[0] && !slices.ContainsFunc(of, func(t *Table) bool { return t.Book == own }) {
			shared = append(shared, of)
		}
	}
	return read, shared
}

// inSeveral begins the name of what is not there, for a table several workbooks have.
const inSeveral = "in several workbooks: "

// attach makes a schema of each workbook that is read, in their order: SQLite takes a
// table named alone from the first that has it. One that is shared is a view on
// nothing before them all, which fails when it is read, and tells whose there are.
func attach(db *sql.DB, read []*Table, shared [][]*Table) error {
	there := map[string]bool{"": true}
	for _, t := range read {
		if there[t.Book] {
			continue
		}
		there[t.Book] = true
		if _, err := db.Exec("ATTACH ':memory:' AS " + Quote(t.Book)); err != nil {
			if strings.Contains(err.Error(), "too many attached") {
				return fmt.Errorf("the SQL names tables of more than %d workbooks, and no more can be read at once", len(there)-2)
			}
			return err
		}
	}
	for _, of := range shared {
		var names []string
		for _, t := range of {
			names = append(names, t.Said())
		}
		nothing := `"` + strings.ReplaceAll(inSeveral+strings.Join(names, ", "), `"`, `""`) + `"`
		if _, err := db.Exec("CREATE VIEW " + Quote(of[0].Name) + " AS SELECT * FROM " + nothing); err != nil {
			return err
		}
	}
	return nil
}

// apart keeps a query from the disk: what is too large to sort stays in memory, and
// no other database is opened, or written.
func apart(db *sql.DB) error {
	if _, err := db.Exec("PRAGMA temp_store = MEMORY"); err != nil {
		return err
	}
	c, err := db.Conn(context.Background())
	if err != nil {
		return err
	}
	defer c.Close()
	if _, err = sqlite.Limit(c, sqlite3.SQLITE_LIMIT_ATTACHED, 0); err != nil {
		return err
	}
	_, err = c.ExecContext(context.Background(), "PRAGMA query_only = ON")
	return err
}

// Run executes one SQL statement against the tables. At most limit rows are
// returned (all when limit <= 0); More counts the rest. The tables are those of one
// workbook, or of several that each have a name (Name). A table named without its
// workbook is that of the only one that has it, or of own.
func Run(tables []*Table, q string, limit int, own string) (*Result, error) {
	return runFor(tables, q, limit, own, time.Minute)
}

// One deadline for the whole query, including any second pass to trace
// missing values. A timeout on that pass must not give a partial answer.
func runFor(tables []*Table, q string, limit int, own string, budget time.Duration) (result *Result, err error) {
	ctx, cancel := context.WithTimeout(work.Context(), budget)
	defer cancel()
	defer func() {
		if ctx.Err() != nil {
			work.Poll()
			result, err = nil, fmt.Errorf("the query ran longer than %s: check the joins and the stopping condition of any recursion", budget)
		}
	}()
	if several(q) {
		return nil, errors.New("the SQL holds more than one statement, and only one result can be given: run them one by one, or join them (WITH ..., UNION ALL)")
	}
	if err := onlyReads(q); err != nil {
		return nil, err
	}
	db, err := sql.Open("sqlite", ":memory:")
	if err != nil {
		return nil, err
	}
	defer db.Close()
	db.SetMaxOpenConns(1) // one connection: :memory: databases are per connection
	read, shared := reads(tables, q, own)
	if err := attach(db, read, shared); err != nil {
		return nil, err
	}
	var notes []string
	look := examine(ctx, q, read)
	if ctx.Err() != nil {
		return nil, ctx.Err()
	}
	for _, t := range read {
		notes = append(notes, t.noted()...)
	}
	notes = append(notes, look.notes()...)
	q = look.asked()
	numbers := rowsNamed(q, read)
	res, err := run(ctx, db, q, limit, look, tables, numbers, false)
	if err != nil {
		return nil, err
	}
	res.Notes = notes
	if look.lacks() {
		res.lacking(look, func() (*Result, error) { return look.markedAgain(ctx, q, limit, tables, numbers, shared) })
	}
	res.show(look)
	return res, nil
}

// run loads what a query reads and asks it. marked: cells without a value are marks there,
// which show where they come out.
func run(ctx context.Context, db *sql.DB, q string, limit int, look *looked, tables []*Table, numbers *rowNumbers, marked bool) (*Result, error) {
	read := look.read
	for _, t := range read {
		if err := load(ctx, db, t, numbers, look, marked); err != nil {
			return nil, fmt.Errorf("loading %s: %w", t.Said(), err)
		}
	}
	if err := apart(db); err != nil {
		return nil, err
	}
	if numbers != nil {
		q = numbers.asked
	}
	conn, err := db.Conn(ctx)
	if err != nil {
		return nil, err
	}
	defer conn.Close()
	rows, err := conn.QueryContext(ctx, q)
	if err != nil {
		work.Poll() // which tells whether it was ended
		return nil, explain(err, tables, read, numbers)
	}
	defer rows.Close()
	stop, err := interruptRows(ctx, conn)
	if err != nil {
		return nil, err
	}
	defer stop()
	cols, err := rows.Columns()
	if err != nil {
		return nil, err
	}
	types, err := rows.ColumnTypes()
	if err != nil {
		return nil, err
	}
	res := &Result{Columns: cols, Rows: [][]any{}, from: make([]*source, len(cols))}
	for i, c := range cols {
		cols[i] = unwrapped(numbers.said(c))
		res.from[i] = look.sourceOf(types[i].DatabaseTypeName())
	}
	for rows.Next() {
		if limit > 0 && len(res.Rows) >= limit {
			res.More++
			continue
		}
		vals := make([]any, len(cols))
		ptrs := make([]any, len(cols))
		for i := range vals {
			ptrs[i] = &vals[i]
		}
		if err := rows.Scan(ptrs...); err != nil {
			return nil, err
		}
		for i, v := range vals {
			if b, ok := v.([]byte); ok && !marked {
				vals[i] = string(b)
			}
		}
		res.Rows = append(res.Rows, vals)
	}
	if err := rows.Err(); err != nil {
		return nil, explain(err, tables, read, numbers)
	}
	return res, nil
}

// QueryContext interrupts SQLite until it returns the first row. After
// that, database/sql stops *between* rows, but a single Rows.Next may
// never return (e.g. SELECT 1 UNION ALL SELECT max(n) FROM endless).
// Keep the very same interrupt armed until the last row, on a connection
// held open here alone. The driver has no public interrupt method. Its
// pinned SQLite version implements sqlite3_interrupt as one atomic store
// with no use of TLS. Never lend the connection back until that is done.
func interruptRows(ctx context.Context, c *sql.Conn) (stop func(), err error) {
	err = c.Raw(func(driver any) error {
		field := reflect.ValueOf(driver).Elem().FieldByName("db")
		if field.Kind() != reflect.Uintptr || field.Uint() == 0 {
			return errors.New("cannot set a time limit on this SQLite connection")
		}
		db := uintptr(field.Uint())
		done := make(chan struct{})
		cancel := context.AfterFunc(ctx, func() {
			defer close(done)
			sqlite3.Xsqlite3_interrupt(nil, db)
		})
		stop = func() {
			if !cancel() {
				<-done
			}
		}
		return nil
	})
	return stop, err
}

// rowNumbers is how _row is asked of SQLite: as the rowid of a table, which here is the row of
// the sheet. A table has it without its being one of its columns: * leaves it out, wherever it
// stands. A sheet's own column of that name goes by another meanwhile.
type rowNumbers struct {
	asked  string            // the SQL as SQLite gets it
	own    string            // what a column of the sheets named rowid is called there, "" for none
	names  map[string]bool   // those of the SQL and of the columns, in lower case: not ours
	header map[string]string // own, as the sheet has it
}

const rowID = "rowid"

// rowsNamed is nil where the SQL does not name _row.
func rowsNamed(q string, read []*Table) *rowNumbers {
	r := &rowNumbers{names: map[string]bool{}, header: map[string]string{}}
	for _, n := range namesIn(q) {
		r.names[n.name] = true
	}
	if !r.names[RowColumn] {
		return nil
	}
	header := rowID
	for _, t := range read {
		for _, c := range t.Columns {
			r.names[strings.ToLower(c.Name)] = true
			if strings.EqualFold(c.Name, rowID) {
				header = c.Name
			}
		}
	}
	to := map[string]string{RowColumn: rowID}
	if r.names[rowID] {
		for r.own = "rowid_own"; r.names[r.own]; {
			r.own += "_"
		}
		to[rowID], r.header[r.own] = r.own, header
	}
	r.asked = respelled(q, to)
	return r
}

// column is what a table's column is called in SQLite.
func (r *rowNumbers) column(name string) string {
	if r != nil && r.own != "" && strings.EqualFold(name, rowID) {
		return r.own
	}
	return name
}

// said has a name SQLite gives a result, or what it says of the SQL, in the words of the SQL.
func (r *rowNumbers) said(text string) string {
	switch low := strings.ToLower(text); {
	case r == nil || low != rowID && low != r.own && r.names[low]:
		return text
	default:
		to := map[string]string{rowID: RowColumn}
		if r.own != "" {
			to[r.own] = r.header[r.own]
		}
		return respelled(text, to)
	}
}

// respelled gives names in SQL others, by those in lower case. What is in single quotes is
// a value.
func respelled(q string, to map[string]string) string {
	var out strings.Builder
	done := 0
	eachToken(q, func(at int, name string, quoted bool, _ byte) {
		if now, ok := to[strings.ToLower(name)]; ok && q[at] != '\'' {
			out.WriteString(q[done:at])
			done = at + len(name)
			if quoted {
				out.WriteByte(q[at])
				done++
			}
			out.WriteString(now)
		}
	})
	return out.String() + q[done:]
}

// changing are the words a statement begins with that does something other than read.
var changing = map[string]bool{"DELETE": true, "UPDATE": true, "INSERT": true, "REPLACE": true, "CREATE": true, "DROP": true, "ALTER": true,
	"PRAGMA": true, "VACUUM": true, "REINDEX": true, "ANALYZE": true,
	"BEGIN": true, "COMMIT": true, "END": true, "ROLLBACK": true, "SAVEPOINT": true, "RELEASE": true}

// ErrChanges: the SQL is there to change something, which a query does not.
var ErrChanges = errors.New("a query reads and cannot change the file")

// onlyReads refuses a statement that is not there to read: it would change the copy a
// query works on, and seem to have changed the workbook. What follows a WITH is caught by
// SQLite, see apart.
func onlyReads(q string) error {
	word := ""
	eachToken(q, func(_ int, name string, quoted bool, _ byte) {
		if word == "" {
			word = cmp.Or(strings.ToUpper(name), "?")
		}
	})
	switch {
	case word == "":
		return errors.New("the SQL is empty: give a SELECT")
	case changing[word]:
		return fmt.Errorf("%w: %s is not run; SELECT what is wanted", ErrChanges, word)
	}
	return nil
}

// several tells whether SQL holds more than one statement: something after
// a semicolon that is no comment, the semicolon being in no quotes.
func several(q string) bool {
	ended := false
	for i := 0; i < len(q); i++ {
		end := ""
		switch c := q[i]; {
		case strings.HasPrefix(q[i:], "--"):
			end = "\n"
		case strings.HasPrefix(q[i:], "/*"):
			end = "*/"
		case c == ';':
			ended = true
			continue
		case strings.IndexByte(" \t\r\n", c) >= 0:
			continue
		case ended:
			return true
		case c == '\'' || c == '"' || c == '`':
			end = string(c) // a doubled quote ends one and opens the next
		case c == '[':
			end = "]"
		default:
			continue
		}
		n := strings.Index(q[min(i+len(end), len(q)):], end)
		if n < 0 {
			return false
		}
		i += len(end) + n + len(end) - 1
	}
	return false
}

func (t *Table) noted() []string {
	defer t.locked()()
	notes := append(t.hidden(), t.leftOut()...)
	for _, p := range t.Pivots {
		notes = append(notes, t.Said()+" reads stored figures from pivot table "+p+"; refresh in Excel for current figures")
	}
	r := t.inferred
	if r.R1 == 0 {
		return notes
	}
	if below, n := analyze.Below(t.sheet, r); n > 0 {
		r.R1, r.R2 = t.header, below.R2
		how := "--table " + words.Quote("data="+grid.FormatRef(t.Sheet, r)) + " and query data (includes blank rows)"
		if t.Book != "" {
			how = "query that file directly with " + how
		}
		notes = append(notes, fmt.Sprintf("%s reads %s (%d records). Rows with data below it in %s are left out (%d). To include them use %s", t.Said(), t.Range, t.Rows, below, n, how))
	} else if len(t.parts) > 1 {
		notes = append(notes, fmt.Sprintf("%s reads %s (%d records across %d blocks)", t.Said(), t.Range, t.Rows, len(t.parts)))
	}
	return notes
}

// countsOn tells whether a number of this format is elapsed time in the column.
func (c Column) countsOn(f grid.Format) bool {
	return f.Elapsed != grid.NotElapsed || f.Kind == grid.Time && c.Elapsed != grid.NotElapsed
}

// Workbook is the one the table is of.
func (t *Table) Workbook() *grid.Workbook { return t.wb }

// leftOut says which rows are no records of the table, for summing up the others.
func (t *Table) leftOut() []string {
	const most = 3
	var sums, out []string // the rows that sum up others, and what is said of the rest
	more := 0
	for _, r := range t.totals {
		named := analyze.TotalNamed(t.sheet, r, t.parts[0].body)
		var blocks []grid.Range
		for _, p := range t.parts {
			if p.body.R1 < r {
				blocks = append(blocks, p.body)
			}
		}
		if why := analyze.WhyLeftOut(t.wb, t.sheet, r, blocks); why == analyze.SumsUp {
			sums = append(sums, strings.TrimPrefix(named, "row "))
		} else if len(out) < most {
			out = append(out, named+" of "+t.Said()+why)
		} else {
			more++
		}
	}
	if more > 0 {
		out = append(out, fmt.Sprintf("%d more rows of %s are left out", more, t.Said()))
	}
	switch n := len(sums); {
	case n == 1:
		out = append(out, "row "+sums[0]+" of "+t.Said()+analyze.SumsUp)
	case n > 1:
		if n > most {
			sums = append(sums[:most], fmt.Sprintf("%d more", n-most))
		}
		out = append(out, fmt.Sprintf("rows %s of %s sum up others, and are left out", strings.Join(sums, ", "), t.Said()))
	}
	return out
}

// mostColumns is how many columns SQLite takes in a table or a result.
const mostColumns = 2000

func load(ctx context.Context, db *sql.DB, t *Table, numbers *rowNumbers, look *looked, marked bool) error {
	defer t.locked()()
	var defs, marks []string
	first := 0 // the first value column
	sections := t.Sections != nil
	if sections {
		defs = append(defs, Quote(SectionColumn)+" TEXT")
		marks = append(marks, "?")
		first++
	}
	if most := mostColumns - first; len(t.Columns) > most {
		c := t.Columns[0].col
		rg := grid.Range{R1: t.header, C1: c, R2: t.parts[len(t.parts)-1].body.R2, C2: c + min(most, 1000) - 1}
		return fmt.Errorf("it has %d columns, and SQL takes %d in a table: name a part of it as a table of its own, as with --table part=%s", len(t.Columns), mostColumns, grid.FormatRef(t.Sheet, rg))
	}
	sources := look.sources[t]
	for i, c := range t.Columns {
		defs = append(defs, Quote(numbers.column(c.Name))+" "+sources[i].declared())
		marks = append(marks, "?")
	}
	if _, err := db.Exec(fmt.Sprintf("CREATE TABLE %s (%s)", t.Said(), strings.Join(defs, ", "))); err != nil {
		return err
	}
	tx, err := db.Begin()
	if err != nil {
		return err
	}
	defer tx.Rollback()
	into := t.Said()
	if numbers != nil {
		names := []string{rowID}
		if sections {
			names = append(names, Quote(SectionColumn))
		}
		for _, c := range t.Columns {
			names = append(names, Quote(numbers.column(c.Name)))
		}
		into += " (" + strings.Join(names, ", ") + ")"
		marks, first = append(marks, "?"), first+1
	}
	stmt, err := tx.Prepare(fmt.Sprintf("INSERT INTO %s VALUES (%s)", into, strings.Join(marks, ", ")))
	if err != nil {
		return err
	}
	defer stmt.Close()
	args := make([]any, len(marks))
	for _, p := range t.parts {
		for r := p.body.R1; r <= p.body.R2; r++ {
			if r%256 == 0 && ctx.Err() != nil {
				return ctx.Err()
			}
			if numbers != nil {
				args[0] = int64(r)
			}
			if sections {
				args[first-1] = p.heading
			}
			for i, c := range t.Columns {
				if !sources[i].used {
					continue
				}
				args[first+i] = value(t.wb, t.sheet, r, c)
				if marked {
					if m := sources[i].mark(r); m != nil {
						args[first+i] = m
					}
				}
			}
			if _, err := stmt.Exec(args...); err != nil {
				return err
			}
		}
	}
	return tx.Commit()
}

// value converts a cell for SQL: dates as ISO text (SQLite's date functions
// read it) with all they hold, percentages as fractions, errors and blanks as NULL. Time that
// counts on, as 36:00, is a number of days: as text 9:00 would come after 36:00, and nothing
// could add it up.
//
// So is a time of day beside such time (9:00 typed between 36:00 and 54:30): it is hours too,
// and a sum without it would be short.
func value(wb *grid.Workbook, s *grid.Sheet, row int, c Column) any {
	cell := wb.Value(s, row, c.col)
	if cell == nil || cell.Pending {
		return nil
	}
	switch cell.Kind {
	case grid.Number:
		f := wb.FormatOf(cell)
		if f.Kind.IsTemporal() && !c.countsOn(f) {
			if text := grid.ExactTemporal(cell.Num, f, wb.Date1904); isMoment(text) || strings.Contains(text, ":") {
				return text // no day has a number below 0
			}
		}
		if cell.Num == math.Trunc(cell.Num) && math.Abs(cell.Num) < 1<<53 {
			return int64(cell.Num)
		}
		return cell.Num
	case grid.Text:
		return cell.Text
	case grid.Bool:
		if cell.Bool {
			return int64(1)
		}
		return int64(0)
	}
	return nil
}

var sqliteNoise = regexp.MustCompile(`^SQL logic error: | \(\d+\)$`)

// ErrNoTables: the SQL asks for a table where there is none at all.
var ErrNoTables = errors.New("no tables (blocks with a header row)")

// explain adds the available tables or columns to SQL errors about them.
func explain(err error, tables, read []*Table, numbers *rowNumbers) error {
	msg := unwrapped(sqliteNoise.ReplaceAllString(err.Error(), ""))
	if m := strings.TrimPrefix(msg, "no such column: "); numbers != nil && (strings.EqualFold(m, rowID) || strings.HasSuffix(strings.ToLower(m), "."+rowID)) {
		return fmt.Errorf("no such column: %s (each table has it, u._row for one of several; a query inside another has it where that selects it)", numbers.said(m))
	}
	if numbers != nil && strings.Contains(strings.ToLower(msg), "join using column rowid") {
		return errors.New("USING does not take _row: join ON u._row = w._row")
	}
	msg = numbers.said(msg)
	switch {
	case strings.Contains(msg, inSeveral):
		_, names, _ := strings.Cut(msg, inSeveral)
		return fmt.Errorf("several workbooks have a table of that name: say whose, %s", names)
	case strings.Contains(msg, "readonly database"):
		return fmt.Errorf("%w: SELECT what is wanted", ErrChanges)
	case strings.Contains(msg, "too many columns"):
		return fmt.Errorf("the result has more columns than the %d SQL takes: name those that are wanted", mostColumns)
	case strings.Contains(msg, "too many attached"):
		return errors.New("a query reads the workbooks it is given: it opens no other database, and writes none")
	case strings.Contains(msg, "no such table"):
		var names []string
		for _, t := range tables {
			names = append(names, t.Said())
		}
		if len(names) == 0 {
			return fmt.Errorf("%s; the workbook has %w", msg, ErrNoTables)
		}
		return fmt.Errorf("%s (tables: %s)", msg, strings.Join(names, ", "))
	case strings.Contains(msg, "no such column"):
		var parts []string
		for _, t := range read {
			var cols []string
			for _, c := range t.Columns {
				cols = append(cols, Quote(c.Name))
			}
			parts = append(parts, t.Said()+"("+strings.Join(cols, ", ")+")")
		}
		sort.Strings(parts)
		for _, t := range read {
			for _, other := range tables {
				if other != t && t.sheet == other.sheet && t.inferred.R1 > 0 && other.inferred.R1 > 0 && t.header == other.header {
					return fmt.Errorf("%s (columns: %s). A blank column can split a table: %s covers %s, %s covers %s. Use --table name=Sheet!A1:D20 across the gap", msg, strings.Join(parts, "; "), t.Said(), t.Range, other.Said(), other.Range)
				}
			}
		}
		return fmt.Errorf("%s (columns: %s)", msg, strings.Join(parts, "; "))
	}
	return errors.New(msg)
}
