package cli

import (
	"crypto/sha256"
	"encoding/csv"
	"encoding/hex"
	"errors"
	"fmt"
	"io"
	"math"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"text/tabwriter"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/query"
	"github.com/spf13/cobra"
)

type queryResult struct {
	*query.Result
	Into    *writeResult    `json:"into,omitempty"`
	NoValue []query.NoValue `json:"no_value,omitempty"`
	Notes   []string        `json:"notes,omitempty"`
}

func (a *app) queryCmd() *cobra.Command {
	var (
		limit  int
		format string
		into   string
		extra  []string
		schema bool
		with   []string
		leave  bool
	)
	cmd := &cobra.Command{
		Use:   "query <file> [sql]",
		Short: "Run SQL over the workbook's tables",
		Long: `Run a SQL query (SQLite dialect) over the tables in a workbook. Every table
sheets detects (a block with a header row) is a SQL table named after its
sheet ("Sales"; a second table on that sheet is "Sales_2") or after its
Excel table name. Columns are the header labels; quote names with spaces:
"Order ID". Without SQL, or with --schema, the tables are listed.

  sheets query book.xlsx 'SELECT Region, SUM(Revenue) AS Revenue FROM Sales GROUP BY Region ORDER BY 2 DESC'
  sheets query book.xlsx 'SELECT _row, * FROM Sales WHERE Units > 100'

Values: numbers are numbers (percentages as fractions: 12.5% is 0.125; time that
counts past a day, 36:00, as days), dates are ISO text ('2026-07-01', so date(),
strftime() and comparisons work), TRUE is 1 and blanks are NULL. As in Excel, 1/2 is
0.5. SUM, AVG, numeric MIN/MAX and numeric comparisons skip text, even "007".
CAST(Units AS REAL) includes numeric text (and numeric prefixes). COUNT includes
text; COUNT(Units+0) skips it. Join keys and mixed CASE or IN lists can match
text to text, not to numbers. Sorts put text after numbers; after UNION, give
each output column a distinct name. Total rows are left out and named. _row is
the sheet row of a record; * leaves it out.

A cell without a value (a result nobody knows, an error) is NULL to the SQL, so a sum
leaves it out: the cells are named, and shown as ? or their error. --into refuses a
result that hangs on one, unless --leave-out-unknown says to write it.

A query stops after one minute. Only --into writes. For reading, up to 100 rows are
printed; where a result has more and is not for a terminal, nothing is printed and the
command fails, for what takes it would take a part for the whole. --format csv, tsv
or json gives every row, and --limit as many as it says.

A report laid out in sections under one header (a heading row such as
"West", its lines, a subtotal; then "North", ...) is one table holding the
lines of every section, with a _section column naming each line's.

--into Sheet writes the result there as a new table (replacing what the
sheet held); --into Sheet!C5 writes it at that cell. Result columns named
like a source column keep its number format.
` + newSheetHelp + `

--with reads another workbook beside it, by the name of its file without the
extension, or by one given; and further ones. A table is then named with its
workbook's name; alone, it is this workbook's, or that of the only one that has it.
Nothing is written to the others.

  sheets query orders.xlsx --with prices.xlsx 'SELECT o.Item, o.Units * p.Price AS Total FROM Orders o JOIN prices.List p ON p.Item = o.Item'
  sheets query orders.xlsx --with old=archive/orders.csv 'SELECT Item FROM Orders EXCEPT SELECT Item FROM old.orders'`,
		Args: cobra.RangeArgs(1, 2),
		RunE: func(cmd *cobra.Command, args []string) error {
			if err := a.queryFlags(cmd, args, format, into, schema); err != nil {
				return err
			}
			wb, err := a.open(args[0])
			if err != nil {
				return err
			}
			var extras []query.Extra
			taken := map[string]bool{}
			for _, e := range extra {
				x, err := parseExtra(wb, e)
				if err != nil {
					return err
				}
				if k := strings.ToLower(x.Name); taken[k] {
					return fmt.Errorf("--table %s is given twice: give each table a name of its own", x.Name)
				} else {
					taken[k] = true
				}
				extras = append(extras, x)
			}
			tables, err := query.Tables(wb, extras)
			if err != nil {
				return err
			}
			own := ""
			if len(with) > 0 {
				if own, tables, err = a.queryWith(args[0], tables, with); err != nil {
					return err
				}
			}
			if len(args) == 1 || schema {
				return a.printSchema(tables)
			}
			n := limit
			if into != "" {
				n = 0 // write every row
			}
			if a.json {
				format = "json"
			}
			chosen := cmd.Flags().Changed("limit")
			if format != "grid" && !chosen {
				n = 0 // another program's: whole
			}
			res, err := query.Run(tables, args[1], n, own)
			if errors.Is(err, query.ErrNoTables) {
				return fmt.Errorf("%w; define one with --table name=Sheet!A1:D20", err)
			}
			if errors.Is(err, query.ErrChanges) {
				return fmt.Errorf("%w; the commands set, write and rows delete change cells and rows, and --into writes a result", err)
			}
			if err != nil {
				return err
			}
			if into != "" {
				for _, t := range res.Read() {
					if err := closed(t.Workbook().Path, t.Workbook()); err != nil {
						return err
					}
				}
				if err := a.hangs(res, leave); err != nil {
					return err
				}
				w, err := a.queryInto(args[0], into, res, tables)
				if err != nil {
					return err
				}
				if a.json {
					return a.printJSON(queryResult{Into: w, NoValue: res.NoValue, Notes: res.Notes})
				}
				a.printDryRun()
				a.printWrite(w)
				for _, n := range res.Notes {
					a.printf("note: %s\n", n)
				}
				return nil
			}
			if res.More > 0 && !chosen && !a.tty {
				return fmt.Errorf("the result has %d rows, and none is printed: narrow the query, or give --limit %d for the first, --format csv for all of them", n+res.More, n)
			}
			return a.printRows(res, format)
		},
	}
	f := cmd.Flags()
	f.IntVarP(&limit, "limit", "n", 100, "maximum rows to print; csv, tsv and json give all without it")
	f.StringVar(&format, "format", "grid", "grid, tsv, csv or json")
	f.StringVar(&into, "into", "", "write the result to Sheet (replacing it) or Sheet!A1")
	f.BoolVar(&leave, "leave-out-unknown", false, "with --into: write a result that leaves out cells without a value (unknown, or an error)")
	f.StringArrayVar(&extra, "table", nil, "define a table: name=Sheet!A1:D20 (first row is the header)")
	f.StringArrayVar(&with, "with", nil, "read another workbook too: file, or name=file")
	f.BoolVar(&schema, "schema", false, "list tables and columns")
	return cmd
}

// queryWith adds the tables of other workbooks, each with the name it goes by, and
// gives that of the query's own; its own come first.
func (a *app) queryWith(file string, tables []*query.Table, with []string) (own string, all []*query.Table, err error) {
	plain := func(path string) string {
		name := filepath.Base(path)
		return strings.TrimSuffix(name, filepath.Ext(name))
	}
	own = plain(file)
	if query.Taken(own) {
		own = "" // main.xlsx: its tables have no other name than their own
	} else if err := query.Name(own, tables, nil); err != nil {
		return "", nil, err
	}
	taken := map[string]string{strings.ToLower(own): file}
	for _, spec := range with {
		name, path, named := strings.Cut(spec, "=")
		if named = named && !strings.ContainsAny(name, `./\`); !named { // a file's name may have a = in it
			name, path = plain(spec), spec
		}
		name = strings.TrimSpace(name)
		if other, ok := taken[strings.ToLower(name)]; ok {
			return "", nil, fmt.Errorf("--with %s: %s goes by the name %q already: give this one another, --with name=%s", spec, filepath.Base(other), name, path)
		}
		taken[strings.ToLower(name)] = path
		at, err := a.beside(path)
		if err != nil {
			return "", nil, fmt.Errorf("--with %s: %w", spec, err)
		}
		wb, err := a.open(at)
		if err != nil {
			return "", nil, fmt.Errorf("--with %s: %w", spec, err)
		}
		more, err := query.Tables(wb, nil)
		if err != nil {
			return "", nil, fmt.Errorf("--with %s: %w", spec, err)
		}
		if err := query.Name(name, more, nil); err != nil {
			return "", nil, fmt.Errorf("--with %s: %w", spec, err)
		}
		tables = append(tables, more...)
	}
	return own, tables, nil
}

// queryFlags refuses what a query would leave aside.
func (a *app) queryFlags(cmd *cobra.Command, args []string, format, into string, schema bool) error {
	if schema && len(args) > 1 {
		return errors.New("--schema lists the tables and runs no SQL: leave out one of them")
	}
	if len(args) == 1 {
		if err := idle(cmd, "without SQL, which lists the tables", "into", "limit", "format"); err != nil {
			return err
		}
	}
	if into != "" {
		if err := idle(cmd, "with --into, which writes every row to the sheet (LIMIT in the SQL takes fewer)", "limit", "format"); err != nil {
			return err
		}
	}
	if err := atLeast(cmd, 0, "limit"); err != nil {
		return err
	}
	if into == "" {
		if err := idle(cmd, "without --into: nothing is written", "leave-out-unknown"); err != nil {
			return err
		}
	}
	return a.jsonForm(cmd, format)
}

// hangs refuses to write what hangs on cells without a value as if they were empty, unless
// that was asked for. An error a column hands on is written as the error it is.
func (a *app) hangs(res *query.Result, leave bool) error {
	unknown := slices.ContainsFunc(res.NoValue, func(n query.NoValue) bool { return n.Is == query.Unknown })
	if leave || !res.Hangs && !unknown {
		return nil
	}
	err := fmt.Sprintf("nothing was written: %s", res.SaysLacking())
	if unknown {
		err += " (sheets check says why)"
	}
	if res.Hangs {
		return errors.New(err + "; the result would be without: give a value, or --leave-out-unknown to write it so")
	}
	return errors.New(err + "; the result has nothing in its place: give a value, or --leave-out-unknown to leave that empty")
}

func parseExtra(wb *grid.Workbook, spec string) (query.Extra, error) {
	name, ref, ok := strings.Cut(spec, "=")
	if !ok || strings.TrimSpace(name) == "" {
		return query.Extra{}, fmt.Errorf("--table %q: expected name=Sheet!A1:D20", spec)
	}
	s, rg, explicit, err := target(wb, ref)
	if err != nil {
		return query.Extra{}, fmt.Errorf("--table %s: %w", name, err)
	}
	if !explicit {
		rg = s.Used()
	}
	return query.Extra{Name: strings.TrimSpace(name), Sheet: s.Name, Range: rg}, nil
}

func (a *app) printSchema(tables []*query.Table) error {
	if a.json {
		if tables == nil {
			tables = []*query.Table{}
		}
		return a.printJSON(tables)
	}
	if len(tables) == 0 {
		a.printf("no tables (blocks with a header row); define one with --table name=Sheet!A1:D20\n")
		return nil
	}
	for _, t := range tables {
		line := fmt.Sprintf("%s  %s · %s", t.Said(), grid.QuoteSheet(t.Sheet)+"!"+t.Range, plural(t.Rows, "row"))
		switch {
		case t.Total && len(t.Sections) > 0:
			line += " (total rows left out)"
		case t.Total:
			line += " (total row left out)"
		}
		a.printf("%s\n", line)
		for _, p := range t.Pivots {
			a.printf("  pivot table %s · stored figures; refresh in Excel\n", p)
		}
		if len(t.Sections) > 0 {
			a.printf("  sections %s, named in %s\n", headerList(t.Sections, 8), query.SectionColumn)
		}
		cols := []string{query.RowColumn + " INTEGER"}
		if len(t.Sections) > 0 {
			cols = append(cols, query.SectionColumn+" TEXT")
		}
		for _, c := range t.Columns {
			col := query.Quote(c.Name)
			if c.Type != "" {
				col += " " + c.Type
			}
			switch c.Kind {
			case "currency", "percent", "date", "datetime", "time", "bool", "mixed", "empty":
				col += " (" + c.Kind + ")"
			}
			cols = append(cols, col)
		}
		a.printf("  %s\n", firstColumns(cols))
	}
	return nil
}

func (a *app) printRows(res *query.Result, format string) error {
	// A cell without a value is shown as read shows it, and not as a blank.
	texts := func(r int, exact bool) []string {
		out := sqlStrings(res.Rows[r], exact)
		for _, n := range res.NoValue {
			if n.At != nil && n.At[0] == r {
				out[n.At[1]] = map[bool]string{true: "?", false: n.Is}[n.Is == query.Unknown]
			}
		}
		return out
	}
	switch format {
	case "json":
		return a.printJSON(res)
	case "csv":
		w := csv.NewWriter(a.stdout)
		w.Write(res.Columns)
		for r := range res.Rows {
			w.Write(texts(r, true))
		}
		w.Flush()
		a.moreRows(res, a.stderr)
		tellTexts(res, a.stderr)
		return w.Error()
	case "tsv", "grid":
	default:
		return fmt.Errorf("unknown --format %q (grid, tsv, csv or json)", format)
	}
	var w io.Writer = a.stdout
	var tw *tabwriter.Writer
	if a.tty && format == "grid" {
		tw = tabwriter.NewWriter(a.stdout, 0, 0, 2, ' ', 0)
		w = tw
	}
	fmt.Fprintln(w, strings.Join(res.Columns, "\t"))
	for r := range res.Rows {
		fields := texts(r, format == "tsv")
		for i, f := range fields {
			fields[i] = grid.Escape(f)
			if format == "grid" {
				fields[i] = grid.Truncate(fields[i], 80)
			}
		}
		fmt.Fprintln(w, strings.Join(fields, "\t"))
	}
	if tw != nil {
		tw.Flush()
	}
	if format == "tsv" {
		a.moreRows(res, a.stderr)
		tellTexts(res, a.stderr)
	} else {
		a.moreRows(res, a.stdout)
	}
	return nil
}

// tellTexts says of texts in a result that they are something else to whoever types them.
func tellTexts(res *query.Result, w io.Writer) {
	var u unlike
	for r, row := range res.Rows {
		for c, v := range row {
			s, ok := v.(string)
			if !ok || readsAsText(s) && strings.IndexByte(s, ':') < 0 {
				continue
			}
			at := fmt.Sprintf("row %d of %s", r+1, res.Columns[c])
			if n, ok := res.Raw(r, c).(float64); ok { // time that counts on
				u.value(at, &grid.Cell{Kind: grid.Number, Num: n}, grid.Format{Kind: grid.Time, Elapsed: grid.Hours}, s, false)
			}
			if is, _, found := res.Kind(r, c); found && is.Is == grid.Text && !is.Several {
				u.text(at, s)
			}
		}
	}
	u.tell(w)
}

func (a *app) moreRows(res *query.Result, w io.Writer) {
	if res.More > 0 {
		fmt.Fprintf(w, "… %s; narrow the query or raise --limit\n", plural(res.More, "more row"))
	} else if len(res.Rows) == 0 && w == a.stdout {
		fmt.Fprintln(w, "(no rows)")
	}
	for _, n := range res.Notes {
		fmt.Fprintf(w, "note: %s\n", n)
	}
}

// sqlStrings are a row's values as text; exact, with every digit, as other programs are to
// read them.
func sqlStrings(r []any, exact bool) []string {
	out := make([]string, len(r))
	for i, v := range r {
		switch x := v.(type) {
		case nil:
		case float64:
			if out[i] = grid.FormatNumber(x); exact {
				out[i] = grid.WholeNumber(x)
			}
		case int64:
			out[i] = fmt.Sprint(x)
		case bool:
			out[i] = map[bool]string{true: "1", false: "0"}[x]
		default:
			out[i] = fmt.Sprint(x)
		}
	}
	return out
}

var isoDate = regexp.MustCompile(`^\d{4}-\d{2}-\d{2}([ T]\d{2}:\d{2}(:\d{2})?)?$`)

// sameRows stands for which rows a result has: by their texts, where those tell
// them apart (the total of a region may change, and is that region's), else by
// all they hold.
func sameRows(res *query.Result) string {
	names, all := sha256.New(), sha256.New()
	seen := map[string]bool{}
	fmt.Fprintf(names, "%q", res.Columns)
	for _, row := range res.Rows {
		var texts []string
		for i, v := range row {
			if s, ok := v.(string); ok {
				texts = append(texts, fmt.Sprintf("%d%q", i, s))
			}
		}
		name := strings.Join(texts, " ")
		seen[name] = true
		fmt.Fprintln(names, name)
		fmt.Fprintf(all, "%q\n", row)
	}
	if len(seen) < len(res.Rows) {
		names = all
	}
	return hex.EncodeToString(names.Sum(nil)[:8])
}

// intoLost is what of a result a sheet does not take as it is.
type intoLost struct{ digits, unsure []string }

func (l *intoLost) said() []string {
	some := func(of []string) string {
		if n := len(of) - 3; n > 0 {
			return fmt.Sprintf("%s and %d more", strings.Join(of[:3], ", "), n)
		}
		return strings.Join(of, ", ")
	}
	var out []string
	if len(l.digits) > 0 {
		out = append(out, "written as text, for a number in Excel holds 15 digits: "+some(l.digits))
	}
	if len(l.unsure) > 0 {
		out = append(out, "written as text, for what was read has it both as text and as a date: "+some(l.unsure))
	}
	return out
}

// intoCell is what a value of a result is in a cell: what it was in the cell it came from,
// where it came from one. named is the format of the column whose name the result's has.
func intoCell(res *query.Result, row, col int, named grid.Format, lost *intoLost) input.Value {
	was, passed, found := res.Kind(row, col)
	unit := res.Elapsed(col)
	number := func(n float64) input.Value {
		v := input.Value{Kind: grid.Number, Num: n}
		switch {
		case passed && found && !was.Several && was.Is == grid.Bool:
			return input.Value{Kind: grid.Bool, Bool: n != 0}
		case passed && found && was.Is == grid.Number:
			v.Fmt = was.Format
		case unit != grid.NotElapsed:
			v.Fmt = grid.Format{Kind: grid.Time, Elapsed: unit, Decimals: 1}
			if s := math.Round(n * 86400); unit == grid.Hours && math.Mod(s, 60) == 0 {
				v.Fmt.Decimals = 0
			}
		case named.Elapsed != grid.NotElapsed && found && !was.Several && was.Format.Elapsed != grid.NotElapsed:
			v.Fmt = named
		case named.Kind == grid.Currency || named.Kind == grid.Percent:
			v.Fmt = grid.Format{Kind: named.Kind, Symbol: named.Symbol, Decimals: 2}
			if named.Kind == grid.Percent {
				v.Fmt.Decimals = 1
			}
		}
		return v
	}
	switch x := res.Raw(row, col).(type) {
	case int64:
		if n := float64(x); int64(n) != x || math.Abs(n) > 1<<53 && !(found && was.Is == grid.Number) {
			lost.digits = append(lost.digits, fmt.Sprint(x))
			return input.Value{Kind: grid.Text, Text: fmt.Sprint(x)}
		}
		return number(float64(x))
	case float64:
		if math.IsInf(x, 0) || math.IsNaN(x) {
			return input.Value{Formula: "#NUM!"}
		}
		return number(x)
	case string:
		text := input.Value{Kind: grid.Text, Text: x}
		switch {
		case found && was.Several:
			lost.unsure = append(lost.unsure, fmt.Sprintf("%s in row %d of %s", x, row+1, res.Columns[col]))
			return text
		case found && was.Is == grid.Number:
			return input.Value{Kind: grid.Number, Num: was.Num, Fmt: was.Format}
		case !found && !passed && !res.Dated() && isoDate.MatchString(x):
			return input.Parse(x, false) // a date SQL worked out
		}
		return text
	}
	return input.Value{}
}

// queryInto writes a result into the workbook it came from.
func (a *app) queryInto(file, into string, res *query.Result, tables []*query.Table) (*writeResult, error) {
	// Number formats of source columns, by name, for result columns that
	// keep a source column's name (SUM(Revenue) AS Revenue).
	formats := map[string]grid.Format{}
	of := map[string]string{} // the workbook each is of: the query's own come first
	for _, t := range tables {
		for _, c := range t.Columns {
			name := strings.ToLower(c.Name)
			if b, ok := of[name]; ok && b != t.Book {
				continue
			}
			of[name] = t.Book
			if k, ok := grid.ParseFormatKind(c.Kind); ok {
				formats[name] = grid.Format{Kind: k, Symbol: c.Symbol, Elapsed: c.Elapsed}
			}
		}
	}
	rows := [][]input.Value{make([]input.Value, len(res.Columns))}
	for i, c := range res.Columns {
		rows[0][i] = input.Value{Kind: grid.Text, Text: c}
	}
	lost := intoLost{}
	for r, vals := range res.Rows {
		row := make([]input.Value, len(vals))
		for i := range vals {
			row[i] = intoCell(res, r, i, formats[strings.ToLower(res.Columns[i])], &lost)
		}
		rows = append(rows, row)
	}
	for _, n := range res.NoValue {
		if n.At != nil && n.Is != query.Unknown {
			rows[n.At[0]+1][n.At[1]] = input.Value{Formula: n.Is}
		}
	}
	res.Notes = append(res.Notes, lost.said()...)
	ed, err := book.Edit(file, false)
	if err != nil {
		return nil, err
	}
	defer ed.Close()
	r, err := grid.ParseRef(into, func(n string) bool { return ed.Workbook().Sheet(n) != nil })
	if err != nil {
		return nil, err
	}
	if r.Sheet == "" {
		return nil, fmt.Errorf("--into needs a sheet: --into Summary (replaces that sheet) or --into Summary!A1")
	}
	clear := r.Range == nil // a whole sheet: replace its contents
	w, err := writeRows(ed, file, into, rows, clear && ed.Workbook().Sheet(r.Sheet) != nil, false, maybeNames, nil)
	if err != nil {
		// A correction to the name could write over the query's own input.
		if slip, ok := errors.AsType[*sheetSlip](err); ok {
			for _, t := range res.Read() {
				if strings.EqualFold(t.Sheet, slip.near) {
					return nil, fmt.Errorf("no sheet %s: its name is close to that of a sheet this query reads; choose another --into destination, or first run %s",
						grid.QuoteSheet(slip.name), slip.add())
				}
			}
		}
		return nil, err
	}
	if err := ed.Save(a.dryRun); err != nil {
		return nil, err
	}
	a.track(file, ed)
	a.put(ed, w, sameRows(res))
	w.saved(ed)
	return w, nil
}
