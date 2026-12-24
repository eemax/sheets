package sheets

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"sync"
	"sync/atomic"
	"testing"

	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/query"
	"github.com/eemax/sheets/internal/xlsx"
)

var oneMain sync.Mutex

// overFiles is what the command line answers to a query over files on the disk.
func overFiles(t *testing.T, words ...string) (columns []string, rows []any, notes []string, err error) {
	t.Helper()
	var out, said bytes.Buffer
	oneMain.Lock() // it is a program's: one at a time
	defer oneMain.Unlock()
	if code := cli.Main(append([]string{"query", "--json", "--limit", "0"}, words...), strings.NewReader(""), &out, &said); code != 0 {
		var why struct{ Error string }
		if err := json.Unmarshal(said.Bytes(), &why); err != nil {
			t.Fatalf("%q: %s", words, said.String())
		}
		return nil, nil, nil, errors.New(why.Error)
	}
	var a struct {
		Columns []string
		Rows    []any
		Notes   []string
	}
	if err := json.Unmarshal(out.Bytes(), &a); err != nil {
		t.Fatalf("%q: %v", words, err)
	}
	return a.Columns, a.Rows, a.Notes, nil
}

// asJSON is what rows are once JSON has carried them, as those over files are.
func asJSON(t *testing.T, rows [][]any) (out []any) {
	t.Helper()
	b, err := json.Marshal(rows)
	if err == nil {
		err = json.Unmarshal(b, &out)
	}
	if err != nil {
		t.Fatal(err)
	}
	return out
}

// A query over workbooks a program holds gives what one over their files gives: every
// table of every test workbook, by itself and beside those of others, a cell typed and
// not saved, and one of them as a CSV file.
func TestQueryAsOverFiles(t *testing.T) {
	t.Setenv("SHEETS_CACHE_DIR", t.TempDir())
	journal, opening := xlsx.Journal, xlsx.Opening
	defer func() { xlsx.Journal, xlsx.Opening = journal, opening }()
	var tables, joined, noted atomic.Int64
	all := books(t)
	eachBook(t, func(t *testing.T, i int, file string) {
		r := rand.New(rand.NewSource(int64(i)))
		dir := t.TempDir()
		held, on := map[string]*Workbook{}, map[string]string{}
		add := func(name, file string) {
			w := opened(t, file)
			if w == nil {
				return
			}
			if name == "c" { // its first sheet's values
				as, _, err := w.As("c.csv")
				if err != nil {
					return
				}
				w = as
			}
			sheet := w.Sheets()[0]
			if c, err := w.Run(Cmd("set", Place{sheet, 3, 2}.String(), "7")); err == nil {
				w = c.After
			}
			data, err := w.Bytes()
			if err != nil {
				t.Fatal(err)
			}
			held[name], on[name] = w, filepath.Join(dir, name+filepath.Ext(w.Name()))
			if name != "c" { // a CSV file's table goes by its name
				on[name] = filepath.Join(dir, "book-"+name+".xlsx")
			}
			if err := os.WriteFile(on[name], data, 0o600); err != nil {
				t.Fatal(err)
			}
		}
		add("a", file)
		if held["a"] == nil {
			return
		}
		add("b b", all[r.Intn(len(all))])
		add("c", all[r.Intn(len(all))])

		same := func(sql string, err error, a *Answer, words ...string) bool {
			t.Helper()
			cols, rows, notes, ferr := overFiles(t, words...)
			if err != nil || ferr != nil {
				if fmt.Sprint(err) != fmt.Sprint(ferr) {
					t.Errorf("%s\n held: %v\nfiles: %v", sql, err, ferr)
				}
				return false
			}
			if !reflect.DeepEqual(cols, a.Columns) || !reflect.DeepEqual(rows, asJSON(t, a.Rows)) {
				t.Errorf("%s\n held: %q %.600v\nfiles: %q %.600v", sql, a.Columns, a.Rows, cols, rows)
			}
			if len(words) > 2 { // else the command's says the table's name alone
				if !reflect.DeepEqual(notes, a.Notes) {
					t.Errorf("%s\n held: %q\nfiles: %q", sql, a.Notes, notes)
				}
				noted.Add(int64(len(notes)))
			} else if len(notes) != len(a.Notes) {
				t.Errorf("%s\n held: %q\nfiles: %q", sql, a.Notes, notes)
			}
			return true
		}
		with := []string{on["a"], "--with", "a=" + on["a"]}
		var whole []string // every table, by its workbook
		for _, name := range []string{"a", "b b", "c"} {
			w := held[name]
			if w == nil {
				continue
			}
			if name != "a" {
				with = append(with, "--with", name+"="+on[name])
			}
			of, err := w.tables(name)
			if err != nil {
				t.Fatal(err)
			}
			r.Shuffle(len(of), func(i, j int) { of[i], of[j] = of[j], of[i] })
			for n, tb := range of {
				if n == 6 {
					break
				}
				whole = append(whole, tb.Said())
				sql := "SELECT * FROM " + tb.Said()
				a, err := Query(sql, held)
				if same(sql, err, a, on[name], "SELECT * FROM "+query.Quote(tb.Name)) {
					tables.Add(1)
				}
			}
		}
		for range 4 {
			if len(whole) == 0 {
				break
			}
			one, two := whole[r.Intn(len(whole))], whole[r.Intn(len(whole))]
			// The command's own workbook is a file of another name here, so that
			// "a" is one of those beside it, as the others are.
			sql := fmt.Sprintf("SELECT x.*, y._row AS other FROM %s x JOIN %s y ON x._row %% 7 = y._row %% 5 ORDER BY x._row, y._row LIMIT 90", one, two)
			a, err := Query(sql, held)
			if same(sql, err, a, append(with, sql)...) {
				joined.Add(1)
			}
		}
	})
	t.Logf("%d tables and %d joins compared, %d notes", tables.Load(), joined.Load(), noted.Load())
	if raceSlow == 1 && (tables.Load() < 200 || joined.Load() < 200) {
		t.Error("too few to tell")
	}
}

func heldTable(t *testing.T, name, sheet, rows string) *Workbook {
	t.Helper()
	w, err := New(name)
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(Command{Words: []string{"write", sheet + "!A1"}, Input: rows})
	if err != nil {
		t.Fatal(err)
	}
	return c.After
}

// Which table a name means, and what is refused.
func TestQueryNames(t *testing.T) {
	one := heldTable(t, "one.xlsx", "List", "Item\tPrice\nCap\t1\nBag\t2\n")
	two := heldTable(t, "two.xlsx", "List", "Item\tPrice\nCap\t3\nBag\t4\n")
	three := heldTable(t, "three.xlsx", "Stock", "Item\tUnits\nCap\t5\nBag\t6\n")
	held := map[string]*Workbook{"one": one, "Två år": two, `a"b`: three}
	sum := func(sql string, held map[string]*Workbook) string {
		a, err := Query(sql, held)
		if err != nil {
			return err.Error()
		}
		return fmt.Sprint(a.Rows)
	}
	for _, c := range []struct{ sql, want string }{
		{"SELECT SUM(Price) FROM one.List", "[[3]]"},
		{"SELECT SUM(Price) FROM ONE.list", "[[3]]"},
		{`SELECT SUM(Price) FROM "Två år".List`, "[[7]]"},
		{"SELECT SUM(Units) FROM Stock", "[[11]]"}, // the only one
		{`SELECT SUM(Units) FROM "a""b".Stock`, "[[11]]"},
		{"SELECT SUM(Price) FROM List", `several workbooks have a table of that name: say whose, one.List, "Två år".List`},
		{"SELECT SUM(one.List.Price * Units) FROM one.List JOIN Stock USING (Item)", "[[17]]"},
		{"WITH List AS (SELECT 9 AS Price) SELECT Price FROM List", "[[9]]"},
		{"SELECT Units FROM one.List", "no such column: Units (columns: one.List(Item, Price))"},
		{"SELECT * FROM one.Stock", `no such table: one.Stock (tables: "a""b".Stock, one.List, "Två år".List)`},
		{"SELECT 1; SELECT 2", "the SQL holds more than one statement, and only one result can be given: run them one by one, or join them (WITH ..., UNION ALL)"},
		{"ATTACH '" + filepath.Join(t.TempDir(), "x.db") + "' AS x", "a query reads the workbooks it is given: it opens no other database, and writes none"},
	} {
		if got := sum(c.sql, held); got != c.want {
			t.Errorf("%s\n got %s\nwant %s", c.sql, got, c.want)
		}
	}
	if got := sum("SELECT 1", nil); got != "[[1]]" {
		t.Error(got)
	}
	for _, names := range [][]string{{"main"}, {"Temp"}, {""}, {"a", "A"}} {
		held := map[string]*Workbook{}
		for _, n := range names {
			held[n] = one
		}
		if a, err := Query("SELECT 1", held); err == nil {
			t.Errorf("%q: %v", names, a)
		}
	}
	// Any number of them, of which some are read.
	many := map[string]*Workbook{}
	for i := range 40 {
		many[fmt.Sprint("b", i, "_")] = one
	}
	if got := sum("SELECT SUM(x.Price + y.Price) FROM b3_.List x JOIN b39_.List y USING (Item)", many); got != "[[6]]" {
		t.Error(got)
	}
	var each []string
	for i := range 11 {
		each = append(each, fmt.Sprintf("SELECT * FROM b%d_.List", i))
	}
	if got := sum(strings.Join(each, " UNION ALL "), many); got != "the SQL names tables of more than 10 workbooks, and no more can be read at once" {
		t.Error(got)
	}
	if got := sum("SELECT COUNT(*) FROM ("+strings.Join(each[:10], " UNION ALL ")+")", many); got != "[[20]]" {
		t.Error(got)
	}
	// A workbook is one named only where its whole name stands, before the table's.
	letters := map[string]*Workbook{}
	for c := 'a'; c <= 'z'; c++ {
		letters[string(c)] = one
	}
	letters["b1"], letters["b2"], letters["b12"] = one, two, one
	for _, c := range []struct{ sql, want string }{
		{"SELECT Item FROM a.List ORDER BY Item", "[[Bag] [Cap]]"},
		{"SELECT SUM(b2.List.Price) FROM b2 . List /* c.List */ WHERE Item <> 'd.List' -- e.List", "[[7]]"},
		{"SELECT SUM(Price) FROM [b2].'List'", "[[7]]"},
		{"SELECT SUM(x.Price) FROM `b12`.\"list\" x", "[[3]]"},
	} {
		if got := sum(c.sql, letters); got != c.want {
			t.Errorf("%s\n got %s\nwant %s", c.sql, got, c.want)
		}
	}
	// The command on a held workbook, with one beside it and with itself as it was.
	was, _ := one.Bytes()
	c, err := one.Run(Cmd("set", "List!B2", "10"), Command{Words: []string{"query", "SELECT n.Item, n.Price - o.Price AS Up FROM List n JOIN was.List o USING (Item)", "--with", "was=before.xlsx", "--into", "Up"},
		Files: map[string][]byte{"before.xlsx": was}})
	if err != nil {
		t.Fatal(err)
	}
	if got := c.After.Cell(Place{"Up", 2, 2}).Number; got != 9 {
		t.Error(got)
	}
}

// Workbooks asked of together, in any order and by several at once, by one name or
// two: none waits for another for good.
func TestQueryAtOnce(t *testing.T) {
	one, two := opened(t, "internal/xlsx/testdata/stale.xlsx"), opened(t, "internal/xlsx/testdata/march_floor.xlsx")
	of, err := one.tables("a")
	if err != nil || len(of) == 0 {
		t.Fatal(err, len(of))
	}
	sql := "SELECT * FROM a." + query.Quote(of[0].Name) + ", b." + query.Quote(of[0].Name) + " LIMIT 50"
	want, err := Query(sql, map[string]*Workbook{"a": one, "b": one, "c": two})
	if err != nil {
		t.Fatal(err)
	}
	var wg sync.WaitGroup
	for i := range 8 {
		wg.Add(1)
		go func() {
			defer wg.Done()
			held := map[string]*Workbook{"a": one, "b": one, "c": two}
			if i%2 == 1 {
				held = map[string]*Workbook{"b": one, "A": one, "0": two}
			}
			one.Cell(Place{one.Sheets()[0], 2, 2})
			got, err := Query(sql, held)
			if err != nil || !reflect.DeepEqual(got.Rows, want.Rows) {
				t.Errorf("%v %v", got, err)
			}
		}()
	}
	wg.Wait()
}
