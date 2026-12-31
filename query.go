package sheets

import (
	"cmp"
	"fmt"
	"maps"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/query"
)

// An Answer is what a query gives.
type Answer struct {
	Columns []string
	// Rows have a value for each column: an int64, a float64, a string, or nil for
	// none. Dates are texts, 2026-07-01, and so is time that counts on past a day, 36:00;
	// an error, or a result nobody knows, is nil, and Notes name it.
	Rows [][]any
	// Notes say what a person does not see in the rows: cells that have no value, total
	// rows left out, rows a filter hides.
	Notes []string
}

// Query runs one SQL statement (SQLite's) over workbooks a program holds, each by
// the name it is given here: a table is prices.List, or List alone where no other
// has a List. The tables are those `sheets query` finds, with the same names, columns
// and values: every block with a header row, by its Excel table's name or its
// sheet's; Run(Cmd("query", "--schema")) lists those of one workbook.
//
//	sheets.Query("SELECT o.Item, o.Units * p.Price FROM orders.Sheet1 o JOIN prices.List p ON p.Item = o.Item",
//		map[string]*sheets.Workbook{"orders": orders, "prices": prices})
//
// Sheet columns compare text without regard to case like UNIQUE, including
// in WHERE, JOIN, GROUP BY, DISTINCT and ORDER BY. For exact spelling use
// Name COLLATE BINARY <> upper(Name). SQLite expressions such as trim(Name)
// lose the column's collation; use trim(Name) COLLATE sheets_text to restore it.
//
// All is read as the workbooks stand, changes not saved yet too, and nothing is
// written: not to them, and not to the disk. Every row is given; LIMIT in the SQL takes
// fewer. Up to ten workbooks can be read by one statement, of any number given.
//
// To have a result in a workbook, run the command query with --into on it; --with and
// Command.Files give it others.
func Query(sql string, books map[string]*Workbook) (answer *Answer, err error) {
	defer func() {
		if f := fault.Of(recover()); f != nil {
			answer, err = nil, fmt.Errorf("query: %w", fault.Told(f))
			for _, w := range books {
				if w != nil {
					w.afterFault(f)
				}
			}
		}
	}()
	fault.At("a query")
	names := slices.SortedFunc(maps.Keys(books), func(a, b string) int {
		return cmp.Or(strings.Compare(strings.ToLower(a), strings.ToLower(b)), strings.Compare(a, b))
	})
	var tables []*query.Table
	for i, name := range names {
		if i > 0 && strings.EqualFold(name, names[i-1]) {
			return nil, fmt.Errorf("two workbooks go by one name, %q and %q: SQL takes them for the same", names[i-1], name)
		}
		of, err := books[name].tables(name)
		if err != nil {
			return nil, fmt.Errorf("%s: %w", name, err)
		}
		tables = append(tables, of...)
	}
	r, err := query.Run(tables, sql, 0, "")
	if err != nil {
		return nil, err
	}
	return &Answer{r.Columns, r.Rows, r.Notes}, nil
}

// tables are the workbook's, for a query that knows it by a name. Their cells are read
// later, with the workbook locked: a result it lacks is worked out then.
func (w *Workbook) tables(name string) ([]*query.Table, error) {
	q, done, err := w.asking()
	if err != nil {
		return nil, err
	}
	defer done()
	out, err := query.Tables(q.WB, nil)
	if err != nil {
		return nil, err
	}
	return out, query.Name(name, out, &w.values)
}
