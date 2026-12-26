package query

import (
	"reflect"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// book has a table T with numbers in n and m, texts among the numbers of score, among the dates
// of due, and nothing but texts in name.
func book() *grid.Workbook {
	wb := &grid.Workbook{Formats: []grid.Format{{}, {Kind: grid.Date}, {Kind: grid.Time, Elapsed: true, Decimals: 1}}}
	s := grid.NewSheet("T")
	wb.Sheets = append(wb.Sheets, s)
	for c, h := range []string{"name", "n", "m", "score", "due", "spent"} {
		s.Set(1, c+1, grid.Cell{Kind: grid.Text, Text: h})
	}
	text := func(t string) grid.Cell { return grid.Cell{Kind: grid.Text, Text: t} }
	num := func(n float64, f int) grid.Cell { return grid.Cell{Kind: grid.Number, Num: n, Fmt: uint16(f)} }
	for i, row := range [][]grid.Cell{
		{text("a"), num(1, 0), num(4, 0), num(10, 0), num(46000, 1), num(1.5, 2)},
		{text("b"), num(2, 0), num(5, 0), text("n/a"), text("tbd"), num(.375, 2)},
		{text("c"), num(3, 0), num(6, 0), num(30, 0), num(46010, 1), num(2.25, 2)},
		{text("d"), num(4, 0), num(8, 0), num(5, 0), num(46020, 1), num(0, 2)},
	} {
		for c, x := range row {
			s.Set(i+2, c+1, x)
		}
	}
	return wb
}

func ask(t *testing.T, wb *grid.Workbook, q string) *Result {
	t.Helper()
	tables, err := Tables(wb, nil)
	if err != nil {
		t.Fatal(err)
	}
	r, err := Run(tables, q, 0, "")
	if err != nil {
		t.Fatalf("%s: %v", q, err)
	}
	return r
}

// A text among numbers is no 0 and no greatest number, wherever SQL would take it for one.
func TestTextIsNoNumber(t *testing.T) {
	i, f := func(n int64) any { return n }, func(n float64) any { return n }
	for _, c := range []struct {
		q    string
		want []any // the first column
	}{
		{"SELECT 3/4", []any{f(.75)}},
		{"SELECT 2+3/4*2", []any{f(3.5)}},
		{"SELECT 1/0", []any{nil}},
		{"SELECT CAST(7/2 AS INTEGER)", []any{i(3)}},
		{"SELECT n/m FROM T WHERE n = 1", []any{f(.25)}},
		{"SELECT AVG(score) FROM T", []any{f(15)}},
		{"SELECT avg(T.score) FROM T", []any{f(15)}},
		{"SELECT AVG(DISTINCT score) FROM T", []any{f(15)}},
		{"SELECT MAX(score) FROM T", []any{i(30)}},
		{"SELECT MAX(score) - MIN(score) FROM T", []any{i(25)}},
		{"SELECT MAX(score, 7) FROM T WHERE name = 'a'", []any{i(10)}},
		{"SELECT MAX(CASE WHEN n > 1 THEN score END) FROM T", []any{i(30)}},
		{"SELECT MAX(CASE WHEN score > 9 THEN name END) FROM T", []any{"c"}},
		{"SELECT MAX(COALESCE(score, 0)) FROM T", []any{i(30)}},
		{"SELECT MAX(name) FROM T", []any{"d"}},
		{"SELECT SUM(score) OVER (ORDER BY n) / 2 FROM T", []any{f(5), f(5), f(20), f(22.5)}},
		{"SELECT name FROM T WHERE score > 9", []any{"a", "c"}},
		{"SELECT name FROM T WHERE 9 < score", []any{"a", "c"}},
		{"SELECT name FROM T WHERE score >= n", []any{"a", "c", "d"}},
		{"SELECT name FROM T WHERE score > '9'", []any{"a", "c"}},
		{"SELECT name FROM T WHERE score > -5", []any{"a", "c", "d"}},
		{"SELECT name FROM T WHERE NOT score > 9", []any{"d"}},
		{"SELECT name FROM T WHERE score NOT BETWEEN 6 AND 40", []any{"d"}},
		{"SELECT name FROM T WHERE score > (SELECT AVG(score) FROM T)", []any{"c"}},
		{"SELECT name FROM (SELECT name, score AS s FROM T) WHERE s > 9", []any{"a", "c"}},
		{"WITH x AS (SELECT name, score s FROM T) SELECT name FROM x WHERE x.s > 9", []any{"a", "c"}},
		{"SELECT name FROM T WHERE score = 'n/a'", []any{"b"}},
		{"SELECT name FROM T WHERE score <> 10", []any{"b", "c", "d"}},
		{"SELECT name FROM T WHERE due > '2025-01-01'", []any{"a", "c", "d"}},
		{"SELECT MAX(due) FROM T", []any{"2025-12-29"}},
		{"SELECT score*2 FROM T", []any{i(20), nil, i(60), i(10)}},
		{"SELECT -score FROM T", []any{i(-10), nil, i(-30), i(-5)}},
		{"SELECT abs(score) FROM T", []any{i(10), nil, i(30), i(5)}},
		{"SELECT CAST(score AS REAL) FROM T", []any{f(10), nil, f(30), f(5)}},
		{"SELECT CAST('12 kg' AS INTEGER)", []any{i(12)}},
		{"SELECT ROUND(2.675, 2)", []any{f(2.68)}},
		{"SELECT round(-2.5)", []any{f(-3)}},
		{"SELECT ROUND(1234, -2)", []any{f(1200)}},
		{"SELECT ROUND(score, 1) FROM T WHERE n = 2", []any{nil}},
		{"SELECT due - 1 FROM T WHERE n = 1", []any{nil}},
		{"SELECT 1.5e1-.5", []any{f(14.5)}},
		{"SELECT '{\"a\":[1,2]}' ->> '$.a[1]'", []any{i(2)}},
		{"SELECT COUNT(*) * 2 FROM T", []any{i(8)}},
		{"SELECT spent FROM T", []any{"36:00", "9:00", "54:00", "0:00"}},
		{"SELECT name FROM T ORDER BY spent DESC", []any{"c", "a", "b", "d"}},
		{"SELECT SUM(spent)*24 FROM T", []any{f(99)}},
	} {
		var got []any
		for _, r := range ask(t, book(), c.q).Rows {
			got = append(got, r[0])
		}
		if !reflect.DeepEqual(got, c.want) {
			t.Errorf("%s: %v, not %v", c.q, got, c.want)
		}
	}
}

// What SQLite says of the SQL is said in the person's words.
func TestAskedComesBack(t *testing.T) {
	read, _ := Tables(book(), nil)
	for _, q := range []string{
		"SELECT ROUND(AVG(score)/3, 2), \"score\" / 2, MAX(T.score) FROM T WHERE score + m*2 > 5 AND due < '2030-01-01'",
		"SELECT SUM(CASE WHEN score > 5 THEN score ELSE 0 END) / COUNT(*) FROM T GROUP BY n%2 HAVING AVG(score) >= .5 -- a/b",
		"SELECT ((score)), (score + (n - (score))) / -score FROM T x ORDER BY score / 2 DESC",
		"SELECT ')' || score/2, CAST(score AS REAL)*1.0/3 FROM [T] /* ( */",
		"SELECT score > , ( FROM", "SELECT )) / score", "/", "SELECT score.", "sum(", "(((", "CASE END END /2", "a OVER / b", "between not between",
	} {
		l := examine(q, read)
		if got := unwrapped(l.asked()); got != q {
			t.Errorf("%s\ncomes back as %s\nfrom %s", q, got, l.asked())
		}
	}
	r := ask(t, book(), "SELECT ROUND(AVG(score)/3, 2), score/2 FROM T")
	if got := strings.Join(r.Columns, "|"); got != "ROUND(AVG(score)/3, 2)|score/2" {
		t.Error(got)
	}
}

// A cell without a value is named where a result shows it or hangs on it, and only there.
func TestNoValueIsNamed(t *testing.T) {
	wb := book()
	wb.Sheets[0].Set(3, 3, grid.Cell{Formula: "GONE()", Pending: true})
	wb.Sheets[0].Set(5, 3, grid.Cell{Kind: grid.Error, Text: "#N/A"})
	for _, c := range []struct {
		q     string
		hangs bool
		want  string // cells, with where they are shown
	}{
		{"SELECT name, m FROM T", false, "C3@1,1 C5@3,1"},
		{"SELECT * FROM T WHERE n < 3", false, "C3@1,2"},
		{"SELECT name, m AS m FROM T WHERE n = 4", false, "C5@0,1"},
		{"SELECT x.m p FROM T x WHERE n = 4", false, "C5@0,0"},
		{"SELECT name, m FROM T WHERE n = 1", false, ""},
		{"SELECT name FROM T", false, ""},
		{"SELECT COUNT(*) FROM T", false, ""},
		{"SELECT SUM(m) FROM T", true, "C3 C5"},
		{"SELECT m*2 FROM T", true, "C3 C5"},
		{"SELECT name FROM T WHERE m < 5", true, "C3 C5"},
		{"SELECT name, m FROM T ORDER BY m", true, "C3 C5"},
		{"SELECT name, m FROM T ORDER BY 2", true, "C3 C5"},
		{"SELECT DISTINCT m FROM T", true, "C3 C5"},
		{"SELECT name FROM T WHERE n IN (SELECT m FROM T)", true, "C3 C5"},
		{"SELECT name FROM (SELECT name, m AS p FROM T) WHERE p < 9", true, "C3 C5"},
		{"SELECT p FROM (SELECT m AS p FROM T)", false, "C3@1,0 C5@3,0"},
	} {
		r := ask(t, wb, c.q)
		var got []string
		for _, n := range r.NoValue {
			s := strings.TrimPrefix(n.Cell, "T!")
			if n.At != nil {
				s += "@" + string(rune('0'+n.At[0])) + "," + string(rune('0'+n.At[1]))
			}
			got = append(got, s)
		}
		if s := strings.Join(got, " "); c.hangs && r.Hangs != c.hangs || !c.hangs && (s != c.want || r.Hangs) {
			t.Errorf("%s: %q, hangs %v", c.q, s, r.Hangs)
		} else if len(r.NoValue) > 0 && len(r.Notes) == 0 {
			t.Errorf("%s: says nothing", c.q)
		} else if c.hangs && !(strings.Contains(s, "C3") && strings.Contains(s, "C5")) {
			t.Errorf("%s: names %q", c.q, s)
		}
	}
}
