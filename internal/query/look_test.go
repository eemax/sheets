package query

import (
	"fmt"
	"reflect"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
)

// book has a table T with numbers in n and m, texts among the numbers of score, among the dates
// of due, and nothing but texts in name.
func book() *grid.Workbook {
	wb := &grid.Workbook{Formats: []grid.Format{{}, {Kind: grid.Date}, {Kind: grid.Time, Elapsed: grid.Hours, Decimals: 1}}}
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
		{"SELECT name FROM T WHERE score <> 10", []any{"c", "d"}},
		{"SELECT name FROM T WHERE score != 'n/a'", []any{"a", "c", "d"}},
		{"SELECT name FROM T WHERE score <> 'other'", []any{"a", "b", "c", "d"}},
		{"SELECT name FROM T WHERE score = score", []any{"a", "b", "c", "d"}},
		{"SELECT name FROM T WHERE name <> 'b'", []any{"a", "c", "d"}},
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
		{"SELECT MAX(score, 7) FROM T", []any{i(10), nil, i(30), i(7)}},
		{"SELECT MIN(n, T.score, 7) FROM T", []any{i(1), nil, i(3), i(4)}},
		{"SELECT MAX(due, '2025-12-15') FROM T", []any{"2025-12-15", nil, "2025-12-19", "2025-12-29"}},

		// From the greatest down, words come after the numbers, and blanks last.
		{"SELECT name FROM T ORDER BY score DESC LIMIT 1", []any{"c"}},
		{"SELECT name FROM T ORDER BY score", []any{"d", "a", "c", "b"}},
		{"SELECT name FROM T ORDER BY (T.score) COLLATE NOCASE DESC NULLS LAST, n", []any{"c", "a", "d", "b"}},
		{"SELECT score, name FROM T ORDER BY 1 DESC", []any{i(30), i(10), i(5), "n/a"}},
		{"SELECT score AS s FROM T ORDER BY s DESC", []any{i(30), i(10), i(5), "n/a"}},
		{"SELECT DISTINCT score FROM T ORDER BY score DESC", []any{i(30), i(10), i(5), "n/a"}},
		{"SELECT -n AS score FROM T ORDER BY score DESC", []any{i(-1), i(-2), i(-3), i(-4)}},
		{"SELECT name, * FROM T ORDER BY n DESC", []any{"d", "c", "b", "a"}},
		{"SELECT * FROM T ORDER BY 4 DESC", []any{"c", "a", "d", "b"}},
		{"SELECT s FROM (SELECT score AS s FROM T) ORDER BY s DESC", []any{i(30), i(10), i(5), "n/a"}},
		{"SELECT s FROM (SELECT CASE WHEN score > 6 THEN 'high' ELSE 'low' END AS s, n FROM T) ORDER BY s DESC, n DESC", []any{"low", "low", "high", "high"}},
		{"SELECT name FROM T ORDER BY COALESCE(score, 0) DESC", []any{"c", "a", "d", "b"}},
		{"SELECT name FROM T ORDER BY CASE WHEN n = 1 THEN NULL ELSE score END DESC", []any{"c", "d", "b", "a"}},
		{"SELECT name FROM T GROUP BY name ORDER BY MAX(COALESCE(score, 0)) DESC", []any{"c", "a", "d", "b"}},
		{"SELECT MAX(COALESCE(score, 0)) AS top FROM T GROUP BY n > 2 ORDER BY top DESC", []any{i(30), i(10)}},
		{"SELECT RANK() OVER (ORDER BY score DESC) FROM T ORDER BY n", []any{i(2), i(4), i(1), i(3)}},
		{"SELECT RANK() OVER w FROM T WINDOW w AS (PARTITION BY n > 9 ORDER BY score DESC) ORDER BY n", []any{i(2), i(4), i(1), i(3)}},
		{"SELECT FIRST_VALUE(name) OVER (ORDER BY score DESC ROWS UNBOUNDED PRECEDING) f FROM T ORDER BY f DESC LIMIT 1", []any{"c"}},
		{"SELECT group_concat(score, ' ' ORDER BY score DESC) FROM T", []any{"30 10 5 n/a"}},
		{"SELECT name FROM T ORDER BY due DESC", []any{"d", "c", "a", "b"}},
		{"SELECT name FROM T WHERE n = (SELECT n FROM T ORDER BY score DESC LIMIT 1)", []any{"c"}},
		{"SELECT * FROM (SELECT n FROM T WHERE n = 1 UNION ALL SELECT score FROM T) ORDER BY n DESC", []any{i(30), i(10), i(5), i(1), "n/a"}},
		{"SELECT MAX(n) FROM (SELECT n FROM T UNION ALL SELECT score FROM T)", []any{i(30)}},
		{"SELECT score FROM (SELECT * FROM T UNION ALL SELECT * FROM T) ORDER BY score DESC LIMIT 3", []any{i(30), i(30), i(10)}},
		{"WITH x(a, b) AS (SELECT name, score FROM T) SELECT a FROM x ORDER BY b DESC", []any{"c", "a", "d", "b"}},
		{"WITH x(a, b) AS (SELECT name, score FROM T) SELECT MAX(b) FROM x", []any{i(30)}},
		{"SELECT * FROM (SELECT score FROM T UNION ALL SELECT n FROM T WHERE n = 1) ORDER BY score DESC", []any{i(30), i(10), i(5), i(1), "n/a"}},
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

// A word among numbers is neither equal nor unequal to a number. It cannot
// contribute to the total by reversing the test or writing it another way.
func TestNumericComparisons(t *testing.T) {
	for _, where := range []string{
		"score <> 10", "10 != score", "score != 1e1", "10.0 <> score",
		"(T.score) <> (+10)", "NOT (score = 10)", "NOT (10 == score)",
		"score < 10 OR score > 10", "score <> m + 6",
		"score != (SELECT sum(n) FROM T)", "coalesce(score, 0) <> 10",
	} {
		q := "SELECT SUM(m) FROM T WHERE " + where
		r := ask(t, book(), q)
		if r.Rows[0][0] != int64(14) || len(r.Notes) != 1 || !strings.Contains(r.Notes[0], "D3 \"n/a\"") {
			t.Errorf("%s: %v, %v", q, r.Rows, r.Notes)
		}
	}
}

// What SQLite says of the SQL is said in the person's words.
func TestAskedComesBack(t *testing.T) {
	read, _ := Tables(book(), nil)
	for _, q := range []string{
		"SELECT score FROM T UNION SELECT n FROM T ORDER BY score DESC LIMIT 1",
		"SELECT n FROM T UNION ALL SELECT score FROM T ORDER BY score DESC",
		"SELECT score != 10, (score) <> '10', score == n FROM T",
		"SELECT ROUND(AVG(score)/3, 2), \"score\" / 2, MAX(T.score) FROM T WHERE score + m*2 > 5 AND due < '2030-01-01'",
		"SELECT SUM(CASE WHEN score > 5 THEN score ELSE 0 END) / COUNT(*) FROM T GROUP BY n%2 HAVING AVG(score) >= .5 -- a/b",
		"SELECT ((score)), (score + (n - (score))) / -score FROM T x ORDER BY score / 2 DESC",
		"SELECT ')' || score/2, CAST(score AS REAL)*1.0/3 FROM [T] /* ( */",
		"SELECT name FROM T ORDER BY MAX(COALESCE(score/2, 0)) DESC, 1, due LIMIT 3", "SELECT RANK() OVER (ORDER BY  score DESC, due), MAX(score, 3) FROM T",
		"ORDER BY", "SELECT a ORDER BY , DESC", "SELECT , FROM T ORDER BY 1 DESC", "GROUP BY (", "SELECT n/ GROUP BY n/", "SELECT COUNT( score ) , COUNT( DISTINCT score )", "ORDER BY score DESC) ORDER BY 9",
		"SELECT score > , ( FROM", "x/.l/", "SELECT )) / score", "/", "SELECT score.", "sum(", "(((", "CASE END END /2", "a OVER / b", "between not between",
	} {
		l := examine(t.Context(), q, read)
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
		{"WITH x(p) AS (SELECT m FROM T) SELECT count(*) FROM x WHERE p < 1", true, "C3 C5"},
		{"WITH x(p) AS (SELECT m FROM T) SELECT count(*) FROM x", false, ""},
		{"WITH x(p) AS (SELECT m FROM T) SELECT p FROM x", false, "C3@1,0 C5@3,0"},
		{"WITH x(a,b,p,d,e,f) AS (SELECT * FROM T) SELECT a FROM x WHERE p = 1", true, "C3 C5"},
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

// One unknown may be another row's value. A mark for it sorts differently from NULL,
// but a second count over the result need not change.
func TestMissingKey(t *testing.T) {
	wb := book()
	wb.Sheets[0].Set(3, 3, grid.Cell{Formula: "GONE()", Pending: true})
	for _, q := range []string{
		"SELECT count(*) FROM (SELECT DISTINCT m FROM T)",
		"SELECT count(*) FROM (SELECT m FROM T GROUP BY 1)",
		"SELECT count(*) FROM (SELECT m FROM T UNION SELECT 7)",
		"SELECT n FROM (SELECT m, n FROM T ORDER BY 1 NULLS LAST LIMIT 1)",
	} {
		r := ask(t, wb, q)
		if !r.Hangs || len(r.NoValue) != 1 || r.NoValue[0].Cell != "T!C3" {
			t.Errorf("%s: hangs %t, cells %v", q, r.Hangs, r.NoValue)
		}
	}
}

// A text that says a date is one among dates, and none among numbers.
func TestDatesAsText(t *testing.T) {
	wb := book()
	wb.Sheets[0].Set(4, 5, grid.Cell{Kind: grid.Text, Text: "2025-12-31"})
	r := ask(t, wb, "SELECT due FROM T ORDER BY due DESC LIMIT 1")
	if got, note := r.Rows[0][0], strings.Join(r.Notes, ""); got != "2025-12-31" || strings.Contains(note, "E4") || !strings.Contains(note, "E3") {
		t.Errorf("%v: %q", got, note)
	}
	wb.Sheets[0].Set(4, 4, grid.Cell{Kind: grid.Text, Text: "2025-12-31"})
	if r = ask(t, wb, "SELECT MAX(score) FROM T"); r.Rows[0][0] != int64(10) || !strings.Contains(strings.Join(r.Notes, ""), "D4") {
		t.Errorf("%v: %q", r.Rows[0][0], r.Notes)
	}
	if r = ask(t, wb, "SELECT score FROM T ORDER BY score DESC"); r.Rows[0][0] != int64(10) {
		t.Errorf("%v", r.Rows)
	}
}

// Hours typed as 36:00, 9:00 and 54:30 are elapsed time all three, though a time under a day
// is a time of day where it stands alone.
func TestHoursUnderADay(t *testing.T) {
	wb := book()
	wb.Formats = append(wb.Formats, grid.Format{Kind: grid.Time})
	wb.Sheets[0].Set(3, 6, grid.Cell{Kind: grid.Number, Num: .375, Fmt: 3})
	for q, want := range map[string]string{
		"SELECT SUM(spent)*24 FROM T":                 "99",
		"SELECT spent FROM T":                         "36:00 9:00 54:00 0:00",
		"SELECT name FROM T ORDER BY spent DESC":      "c a b d",
		"SELECT name FROM T WHERE spent*24 > 8":       "a b c",
		"SELECT MAX(spent)*24, COUNT(spent+0) FROM T": "54",
	} {
		r := ask(t, wb, q)
		var got []string
		for _, row := range r.Rows {
			got = append(got, fmt.Sprint(row[0]))
		}
		if s := strings.Join(got, " "); s != want {
			t.Errorf("%s: %s, not %s", q, s, want)
		}
		if strings.Contains(strings.Join(r.Notes, ""), "dates") {
			t.Errorf("%s: %q", q, r.Notes)
		}
	}
}

// What a person would not see in a result is said: what a count takes in, and how a sort goes
// where nothing can be put right.
func TestNotesOfWords(t *testing.T) {
	const said = "score holds text among its numbers (B3 \"n/a\")"
	of := strings.Replace(said, "B3", "D3", 1)
	left := of + ": calculations and comparisons with them leave it out, a sort puts it after them"
	for _, c := range []struct{ q, want string }{
		{"SELECT COUNT(score) FROM T", of + ", and COUNT(score) counts it too: COUNT(score+0) counts the numbers alone"},
		{"SELECT COUNT( DISTINCT score) FROM T", of + ", and COUNT( DISTINCT score) counts it too: COUNT(distinct score+0) counts the numbers alone"},
		{"SELECT COUNT(due) FROM T", "due holds text among its dates (E3 \"tbd\"), and COUNT(due) counts it too: COUNT(date(due)) counts the dates alone"},
		{"SELECT COUNT(*), COUNT(n), COUNT(name) FROM T", ""},
		{"SELECT COUNT(score+0) FROM T", left},
		{"SELECT MAX(score, 15) FROM T", left},
		{"SELECT name FROM T ORDER BY score DESC", left},
		{"SELECT name FROM T ORDER BY score", ""},
		{"SELECT name FROM T ORDER BY n DESC, name DESC", ""},
		{"SELECT score FROM T UNION SELECT n FROM T ORDER BY 1 DESC", left},
		{"SELECT score FROM T UNION ALL SELECT n FROM T ORDER BY score DESC LIMIT 1", left},
		{"SELECT n FROM T UNION ALL SELECT T.score FROM T ORDER BY n DESC", left},
		{"SELECT * FROM T UNION ALL SELECT * FROM T ORDER BY score DESC", left},
		{"SELECT name, score FROM T UNION ALL SELECT x.* FROM (SELECT name, n FROM T) x ORDER BY 2 DESC", left},
		{"SELECT n+0 FROM T UNION SELECT score FROM T ORDER BY 1 DESC", of + ", which ORDER BY 1 DESC puts first after a UNION: give the column a name in the first SELECT, and SELECT * FROM (...) ORDER BY that name DESC puts it last"},
		{"SELECT score FROM T UNION SELECT n FROM T ORDER BY score", ""},
		{"SELECT n FROM T UNION SELECT m FROM T ORDER BY n DESC", ""},
		{"SELECT x.*, y.* FROM T x JOIN T y ORDER BY 4 DESC", "ORDER BY 4 DESC puts text among numbers before them (score holds some): name the column, and it comes after them"},
		{"SELECT n/10, COUNT(*) FROM T GROUP BY 1", "GROUP BY n/10 goes by each fraction, for 12/10 is 1.2 here, as in a sheet: CAST(n/10 AS INTEGER) goes by the whole part"},
		{"SELECT T.n / 10 * 10 AS b, COUNT(*) FROM T GROUP BY b", "GROUP BY T.n / 10 goes by each fraction, for 12/10 is 1.2 here, as in a sheet: CAST(T.n / 10 AS INTEGER) goes by the whole part"},
		{"SELECT CAST(n/10 AS INTEGER) AS b, COUNT(*) FROM T GROUP BY b", ""},
		{"SELECT ROUND(n/10) AS b, COUNT(*) FROM T GROUP BY b", ""},
		{"SELECT n/10, COUNT(*) FROM T GROUP BY name", ""},
	} {
		if got := strings.Join(ask(t, book(), c.q).Notes, "\n"); got != c.want {
			t.Errorf("%s:\n%s\nnot\n%s", c.q, got, c.want)
		}
	}
}

func TestMixedBooleans(t *testing.T) {
	wb := book()
	s := wb.Sheets[0]
	s.Set(2, 4, grid.Cell{Kind: grid.Bool, Bool: true})
	s.Set(4, 4, grid.Cell{Kind: grid.Bool})
	for _, q := range []string{
		"SELECT SUM(score), AVG(score) FROM T",
		"SELECT SUM(x), AVG(x) FROM (SELECT score AS x FROM T)",
	} {
		r := ask(t, wb, q)
		if got := fmt.Sprint(r.Rows); got != "[[6 2]]" {
			t.Errorf("%s: %s", q, got)
		}
		notes := strings.Join(r.Notes, "; ")
		if !strings.Contains(notes, "holds text") || strings.Count(notes, "TRUE as 1 and FALSE as 0") != 1 {
			t.Errorf("%s: %s", q, notes)
		}
	}
	s.Set(3, 4, grid.Cell{Kind: grid.Number, Num: 3})
	if notes := ask(t, wb, "SELECT SUM(score) FROM T").Notes; len(notes) != 1 {
		t.Errorf("numbers and booleans: %v", notes)
	}
	if notes := ask(t, wb, "SELECT score FROM T").Notes; len(notes) != 0 {
		t.Errorf("no calculation: %v", notes)
	}
	for row := 2; row <= 5; row++ {
		s.Set(row, 4, grid.Cell{Kind: grid.Bool, Bool: row%2 == 0})
	}
	if notes := ask(t, wb, "SELECT SUM(score) FROM T").Notes; len(notes) != 0 {
		t.Errorf("booleans alone: %v", notes)
	}
}

// The sum of elapsed time is elapsed time, in the unit of its column; what is counted or
// multiplied is none.
func TestElapsedOfAResult(t *testing.T) {
	for q, want := range map[string]grid.Elapsed{
		"SELECT SUM(spent) FROM T":                                         grid.Hours,
		"SELECT name, AVG(T.spent) AS a FROM T GROUP BY name":              grid.Hours,
		"SELECT name, spent FROM T":                                        grid.Hours,
		"SELECT name, MAX(spent) OVER (ORDER BY n) FROM T":                 grid.Hours,
		"SELECT name, SUM(spent) FROM T UNION ALL SELECT 1, spent FROM T":  grid.Hours,
		"SELECT name, SUM(spent) FROM T UNION ALL SELECT 1, SUM(n) FROM T": 0,
		"SELECT name, SUM(spent)*24 AS spent FROM T":                       0,
		"SELECT name, COUNT(spent) AS spent FROM T":                        0,
		"SELECT name, SUM(n) FROM T":                                       0,
		"SELECT *, SUM(spent) FROM T":                                      0,
		"SELECT name, MAX(spent, 1) FROM T":                                0,
		"WITH x AS (SELECT n AS spent FROM T) SELECT 1, SUM(spent) FROM x": 0,
	} {
		r := ask(t, book(), q)
		if got := r.Elapsed(min(1, len(r.Columns)-1)); got != want {
			t.Errorf("%s: %q, not %q", q, got, want)
		}
	}
}

// The result limit is not a time limit: SQL can run forever before the
// first row, between two rows, or after giving all the rows we keep.
func TestQueryEnds(t *testing.T) {
	const endless = "WITH RECURSIVE series(n) AS (SELECT 1 UNION ALL SELECT n+1 FROM series) "
	for _, q := range []string{"SELECT max(n) FROM series", "SELECT 1 UNION ALL SELECT max(n) FROM series", "SELECT n FROM series"} {
		r, err := runFor(nil, endless+q, 1, "", 25*time.Millisecond)
		if r != nil || err == nil || !strings.Contains(err.Error(), "query ran longer") {
			t.Fatalf("%s: %v, %v", q, r, err)
		}
	}
}
