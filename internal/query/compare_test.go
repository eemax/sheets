package query

import (
	"fmt"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// The score in the second row is a word; no numeric comparison can
// decide that row, even via NOT or swapping the arguments. A CASE
// with no match takes the ELSE arm, just as for a blank.
func TestMixedComparisons(t *testing.T) {
	wb := book()
	wb.Sheets[0].Set(1, 7, grid.Cell{Kind: grid.Text, Text: "goal"})
	for r := 2; r <= 5; r++ {
		wb.Sheets[0].Set(r, 7, grid.Cell{Kind: grid.Number, Num: 10})
	}
	for _, ten := range []string{
		"10", "(+10)", "goal", "CAST(10 AS REAL)", "(5+5)", "(m - m + 10)", "MAX(n,10)", "COALESCE(NULL,10)",
		"(SELECT sum(n) FROM T)", "(SELECT 5 + 5)", "CASE WHEN n > 2 THEN 10 ELSE 10 END",
	} {
		for _, c := range []struct{ expr, want string }{
			{"score < %s", "0 <nil> 0 1"}, {"%s > score", "0 <nil> 0 1"},
			{"score <= %s", "1 <nil> 0 1"}, {"%s >= score", "1 <nil> 0 1"},
			{"score > %s", "0 <nil> 1 0"}, {"%s < score", "0 <nil> 1 0"},
			{"score >= %s", "1 <nil> 1 0"}, {"%s <= score", "1 <nil> 1 0"},
			{"score = %s", "1 <nil> 0 0"}, {"%s == score", "1 <nil> 0 0"},
			{"score != %s", "0 <nil> 1 1"}, {"%s <> score", "0 <nil> 1 1"},
			{"score <> %s", "0 <nil> 1 1"}, {"%s != score", "0 <nil> 1 1"},
			{"score == %s", "1 <nil> 0 0"}, {"%s = score", "1 <nil> 0 0"},
			{"score NOT BETWEEN 6 AND %s", "0 <nil> 1 1"}, {"%s BETWEEN 0 AND score", "1 <nil> 1 0"},
			{"score IN (%s)", "1 <nil> 0 0"}, {"score NOT IN (%s)", "0 <nil> 1 1"},
			{"%s IN (score)", "1 <nil> 0 0"}, {"%s NOT IN (score)", "0 <nil> 1 1"},
			{"CASE score WHEN %s THEN 0 ELSE 1 END", "0 1 1 1"},
			{"CASE %s WHEN score THEN 0 ELSE 1 END", "0 1 1 1"},
		} {
			checkComparison(t, wb, fmt.Sprintf(c.expr, ten), c.want, true)
		}
	}
}

func checkComparison(t *testing.T, wb *grid.Workbook, expr, want string, note bool) {
	t.Helper()
	r := ask(t, wb, "SELECT "+expr+" FROM T")
	var got []string
	for _, row := range r.Rows {
		got = append(got, fmt.Sprint(row[0]))
	}
	if strings.Join(got, " ") != want || r.Columns[0] != expr || len(r.Notes) != 0 && !note ||
		note && (len(r.Notes) != 1 || !strings.Contains(r.Notes[0], "D3 \"n/a\"")) {
		t.Errorf("%s: %v %v %v, want %s (note %t)", expr, r.Columns, r.Rows, r.Notes, want, note)
	}
}

func TestMixedChoices(t *testing.T) {
	for _, c := range []struct{ expr, want string }{
		{"score >= '10'", "1 <nil> 1 0"},
		{"'10' < score", "0 <nil> 1 0"},
		{"score NOT BETWEEN 6 AND '10'", "0 <nil> 1 1"},
		{"score NOT IN (5, MAX(n, 10), 8)", "0 <nil> 1 0"},
		{"score COLLATE NOCASE NOT IN (5, 10)", "0 <nil> 1 0"},
		{"score NOT IN (SELECT m FROM T)", "1 <nil> 1 0"},
		{"score IN (SELECT 5 UNION ALL SELECT 10)", "1 <nil> 0 1"},
		{"score IN (VALUES (5+5),('5'))", "1 0 0 0"},
		{"score != CASE WHEN score IS NULL THEN 0 ELSE 10 END", "0 <nil> 1 1"},
		{"CASE 10 WHEN T.score THEN 1 WHEN 9 THEN 2 ELSE MAX(n, 5) END", "1 5 5 5"},
		{"CASE (T.score)WHEN 5 THEN 2 WHEN '10' THEN 1 ELSE 0 END", "0 0 0 2"},
		{"CASE COALESCE(score, 0) WHEN MAX(n, 10) THEN CASE n WHEN 1 THEN 3 END ELSE 0 END", "3 0 0 0"},
		{"CASE WHEN score <> 10 THEN 1 ELSE 0 END", "0 0 1 1"},
	} {
		checkComparison(t, book(), c.expr, c.want, true)
	}
	wb := book()
	wb.Sheets[0].Set(4, 4, grid.Cell{Kind: grid.Text, Text: "10"})
	wb.Sheets[0].Set(5, 4, grid.Cell{})
	checkComparison(t, wb, "CASE score WHEN 10 THEN 1 ELSE 0 END", "1 0 0 0", true)
	for where, want := range map[string]int64{
		"a.score NOT IN (b.m)":                    10,
		"a.score <> b.m":                          10,
		"CASE a.score WHEN b.m THEN 0 ELSE 1 END": 15,
	} {
		r := ask(t, book(), "SELECT SUM(a.m) FROM T a JOIN T b ON "+where+" WHERE b.n = 2")
		if r.Rows[0][0] != want || len(r.Notes) != 1 {
			t.Errorf("%s: %v %v", where, r.Rows, r.Notes)
		}
	}
}

func TestWordComparisons(t *testing.T) {
	for _, c := range []struct{ expr, want string }{
		{"score = '10'", "0 0 0 0"}, {"'10' <> score", "1 1 1 1"},
		{"score = 'n/a'", "0 1 0 0"}, {"score <> 'other'", "1 1 1 1"},
		{"score <> name", "1 1 1 1"}, {"score = score", "1 1 1 1"},
		{"score = LOWER('N/A')", "0 1 0 0"}, {"score = CAST('n/a' AS TEXT)", "0 1 0 0"},
		{"score = ('n/' || 'a')", "0 1 0 0"}, {"score = IFNULL(NULL,'n/a')", "0 1 0 0"},
		{"score = CASE WHEN n = 2 THEN 'n/a' END", "<nil> 1 <nil> <nil>"},
		{"score NOT IN ('other')", "1 1 1 1"},
		{"score IN (SELECT 'n/a')", "0 1 0 0"}, {"score NOT IN (SELECT name FROM T)", "1 1 1 1"},
		{"CASE score WHEN 'other' THEN 1 ELSE 2 END", "2 2 2 2"},
		{"score IS NOT NULL", "1 1 1 1"},
	} {
		checkComparison(t, book(), c.expr, c.want, false)
	}
	for _, expr := range []string{"score IS NOT 10", "(5 + 5) IS NOT score", "score IS DISTINCT FROM 10"} {
		r := ask(t, book(), "SELECT SUM(m) FROM T WHERE "+expr)
		if r.Rows[0][0] != int64(19) || len(r.Notes) != 1 || !strings.Contains(r.Notes[0], "counts it too") {
			t.Errorf("%s: %v %v", expr, r.Rows, r.Notes)
		}
	}
}

func TestNumbersAndWordsInOneList(t *testing.T) {
	wb := book()
	wb.Sheets[0].Set(4, 4, grid.Cell{Kind: grid.Text, Text: "700x"})
	for _, c := range []struct{ expr, want string }{
		{"score IN ('n/a', 5)", "0 1 0 1"},
		{"score NOT IN (10, 'n/a')", "0 0 1 1"},
		{"score NOT IN (VALUES ('n/a'), (5+5))", "0 0 1 1"},
		{"score NOT IN (SELECT 10 UNION ALL SELECT 'n/a')", "0 0 1 1"},
		{"CASE score WHEN 5 THEN 1 WHEN 'n/a' THEN 2 ELSE 0 END", "0 2 0 1"},
	} {
		r := ask(t, wb, "SELECT "+c.expr+" FROM T")
		var got []string
		for _, row := range r.Rows {
			got = append(got, fmt.Sprint(row[0]))
		}
		if strings.Join(got, " ") != c.want || len(r.Notes) != 1 || !strings.Contains(r.Notes[0], "compare text too") {
			t.Errorf("%s: %v %v, want %s and a mixed choices note", c.expr, r.Rows, r.Notes, c.want)
		}
	}
}
