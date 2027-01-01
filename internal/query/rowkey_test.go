package query

import (
	"fmt"
	"math"
	"slices"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestQueryRowKeys(t *testing.T) {
	wb := book()
	s := wb.Sheets[0]
	text := func(v string) grid.Cell { return grid.Cell{Kind: grid.Text, Text: v} }
	number := func(v float64) grid.Cell { return grid.Cell{Kind: grid.Number, Num: v} }
	for i, row := range [][2]grid.Cell{
		{text("x\x00y"), text("z")},
		{text("x"), text("y\x00z")},
		{text("x\x00Y"), text("Z")},
		{text("x\x00z"), text("z")},
		{text("ß"), text("É")},
		{text("SS"), text("e\u0301")},
		{number(1e-8), text("a")},
		{number(1.0000001e-8), text("a")},
		{number(.3), text("a")},
		{number(math.Nextafter(.3, 1)), text("a")},
		{number(1), text("a")},
		{text("1"), text("a")},
	} {
		s.Set(i+2, 1, row[0])
		s.Set(i+2, 2, row[1])
	}
	for q, want := range map[string]string{
		"SELECT count(*) FROM (SELECT name,n FROM T GROUP BY name,n)":                "[[10]]",
		"SELECT count(*) FROM (SELECT DISTINCT name,n FROM T)":                       "[[10]]",
		"SELECT count(*) FROM (SELECT name,n FROM T GROUP BY name COLLATE BINARY,n)": "[[12]]",
		"SELECT count(*) FROM T a JOIN T b USING(name,n)":                            "[[16]]",
		"SELECT count(*) FROM T a JOIN T b ON a.name=b.name AND a.n=b.n":             "[[16]]",
	} {
		if got := fmt.Sprint(ask(t, wb, q).Rows); got != want {
			t.Errorf("%s: %s, want %s", q, got, want)
		}
	}
}

func TestMixedUnionNames(t *testing.T) {
	wb := book()
	for _, q := range []string{
		"WITH x AS (SELECT score FROM T UNION ALL SELECT n FROM T) SELECT * FROM x ORDER BY 1 DESC LIMIT 1",
		"WITH x AS (SELECT score AS points FROM T) SELECT * FROM x UNION ALL SELECT n FROM T ORDER BY points DESC LIMIT 1",
		"WITH x AS (SELECT score FROM T UNION ALL SELECT n FROM T) SELECT score FROM x ORDER BY score DESC LIMIT 1",
		"WITH x AS (SELECT score AS points FROM T) SELECT points FROM x UNION ALL SELECT n FROM T ORDER BY points DESC LIMIT 1",
		"WITH x AS (SELECT score AS points FROM T UNION ALL SELECT n FROM T) SELECT * FROM x ORDER BY points DESC LIMIT 1",
		"WITH x(points) AS (SELECT score FROM T UNION ALL SELECT n FROM T) SELECT * FROM x ORDER BY points DESC LIMIT 1",
		"WITH x AS (SELECT score AS points FROM T) SELECT points FROM x UNION ALL SELECT n FROM T ORDER BY 1 DESC LIMIT 1",
		"WITH x AS (SELECT score AS points FROM T UNION ALL SELECT n FROM T) SELECT x.points FROM x ORDER BY x.points DESC LIMIT 1",
		"SELECT T.score FROM T UNION SELECT n FROM T ORDER BY T.score DESC LIMIT 1",
		"SELECT score AS [År] FROM T UNION ALL SELECT n FROM T ORDER BY [År] DESC LIMIT 1",
		"SELECT n AS [År] FROM T UNION ALL SELECT score AS other FROM T ORDER BY other DESC LIMIT 1",
		"SELECT t.score AS points FROM T t UNION ALL SELECT n FROM T ORDER BY points DESC LIMIT 1",
	} {
		r := ask(t, wb, q)
		if got := fmt.Sprint(r.Rows); got != "[[30]]" {
			t.Errorf("%s: %s, want 30; %v", q, got, r.Notes)
		}
		table, _ := Tables(wb, nil)
		if got := unwrapped(examine(t.Context(), q, table).asked()); got != q {
			t.Errorf("%s: came back as %s", q, got)
		}
	}
}

func TestMixedUnionBooks(t *testing.T) {
	var tables []*Table
	for _, name := range []string{"now", "earlier"} {
		wb := book()
		if name == "now" {
			for row := 2; row <= 5; row++ {
				wb.Sheets[0].Set(row, 4, grid.Cell{Kind: grid.Number, Num: float64(row)})
			}
		} else {
			wb.Sheets[0].Set(1, 4, grid.Cell{Kind: grid.Text, Text: "points"})
		}
		ts, err := Tables(wb, nil)
		if err != nil {
			t.Fatal(err)
		}
		if err := Name(name, ts, nil); err != nil {
			t.Fatal(err)
		}
		tables = append(tables, ts...)
	}
	for _, q := range []string{
		"SELECT score FROM now.T UNION SELECT points FROM earlier.T ORDER BY score DESC LIMIT 1",
		"SELECT * FROM now.T UNION SELECT * FROM earlier.T ORDER BY score DESC LIMIT 1",
		"SELECT a.* FROM now.T a UNION ALL SELECT b.* FROM earlier.T b ORDER BY score DESC LIMIT 1",
		"SELECT 1 AS source, * FROM now.T UNION ALL SELECT 2, * FROM earlier.T ORDER BY points DESC LIMIT 1",
	} {
		r, err := Run(tables, q, 0, "now")
		if err != nil {
			t.Fatal(err)
		}
		if i := slices.Index(r.Columns, "score"); len(r.Rows) != 1 || i < 0 || r.Rows[0][i] != int64(30) {
			t.Errorf("%s: %v; %v", q, r.Rows, r.Notes)
		}
		if got := unwrapped(examine(t.Context(), q, tables).asked()); got != q {
			t.Errorf("%s: came back as %s", q, got)
		}
	}
}
