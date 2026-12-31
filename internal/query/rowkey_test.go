package query

import (
	"fmt"
	"math"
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
