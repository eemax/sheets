package query

import (
	"fmt"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// Columns carry their collation even when we suppress SQLite's conversions
// for a mixed IN list or CASE. Expressions like trim() have none of their own.
func TestColumnCollation(t *testing.T) {
	wb := book()
	for i, name := range []string{"Lee", "LEE", "ann", "7"} {
		wb.Sheets[0].Set(i+2, 1, grid.Cell{Kind: grid.Text, Text: name})
	}
	const expr = "name IN (7,'LEE')"
	if r := ask(t, wb, "SELECT "+expr+" FROM T"); r.Columns[0] != expr {
		t.Errorf("column name changed to %q", r.Columns[0])
	}
	for q, want := range map[string]string{
		"SELECT name FROM T WHERE name<>upper(name)":                                               "[]",
		"SELECT name FROM T WHERE name COLLATE BINARY<>upper(name) ORDER BY n":                     "[[Lee] [ann]]",
		"SELECT name FROM T WHERE upper(name)<>name COLLATE BINARY ORDER BY n":                     "[[Lee] [ann]]",
		"SELECT count(DISTINCT name), count(DISTINCT name COLLATE BINARY) FROM T":                  "[[3 4]]",
		"SELECT count(DISTINCT trim(name)), count(DISTINCT trim(name) COLLATE sheets_text) FROM T": "[[4 3]]",
		"SELECT count(*) FROM T a JOIN T b ON a.name COLLATE BINARY=b.name":                        "[[4]]",
		"SELECT count(*) FROM T a JOIN T b ON a.name=b.name":                                       "[[6]]",
		"SELECT name FROM T ORDER BY name,n":                                                       "[[7] [ann] [Lee] [LEE]]",
		"SELECT name FROM T ORDER BY name COLLATE BINARY":                                          "[[7] [LEE] [Lee] [ann]]",
		"SELECT name FROM T WHERE name IN (7,'LEE') ORDER BY n":                                    "[[Lee] [LEE]]",
		"SELECT name FROM T WHERE name COLLATE BINARY IN (7,'LEE')":                                "[[LEE]]",
		"SELECT sum(CASE name WHEN 7 THEN 9 WHEN 'LEE' THEN 1 END) FROM T":                         "[[2]]",
		"SELECT sum(CASE name COLLATE BINARY WHEN 7 THEN 9 WHEN 'LEE' THEN 1 END) FROM T":          "[[1]]",
	} {
		if got := fmt.Sprint(ask(t, wb, q).Rows); got != want {
			t.Errorf("%s: %s, want %s", q, got, want)
		}
	}
}

func TestOffsetTimestampNotes(t *testing.T) {
	wb := book()
	for i, stamp := range []string{"2025-03-20T09:30:00Z", "2025-03-20T10:30:00+0000"} {
		wb.Sheets[0].Set(i+2, 1, grid.Cell{Kind: grid.Text, Text: stamp})
	}
	for _, q := range []string{
		"SELECT n FROM T WHERE name >= '2025-03-20 10:00'",
		"SELECT strftime('%H',name) FROM T",
		"SELECT n FROM T ORDER BY name",
	} {
		r := ask(t, wb, q)
		note := strings.Join(r.Notes, "; ")
		for _, want := range []string{"UTC offset", "compar", "sort", "spelling", "date functions", "NULL", "+0000"} {
			if !strings.Contains(note, want) {
				t.Errorf("%s: expected %q in %q", q, want, note)
				break
			}
		}
	}
	if r := ask(t, wb, "SELECT n FROM T"); len(r.Notes) != 0 {
		t.Errorf("notes for unused column: %v", r.Notes)
	}
}
