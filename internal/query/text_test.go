package query

import (
	"fmt"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func withCodes() *grid.Workbook {
	wb := book()
	s := wb.Sheets[0]
	for i, text := range []string{"7", "007", "12E5", "n/a"} {
		s.Set(i+3, 4, grid.Cell{Kind: grid.Text, Text: text})
		s.Set(i+2, 1, grid.Cell{Kind: grid.Text, Text: text})
	}
	s.Set(7, 4, grid.Cell{Kind: grid.Number, Num: 2})
	for i := 2; i <= 7; i++ {
		s.Set(i, 3, grid.Cell{Kind: grid.Number, Num: 7})
	}
	return wb
}

func TestNumericText(t *testing.T) {
	wb := withCodes()
	for expr, want := range map[string]string{
		"sum(score), avg(score), min(score), max(score), total(score)":                            "12 6 2 10 12",
		"sum(distinct score), max((score)), max(score collate nocase)":                            "12 10 10",
		"sum(round(score,2)), sum(abs(score)), sum(score+0), sum(score*2)":                        "12 12 12 24",
		"sum(score order by name), count(score), count(score+0)":                                  "12 6 2",
		"sum(case when 1 then score end), max(case when 1 then score end)":                        "12 10",
		"max(coalesce(score,99)), max(ifnull(score,9))":                                           "10 10",
		"sum(score=7), sum(7=score), sum(score<>7), sum(score<>m)":                                "0 0 2 2",
		"sum(score='7'), sum(score > 1), sum(7 < score), sum(score between 1 and 7)":              "1 2 1 1",
		"sum(m in (name)), sum(name in (m)), sum(m is name), sum(name is m)":                      "<nil> <nil> 0 0",
		"sum(score in (7)), sum(7 in (score)), sum(score not in(7,10))":                           "0 0 1",
		"sum(case score when 7 then 1 else 0 end), sum(case 7 when score then 1 else 0 end)":      "0 0",
		"sum(case score when 7 then 1 when 'n/a' then 2 else 0 end)":                              "2",
		"sum(case 7 when score then 1 when 'x' then 2 else 0 end)":                                "0",
		"sum(score in (7, 'n/a')), sum(7 in (score, 'x'))":                                        "1 0",
		"sum(score in (cast(7 as real),'n/a')), sum(cast(7 as real) in (score,'x'))":              "1 0",
		"sum(score in (select 7 union all select 'n/a'))":                                         "1",
		"sum(score in (values(7),('n/a')))":                                                       "1",
		"sum(score in (select m from T)), sum(score in (select m from T union all select 'n/a'))": "0 1",
	} {
		r := ask(t, wb, "SELECT "+expr+" FROM T")
		got, note := fmt.Sprint(r.Rows), strings.Join(r.Notes, "; ")
		if got != "[["+want+"]]" || !strings.Contains(note, "text cells: 4, numeric-looking: 3") || !strings.Contains(note, "CAST(") {
			t.Errorf("%s: %s, want %s; %s", expr, got, want, note)
		}
	}
}

// A number, the text that spells it, and other spellings of that
// text are different keys. Test row numbers so "7" cannot pass for 7.
func TestQuotedKeys(t *testing.T) {
	wb := withCodes()
	s := wb.Sheets[0]
	s.Set(2, 4, grid.Cell{Kind: grid.Number, Num: 7})
	s.Set(7, 4, grid.Cell{Kind: grid.Number, Num: 1200000})
	for where, want := range map[string]string{
		"score = (SELECT '007')":                               "4",
		"score = CASE WHEN n=3 THEN '007' ELSE 'no' END":       "4",
		"score = '007'":                                        "4",
		"'7' == score":                                         "3",
		"score <> '7'":                                         "2,4,5,6,7",
		"score IS '007'":                                       "4",
		"'12E5' IS NOT DISTINCT FROM score":                    "5",
		"score IN ('007','12E5')":                              "4,5",
		"score NOT IN ('007','12E5')":                          "2,3,6,7",
		"'007' IN (score)":                                     "4",
		"score IN (SELECT '007' UNION ALL SELECT '12E5')":      "4,5",
		"score IN (VALUES ('007'),('12E5'))":                   "4,5",
		"score IN (7,'007')":                                   "2,4",
		"name IN (7,'007')":                                    "3",
		"CASE score WHEN 7 THEN 0 WHEN '007' THEN 1 END":       "4",
		"CASE '007' WHEN score THEN 1 END":                     "4",
		"CASE WHEN score='007' THEN 1 END":                     "4",
		"CASE name WHEN 7 THEN 0 WHEN '007' THEN 0 ELSE 1 END": "2,4,5,6,7",
		"CASE name WHEN 7 THEN 0 ELSE 1 END":                   "2,3,4,5,6,7",
		"CASE 7 WHEN name THEN 0 ELSE 1 END":                   "2,3,4,5,6,7",
	} {
		r := ask(t, wb, "SELECT group_concat(_row ORDER BY _row) FROM T WHERE "+where)
		if r.Rows[0][0] != want || strings.Contains(where, "'") && strings.Contains(strings.Join(r.Notes, "; "), "leave text out") {
			t.Errorf("%s: %v, want %s; %v", where, r.Rows, want, r.Notes)
		}
	}
}

func TestTextKeysInJoins(t *testing.T) {
	wb := withCodes()
	wb.Sheets[0].Set(2, 4, grid.Cell{Kind: grid.Number, Num: 7})
	keys := grid.NewSheet("K")
	wb.Sheets = append(wb.Sheets, keys)
	for i, value := range []string{"score", "007", "7", "12E5"} {
		keys.Set(i+1, 1, grid.Cell{Kind: grid.Text, Text: value})
	}
	for join, want := range map[string]string{
		"USING(score)": "3,4,5",
		"ON CASE WHEN T.n=3 THEN '007' ELSE 7 END = K.score": "4",
		"ON T.score = K.score":                               "3,4,5",
		"ON T.score IS K.score":                              "3,4,5",
		"ON T.score IN (K.score)":                            "3,4,5",
		"ON K.score = T.score AND T.score = '007'":           "4",
		"ON CASE T.score WHEN K.score THEN 1 ELSE 0 END":     "3,4,5",
	} {
		r := ask(t, wb, "SELECT group_concat(T._row ORDER BY T._row) FROM T JOIN K "+join)
		if r.Rows[0][0] != want {
			t.Errorf("%s: %v, want %s; %v", join, r.Rows, want, r.Notes)
		}
	}
}

func TestNamedTextKey(t *testing.T) {
	for _, q := range []string{
		"SELECT score FROM T JOIN (SELECT '007' AS code) AS k ON T.score = k.code",
		"WITH k(code) AS (SELECT '007') SELECT score FROM T JOIN k ON k.code = T.score",
		"WITH k(code) AS (VALUES ('007')) SELECT score FROM T JOIN k ON k.code = T.score",
		"WITH k(code) AS (SELECT '007') SELECT score FROM T WHERE score IN (SELECT code FROM k)",
		"WITH k(code) AS (VALUES (7), ('007')) SELECT score FROM T JOIN k ON k.code=T.score",
	} {
		r := ask(t, withCodes(), q)
		if len(r.Rows) != 1 || r.Rows[0][0] != "007" {
			t.Errorf("%s: %v; %v", q, r.Rows, r.Notes)
		}
	}
}

func TestNamedKeyKeepsTypes(t *testing.T) {
	for key, want := range map[string]int64{"T.m": 6, "T.name": 1} {
		q := "WITH k(code) AS (VALUES (7), ('007')) SELECT count(*) FROM T JOIN k ON k.code=" + key
		if r := ask(t, withCodes(), q); r.Rows[0][0] != want {
			t.Errorf("%s: %v; %v", q, r.Rows, r.Notes)
		}
	}
}

func TestTextLikeTheNumberSought(t *testing.T) {
	wb := withCodes()
	for where, want := range map[string]string{
		"score=7":                 "read as 7: 2, first at D3",
		"score=12E5":              "read as 12E5: 1, first at D5",
		"1200000 == name;":        "read as 1200000: 1, first at A4",
		"score=2":                 "",
		"score='7'":               "",
		"score=7 AND n=10":        "",
		"score=7*2":               "",
		"score<>7":                "",
		"score=cast('7' as real)": "",
	} {
		r := ask(t, wb, "SELECT score FROM T WHERE "+where)
		notes := strings.Join(r.Notes, "; ")
		if !strings.Contains(notes, want) || want == "" && strings.Contains(notes, "read as ") {
			t.Errorf("%s: %s, want %q", where, notes, want)
		}
	}
}

func TestCastCountsText(t *testing.T) {
	for expr, want := range map[string]string{
		"sum(cast(score as real)), max(cast(score as numeric)), avg(cast(score as real))":  "1.200026e+06 1200000 240005.2",
		"sum(cast(score as real)=7), sum(7=cast(score as real))":                           "2 2",
		"sum(cast(score as real) in (7)), sum(case cast(score as real) when 7 then 1 end)": "2 2",
		"sum(cast(score as text)='007'), sum(case when 1 then cast(score as real) end)":    "1 1.200026e+06",
		"sum(cast(score as real) + 0), sum(round(cast(score as real),2))":                  "1.200026e+06 1.200026e+06",
	} {
		r := ask(t, withCodes(), "SELECT "+expr+" FROM T")
		if got := fmt.Sprint(r.Rows); got != "[["+want+"]]" || len(r.Notes) > 0 {
			t.Errorf("%s: %s, want %s; %v", expr, got, want, r.Notes)
		}
	}
}

func TestMixedResults(t *testing.T) {
	for expr, want := range map[string]string{
		"max(case when n=1 then n else '007' end)":     "1",
		"sum(case when n=1 then '007' else n end)":     "9",
		"sum(iif(n=1,'007',n))":                        "9",
		"sum((case when n=1 then '007' else n end)=7)": "0",
		"sum(7=(case when n=1 then '007' else n end))": "0",
	} {
		r := ask(t, book(), "SELECT "+expr+" FROM T")
		if got := fmt.Sprint(r.Rows); got != "[["+want+"]]" || len(r.Notes) == 0 {
			t.Errorf("%s: %s, want %s; %v", expr, got, want, r.Notes)
		}
	}
}

func TestNumericTextJoins(t *testing.T) {
	wb := withCodes()
	keys := grid.NewSheet("K")
	wb.Sheets = append(wb.Sheets, keys)
	keys.Set(1, 1, grid.Cell{Kind: grid.Text, Text: "score"})
	keys.Set(2, 1, grid.Cell{Kind: grid.Number, Num: 7})
	keys.Set(3, 1, grid.Cell{Kind: grid.Number, Num: 10})
	for from, want := range map[string]int64{
		"T join K using(score)":                     1,
		"K join T using(score)":                     1,
		"K natural join T":                          1,
		"T join K on T.score=K.score":               1,
		"K k join T t on t.score=k.score":           1,
		"K join T on K.score=T.name":                0,
		"T join K on cast(T.score as real)=K.score": 3,
		"T join K on T.score=cast(K.score as text)": 1,
		"T join T b on b.m=T.score":                 0,
		"T join T b on b.m=T.name":                  0,
	} {
		r := ask(t, wb, "SELECT count(*) FROM "+from)
		if got := r.Rows[0][0]; got != want || (len(r.Notes) == 0) != strings.Contains(from, "cast") {
			t.Errorf("%s: %v, want %d; %v", from, got, want, r.Notes)
		}
	}
}

func TestUnionOrder(t *testing.T) {
	wb := withCodes()
	for q, want := range map[string]string{
		"SELECT score FROM T UNION SELECT m FROM T ORDER BY score DESC LIMIT 1":                                       "[[10]]",
		"SELECT score AS x FROM T UNION ALL SELECT m FROM T ORDER BY x DESC LIMIT 2 OFFSET 1":                         "[[7] [7]]",
		"SELECT m FROM T UNION SELECT score FROM T ORDER BY m DESC LIMIT 1":                                           "[[10]]",
		"SELECT m FROM T UNION SELECT score FROM T ORDER BY score DESC LIMIT 1":                                       "[[10]]",
		"SELECT n AS v FROM T UNION ALL SELECT 'n/a' ORDER BY v DESC LIMIT 1":                                         "[[4]]",
		"SELECT 7 AS v UNION ALL SELECT '007' ORDER BY v DESC LIMIT 1":                                                "[[7]]",
		"SELECT score AS x FROM T UNION ALL SELECT NULL ORDER BY x DESC NULLS FIRST LIMIT 2":                          "[[<nil>] [10]]",
		"SELECT score AS x FROM T UNION ALL SELECT NULL ORDER BY x DESC NULLS LAST LIMIT 2":                           "[[10] [2]]",
		"SELECT score AS [My value] FROM T UNION ALL SELECT m FROM T ORDER BY [My value] COLLATE NOCASE DESC LIMIT 1": "[[10]]",
		"SELECT score AS x FROM T UNION ALL SELECT m FROM T ORDER BY 1 DESC LIMIT 1":                                  "[[10]]",
		"SELECT score, n FROM T UNION ALL SELECT m, n FROM T ORDER BY score DESC, n DESC LIMIT 2":                     "[[10 1] [7 4]]",
		"SELECT n, score FROM T UNION ALL SELECT n, m FROM T ORDER BY n, score DESC LIMIT 2":                          "[[<nil> 7] [<nil> 7]]",
		"WITH x AS (SELECT score AS y FROM T UNION SELECT m FROM T ORDER BY y DESC LIMIT 1) SELECT y FROM x":          "[[10]]",
		"SELECT (SELECT score FROM T UNION SELECT m FROM T ORDER BY score DESC LIMIT 1)":                              "[[10]]",
	} {
		r := ask(t, wb, q)
		if got := fmt.Sprint(r.Rows); got != want || strings.Contains(fmt.Sprint(r.Columns), "sheets_") {
			t.Errorf("%s: %s, want %s; %v %v", q, got, want, r.Columns, r.Notes)
		}
	}
}

func TestNumberOnly(t *testing.T) {
	for q, want := range map[string]string{
		"SELECT sum(n),avg(n),max(n),min(n),count(n) FROM T":                              "[[10 2.5 4 1 4]]",
		"SELECT sum(n='2'), sum(n in (1,2)), sum(case n when 1 then 1 else 0 end) FROM T": "[[1 2 1]]",
		"SELECT n FROM T UNION ALL SELECT m FROM T ORDER BY n DESC LIMIT 2":               "[[7] [7]]",
		"SELECT count(*) FROM T a JOIN T b ON a.n=b.n":                                    "[[4]]",
		"SELECT sum(v) FROM (SELECT CAST(score AS REAL) AS v FROM T)":                     "[[1.200026e+06]]",
		"WITH x(v) AS (SELECT CAST(score AS REAL) FROM T) SELECT sum(v) FROM x":           "[[1.200026e+06]]",
	} {
		r := ask(t, withCodes(), q)
		if got := fmt.Sprint(r.Rows); got != want || len(r.Notes) != 0 {
			t.Errorf("%s: %s, want %s; %v", q, got, want, r.Notes)
		}
	}
}

func TestMixedChoicesNameBothSides(t *testing.T) {
	for _, expr := range []string{
		"score IN (name, 7, 'n/a')", "name IN (score, 7, 'n/a')",
		"CASE score WHEN name THEN 1 WHEN 7 THEN 2 WHEN 'n/a' THEN 3 END",
		"CASE name WHEN score THEN 1 WHEN 7 THEN 2 WHEN 'n/a' THEN 3 END",
	} {
		r := ask(t, withCodes(), "SELECT "+expr+" FROM T")
		notes := strings.Join(r.Notes, "; ")
		if !strings.Contains(notes, "name holds text") || !strings.Contains(notes, "score holds text") || strings.Count(notes, "mixed choices") != 2 {
			t.Errorf("%s: %s", expr, notes)
		}
	}
}

func TestQuotedKeyExcludesNumbers(t *testing.T) {
	wb := withCodes()
	wb.Sheets[0].Set(2, 4, grid.Cell{Kind: grid.Number, Num: 7})
	for where, want := range map[string]string{
		"score='7'":        "Numeric cells equal to 7: 1, first at D2",
		"'007'==score":     "Numeric cells equal to 7: 1, first at D2",
		"score='2'":        "Numeric cells equal to 2: 1, first at D7",
		"score='8'":        "",
		"m='7'":            "",
		"score=7":          "",
		"score='7' OR m=1": "",
	} {
		r := ask(t, wb, "SELECT score FROM T WHERE "+where)
		notes := strings.Join(r.Notes, " ")
		if !strings.Contains(notes, want) || want == "" && strings.Contains(notes, "Numeric cells equal") {
			t.Errorf("%s: %q, want %q", where, notes, want)
		}
		if where == "score='2'" && len(r.Rows) != 0 {
			t.Fatal(r.Rows)
		}
	}
}
