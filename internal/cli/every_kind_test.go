package cli

import (
	"fmt"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// kinds are the values a cell can have, each named: what is a text here reads as something else.
var kinds = []struct {
	name, format string
	value        any // a grid.Cell's Text for an error or a formula with "err " or "=" before it
}{
	{"whole", "", 42}, {"decimal", "", .1}, {"negative", "", -1234567.891}, {"small", "", 1e-9}, {"large", "", 1.5e300},
	{"text", "", "abc"}, {"lines", "", "two\nlines, \"quoted\"\tand a tab"}, {"quote", "", "'x"}, {"spaces", "", " a "},
	{"text that is a date", "", "2024-02-29"}, {"text that is a time", "", "36:00"}, {"text that is a number", "", "1200"},
	{"text that is an id", "", "0012"}, {"text that is TRUE", "", "TRUE"}, {"text that is a percentage", "", "12.5%"},
	{"text that is money", "", "$5"}, {"text that is an error", "", "#N/A"}, {"text that is a formula", "", "=B2"}, {"digits", "", "12345678901234567890"},
	{"date", "yyyy-mm-dd", 45351}, {"date and time", "yyyy-mm-dd hh:mm:ss", 45351.57303240741}, {"moment", "yyyy-mm-dd hh:mm", 45351.123456789}, {"time", "hh:mm", .3958333333333333},
	{"elapsed", "[h]:mm", 1.5}, {"minutes", "[m]:ss", .0625}, {"less than no time", "[h]:mm", -.25}, {"date with its time hidden", "yyyy-mm-dd", 45351.5},
	{"percentage", "0.0%", .125}, {"money", "$#,##0.00", 1234.5}, {"decimals hidden", "0", 2.75},
	{"yes", "", true}, {"no", "", false}, {"error", "", "err #N/A"}, {"other error", "", "err #DIV/0!"}, {"old date", "", "1850-05-04"},
	{"blank", "", nil}, {"empty text", "", ""}, {"unknown", "", "=CUBEVALUE(\"a\",\"b\")"},
}

func everyKind(t *testing.T, path string) {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	ok := func(err error) {
		if err != nil {
			t.Fatal(err)
		}
	}
	ok(f.SetSheetName("Sheet1", "From"))
	ok(f.SetSheetRow("From", "A1", &[]any{"Kind", "Value"}))
	for i, k := range kinds {
		at := fmt.Sprintf("B%d", i+2)
		ok(f.SetCellValue("From", fmt.Sprintf("A%d", i+2), k.name))
		text, isText := k.value.(string)
		switch {
		case k.value == nil:
		case isText && strings.HasPrefix(text, "err "):
			ok(f.SetCellFormula("From", at, text[4:]))
		case k.name == "unknown":
			ok(f.SetCellFormula("From", at, text[1:]))
		case isText:
			ok(f.SetCellStr("From", at, text))
		default:
			ok(f.SetCellValue("From", at, k.value))
		}
		if k.format != "" {
			id, err := f.NewStyle(&excelize.Style{CustomNumFmt: &k.format})
			ok(err)
			ok(f.SetCellStyle("From", at, at, id))
		}
	}
	ok(f.SaveAs(path))
}

// heldAs is a value as a person has it: its kind, and what it is.
func heldAs(wb *grid.Workbook, s *grid.Sheet, row, col int) string {
	c := wb.Value(s, row, col)
	switch {
	case c == nil || c.IsEmpty() || c.Kind == grid.Text && c.Text == "" && c.Formula == "":
		return "nothing"
	case c.Pending:
		return "unknown"
	case c.Kind == grid.Number:
		f := wb.FormatOf(c)
		kind := "number"
		if f.Kind.IsTemporal() {
			kind = "moment"
			if f.Elapsed != grid.NotElapsed {
				kind = "elapsed"
			}
			return fmt.Sprintf("%s %.6f", kind, c.Num) // to a tenth of a second
		}
		return fmt.Sprintf("%s %v", kind, c.Num)
	case c.Kind == grid.Bool:
		return fmt.Sprint(c.Bool)
	case c.Kind == grid.Error:
		return "error " + c.Text
	}
	return "text " + c.Text
}

// TestEveryKindGoesAlong has a value of every kind go through every command that takes values
// from one place to another. Each is there what it was, or the command says of its cell that it
// is not, or refuses.
func TestEveryKindGoesAlong(t *testing.T) {
	const query = `SELECT * FROM "From"`
	type route struct {
		name  string
		steps [][]string // $ stands for the folder; "<" takes what the command before printed
		to    string     // file!sheet
		row   int        // where the values begin, 2 where 0
		plain bool       // Excel gives a script the bare number of a date
		bare  bool       // through a text, where 9:00 is a time whichever way it counts, and SQL has 1 for TRUE
	}
	routes := []route{
		{name: "copy", steps: [][]string{{"copy", "$a.xlsx", "From!A1:B99", "To!A1"}}, to: "a.xlsx!To"},
		{name: "copy --values", steps: [][]string{{"copy", "$a.xlsx", "From!A1:B99", "To!A1", "--values"}, {"copy", "$a.xlsx", "From!A1:B99", "To!A1", "--format"}}, to: "a.xlsx!To"},
		{name: "move", steps: [][]string{{"move", "$a.xlsx", "From!A1:B99", "To!A1"}}, to: "a.xlsx!To"},
		{name: "sort", steps: [][]string{{"set", "$a.xlsx", "From!C1", "N", "From!C2:C99", "=ROW()"}, {"sort", "$a.xlsx", "From!A2:B99", "A:desc"}, {"sort", "$a.xlsx", "From!A2:B99", "A"}}, to: "a.xlsx!From", row: -1},
		{name: "rows insert", steps: [][]string{{"rows", "insert", "$a.xlsx", "From!2"}}, to: "a.xlsx!From", row: 3},
		{name: "sheet copy", steps: [][]string{{"sheet", "copy", "$a.xlsx", "From", "To"}}, to: "a.xlsx!To"},
		{name: "sheet copy --from", steps: [][]string{{"sheet", "copy", "$b.xlsx", "From", "To", "--from", "$a.xlsx"}}, to: "b.xlsx!To"},
		{name: "query --into", steps: [][]string{{"query", "$a.xlsx", query, "--into", "To"}}, to: "a.xlsx!To"},
		{name: "query --into, unknown left out", steps: [][]string{{"query", "$a.xlsx", query, "--into", "To", "--leave-out-unknown"}}, to: "a.xlsx!To"},
		{name: "query of names", steps: [][]string{{"query", "$a.xlsx", `SELECT f.Kind, f.Value AS Held FROM "From" f ORDER BY f._row`, "--into", "To", "--leave-out-unknown"}}, to: "a.xlsx!To"},
		{name: "query within", steps: [][]string{{"query", "$a.xlsx", `WITH x AS (SELECT * FROM "From" LIMIT 999) SELECT Kind, Value FROM (SELECT * FROM x)`, "--into", "To", "--leave-out-unknown"}}, to: "a.xlsx!To"},
		{name: "query --with", steps: [][]string{{"query", "$b.xlsx", `SELECT * FROM a."From"`, "--with", "$a.xlsx", "--into", "To", "--leave-out-unknown"}}, to: "b.xlsx!To"},
		{name: "query, joined", steps: [][]string{{"query", "$a.xlsx", `SELECT x.Kind, y.Value FROM "From" x JOIN "From" y USING (Kind) ORDER BY x._row`, "--into", "To", "--leave-out-unknown"}}, to: "a.xlsx!To"},
		{name: "query to CSV and written", bare: true, steps: [][]string{{"query", "$a.xlsx", query, "--format", "csv"}, {"write", "$b.xlsx", "To", "<"}}, to: "b.xlsx!To"},
		{name: "read to CSV and written", bare: true, steps: [][]string{{"read", "$a.xlsx", "From", "--format", "csv"}, {"write", "$b.xlsx", "To", "<"}}, to: "b.xlsx!To"},
		{name: "convert there and back", bare: true, steps: [][]string{{"convert", "$a.xlsx", "$c.csv", "--leave-out-unknown"}, {"convert", "$c.csv", "$d.xlsx"}}, to: "d.xlsx!c"},
		{name: "convert, delimited", bare: true, steps: [][]string{{"convert", "$a.xlsx", "$c.csv", "--delimiter", ";", "--leave-out-unknown"}, {"convert", "$c.csv", "$d.xlsx"}}, to: "d.xlsx!c"},
		{name: "convert to TSV", bare: true, steps: [][]string{{"convert", "$a.xlsx", "$c.tsv", "--leave-out-unknown"}, {"convert", "$c.tsv", "$d.xlsx"}}, to: "d.xlsx!c"},
		{name: "convert and write -i", bare: true, steps: [][]string{{"convert", "$a.xlsx", "$c.csv", "--leave-out-unknown"}, {"write", "$b.xlsx", "To", "-i", "$c.csv"}}, to: "b.xlsx!To"},
		{name: "convert and sheet copy --from", bare: true, steps: [][]string{{"convert", "$a.xlsx", "$c.csv", "--leave-out-unknown"}, {"sheet", "copy", "$b.xlsx", "c", "To", "--from", "$c.csv"}}, to: "b.xlsx!To"},
		{name: "convert, then an edit", bare: true, steps: [][]string{{"convert", "$a.xlsx", "$c.csv", "--leave-out-unknown"}, {"set", "$c.csv", "A1", "Sort"}, {"convert", "$c.csv", "$d.xlsx"}}, to: "d.xlsx!c"},
		{name: "convert and query", bare: true, steps: [][]string{{"convert", "$a.xlsx", "$c.csv", "--leave-out-unknown"}, {"query", "$c.csv", "SELECT * FROM c", "--into", "c!A1"}, {"convert", "$c.csv", "$d.xlsx"}}, to: "d.xlsx!c"},
		{name: "script", plain: true, steps: [][]string{{"script", "$a.xlsx", "--leave-out-unknown", "-e", `workbook.addWorksheet("To").getRange("A1:B99").setValues(workbook.getWorksheet("From").getRange("A1:B99").getValues())`}}, to: "a.xlsx!To"},
		{name: "script, copied", steps: [][]string{{"script", "$a.xlsx", "-e", `workbook.addWorksheet("To").getRange("A1").copyFrom("From!A1:B99")`}}, to: "a.xlsx!To"},
	}
	for _, r := range routes {
		t.Run(r.name, func(t *testing.T) {
			dir := t.TempDir() + "/"
			everyKind(t, dir+"a.xlsx")
			was, err := book.Open(dir + "a.xlsx")
			if err != nil {
				t.Fatal(err)
			}
			blank := excelize.NewFile()
			if err := blank.SaveAs(dir + "b.xlsx"); err != nil {
				t.Fatal(err)
			}
			if out, code := runCLI("", "sheet", "add", dir+"a.xlsx", "To"); code != 0 {
				t.Fatal(out)
			}
			if strings.Contains(r.name, "sheet copy") || strings.HasPrefix(r.name, "script") {
				runCLI("", "sheet", "delete", dir+"a.xlsx", "To")
			}
			said, before := "", ""
			for _, step := range r.steps {
				in := ""
				args := slices.Clone(step)
				if n := len(args) - 1; args[n] == "<" {
					args, in = args[:n], before
				}
				for i, a := range args {
					if strings.HasPrefix(a, "$") {
						args[i] = dir + a[1:]
					}
				}
				var out, errs strings.Builder
				code := Main(args, strings.NewReader(in), &out, &errs)
				if before = out.String(); in == "" && args[0] != "read" && !(args[0] == "query" && strings.Contains(r.name, "CSV")) {
					said += out.String()
				}
				said += errs.String()
				if code != 0 {
					if !strings.Contains(r.name, "--") || strings.Contains(r.name, "left out") || !strings.Contains(said, fmt.Sprintf("B%d", len(kinds)+1)) {
						t.Fatalf("%v: %s", args, said)
					}
					return // refused, for the unknown value it names
				}
			}
			file, sheet, _ := strings.Cut(r.to, "!")
			now, err := book.Open(dir + file)
			if err != nil {
				t.Fatal(err)
			}
			rows := map[string]int{}
			s := now.Sheet(sheet)
			for row := 1; row <= s.Used().R2; row++ {
				rows[s.Get(row, 1).Text] = row
			}
			for i, k := range kinds {
				if k.name == "quote" && strings.Contains(r.name, "write") {
					continue // ' marks a text where rows are typed, a CSV file's too
				}
				from := heldAs(was, was.Sheet("From"), i+2, 2)
				row := rows[k.name]
				if row == 0 {
					t.Errorf("%s is gone", k.name)
					continue
				}
				to := heldAs(now, s, row, 2)
				if r.bare && now.Value(s, row, 2) != nil {
					if n := now.Value(s, row, 2).Num; n >= 0 && n < 1 {
						from = strings.Replace(from, "elapsed", "moment", 1)
					}
					if strings.HasPrefix(r.name, "query") {
						from = strings.NewReplacer("true", "number 1", "false", "number 0").Replace(from)
					}
				}
				if from == to || r.plain && strings.Fields(to)[0] == "number" && strings.HasSuffix(fmt.Sprintf("%.6f", now.Value(s, row, 2).Num), strings.Fields(from)[1]) {
					continue
				}
				if !strings.Contains(said, fmt.Sprintf("B%d", i+2)) && !strings.Contains(said, fmt.Sprintf("B%d", row)) && !strings.Contains(said, fmt.Sprintf("row %d of", i+1)) {
					t.Errorf("%s: %s became %s, and nothing says so", k.name, from, to)
				}
			}
			if t.Failed() {
				t.Log(said)
			}
		})
	}
}
