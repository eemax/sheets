package xlsx

import (
	"fmt"
	"os"
	"regexp"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/scripts/oracle/excel"
	"github.com/xuri/excelize/v2"
)

const casesDir = "../engine/testdata/excel/"

// typedBook is the data of the recorded cases, with a sheet T to type on.
func typedBook(t testing.TB) []byte {
	t.Helper()
	data, err := excel.ReadData(casesDir + "cases/data.txt")
	if err != nil {
		t.Fatal(err)
	}
	b, err := excel.CaseBook(data, []excel.Case{{Family: "T", Cell: "A1", Formula: "1", Own: true}})
	if err != nil {
		t.Fatal(err)
	}
	return b
}

// listed is a line of a list of formulas: what is said of one, and what
// sheets gives for it, "" where the list does not say.
type listed struct{ why, gives string }

// formulasIn lists the formulas of a file: why, the formula, and what sheets
// gives, tabs between.
func formulasIn(t testing.TB, file string) map[string]listed {
	t.Helper()
	b, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	out := map[string]listed{}
	for _, l := range strings.Split(string(b), "\n") {
		if f := strings.Split(l, "\t"); len(f) > 1 && !strings.HasPrefix(l, "#") {
			out[strings.TrimLeft(f[1], "~=")] = listed{f[0], strings.Join(f[2:], "\t")}
		}
	}
	return out
}

// asListed tells whether a result is what a list says sheets gives, in a row.
func (l listed) asListed(got excel.Grid, row int) bool {
	gives := strings.NewReplacer("row-1", fmt.Sprint(row-1), "row", fmt.Sprint(row)).Replace(l.gives)
	g, err := excel.ParseGrid(gives)
	return err == nil && l.gives != "" && excel.CompareGrids(got, g) != excel.Differs
}

// deep are the formulas that go as deep or as far as Excel does. TestExcelRecorded
// computes them; here a workbook of thousands of formulas, worked out several times
// over, would run out of the time a command takes for it.
var deep = regexp.MustCompile(`CountTo\(\d{4}|Forever|f\(f,|104857|VSTACK\(a,a\)|1638[45]|SEQUENCE\(\d{6}`)

// TestTypedAsExcel types every formula of the recorded cases, and holds both
// editors to what desktop Excel did with it: the result it shows, or none
// where the engine does not know it, and how it is stored.
func TestTypedAsExcel(t *testing.T) {
	noClock(t)
	b, err := os.ReadFile("testdata/excel-typed.txt")
	if err != nil {
		t.Fatal(err)
	}
	answers, err := excel.ParseTyped(b)
	if err != nil {
		t.Fatal(err)
	}
	book := typedBook(t)
	known := formulasIn(t, casesDir+"known.txt")
	apart := formulasIn(t, "testdata/excel-typed-known.txt")
	unknown := formulasIn(t, "testdata/excel-typed-unknown.txt")
	// holds compares a result with what Excel shows, or what the lists say.
	holds := func(t *testing.T, x excel.Typed, row int, shows excel.Grid) string {
		if excel.CompareGrids(shows, x.Shows) != excel.Differs {
			return "as Excel"
		}
		if x.Shows.String() == "#SPILL!" && len(shows) > 12 {
			return "as Excel" // whose workbook had room for twelve rows
		}
		l, ok := apart[x.Formula]
		if !ok || l.gives == "" {
			l, ok = known[x.Formula]
		}
		switch {
		case !ok:
			t.Errorf("=%s: %s, Excel shows %s", x.Formula, shows, x.Shows)
		case !l.asListed(shows, row):
			t.Errorf("=%s (%s): %s, where the list of what is known to differ says %s", x.Formula, l.why, shows, l.gives)
		}
		return "known to differ"
	}
	names := map[string]string{"rate": "D!$S$1", "nums": "D!$A$1:$A$8", "ten": "10", "tot": "Ten*2", "twice": "D!$A$1:$A$8*2"}
	data, err := excel.ReadData(casesDir + "cases/data.txt")
	if err != nil {
		t.Fatal(err)
	}
	for _, d := range data.More {
		for _, n := range d.Names {
			names[strings.ToLower(n.Name)] = formula.ToFile(n.Ref)
		}
	}
	define := func(name, _ string) (string, bool) { d, ok := names[strings.ToLower(name)]; return d, ok }
	var plain, all []excel.Typed
	for _, x := range answers.Typed {
		if x.Kind == excel.Constant {
			continue // Excel refused it
		}
		if deep.MatchString(x.Formula) {
			if dynamic := dynamicFormula(formula.ToFile(x.Formula), "T", define); dynamic != (x.Kind == excel.Dynamic) {
				t.Errorf("=%s: a dynamic array %v, Excel stores it %s", x.Formula, dynamic, x.Kind)
			}
			continue
		}
		all = append(all, x)
		if !dynamicFormula(formula.ToFile(x.Formula), "T", define) {
			plain = append(plain, x)
		}
	}
	// A CSV file keeps the value alone, worked out before it is written.
	t.Run("as a value", func(t *testing.T) {
		t.Parallel()
		e, err := OpenEditorData("t.xlsx", book)
		if err != nil {
			t.Fatal(err)
		}
		n := map[string]int{}
		for i, x := range all {
			row, col := excel.TypedCell(i + 1)
			v, why, ok := e.EvalAt("T", row, col, "="+x.Formula)
			if !ok {
				if n["unknown"]++; unknown[x.Formula].why == "" {
					t.Errorf("=%s has no value: %s", x.Formula, why)
				}
				continue
			}
			shows := make(excel.Grid, len(v))
			for r := range v {
				for _, c := range v[r] {
					shows[r] = append(shows[r], shownCell(c))
				}
			}
			n[holds(t, x, row, shows)]++
		}
		t.Log(len(all), n)
	})
	type editor interface {
		Set(sheet string, row, col int, v input.Value) error
		Render() ([]byte, error)
		Evaluate(sheet string, row, col int) (grid.Cell, string, bool)
	}
	// ORACLE_KNOWN=<file> writes the list of those unknown as it is now.
	if file := os.Getenv("ORACLE_KNOWN"); file != "" {
		defer func() { writeUnknown(t, file, all, book) }()
	}
	// The streaming editor takes the plain ones alone, and hands over at the
	// first dynamic array.
	for _, c := range []struct {
		name string
		of   []excel.Typed
		open func() (editor, error)
	}{
		{"streaming", plain, func() (editor, error) { return openStream("t.xlsx", book) }},
		{"handing over", all, func() (editor, error) { return OpenAuto("t.xlsx", book) }},
		{"full", all, func() (editor, error) { return OpenEditorData("t.xlsx", book) }},
	} {
		t.Run(c.name, func(t *testing.T) {
			t.Parallel()
			e, err := c.open()
			if err != nil {
				t.Fatal(err)
			}
			// What the results are is asked here, not how soon they come.
			switch e := e.(type) {
			case *StreamEditor:
				e.budget = time.Hour
			case interface{ allow(time.Duration) }:
				e.allow(time.Hour)
			}
			for i, x := range c.of {
				row, col := excel.TypedCell(i + 1)
				if err := e.Set("T", row, col, input.Value{Formula: "=" + x.Formula}); err != nil {
					t.Fatalf("=%s: %v", x.Formula, err)
				}
			}
			out, err := e.Render()
			if err != nil {
				t.Fatal(err)
			}
			got, err := excel.ReadBook(out)
			if err != nil {
				t.Fatal(err)
			}
			n := map[string]int{}
			met := map[string]bool{} // entries of the known file still true
			s := got.Sheet("T")
			for i, x := range c.of {
				row, col := excel.TypedCell(i + 1)
				cell := s.Cells[[2]int{row, col}]
				if cell == nil || cell.Kind != excel.Plain && cell.Kind != excel.Dynamic {
					t.Errorf("=%s is no formula in the file", x.Formula)
					continue
				}
				n[fmt.Sprintf("%s in Excel, %s here", x.Kind, cell.Kind)]++
				met[x.Formula] = met[x.Formula] || cell.Kind != x.Kind
				if cell.Kind != x.Kind && apart[x.Formula].why == "" {
					t.Errorf("=%s is stored %s, Excel stores it %s", x.Formula, cell.Kind, x.Kind)
				}
				_, listed := unknown[x.Formula]
				if cell.V.Kind == excel.Blank {
					if n["unknown"]++; !listed {
						_, why, _ := e.Evaluate("T", row, col)
						if c.name == "streaming" && strings.Contains(why, "which a streaming edit does not read") {
							continue // the full editor does
						}
						t.Errorf("=%s has no result, and is not in excel-typed-unknown.txt: %s", x.Formula, why)
					}
					continue
				}
				if listed && c.name == "full" {
					t.Errorf("=%s has a result now: take its line out of excel-typed-unknown.txt", x.Formula)
				}
				how := holds(t, x, row, s.Result(row, col))
				met[x.Formula] = met[x.Formula] || how != "as Excel"
				n[how]++
			}
			t.Log(len(c.of), n)
			for f, l := range apart {
				if c.name == "full" && !met[f] {
					t.Errorf("=%s (%s) is as in Excel now: take its line out of excel-typed-known.txt", f, l.why)
				}
			}
		})
	}
}

func shownCell(c grid.Cell) excel.Value {
	switch c.Kind {
	case grid.Text:
		return excel.Str(c.Text)
	case grid.Bool:
		return excel.Boolean(c.Bool)
	case grid.Error:
		return excel.Err(c.Text)
	}
	return excel.Num(c.Num)
}

// writeUnknown writes the list of the formulas without a result, each with why.
func writeUnknown(t *testing.T, file string, all []excel.Typed, book []byte) {
	e, err := OpenEditorData("t.xlsx", book)
	if err != nil {
		t.Fatal(err)
	}
	for i, x := range all {
		row, col := excel.TypedCell(i + 1)
		must(t, e.Set("T", row, col, input.Value{Formula: "=" + x.Formula}))
	}
	var lines []string
	for i, x := range all {
		row, col := excel.TypedCell(i + 1)
		if _, why, ok := e.Evaluate("T", row, col); !ok {
			lines = append(lines, why+"\t="+x.Formula)
		}
	}
	slices.Sort(lines)
	head := `# The recorded formulas (excel-typed.txt) that get no result when typed, each
# with why. TestTypedAsExcel fails on one that is not here, and on a line here
# that has a result now. ORACLE_KNOWN=<file> go test ./internal/xlsx -run
# TestTypedAsExcel writes the list as it is now.
`
	must(t, os.WriteFile(file, []byte(head+strings.Join(lines, "\n")+"\n"), 0o644))
}

// Names and table columns are what they stand for: a formula over several of
// their cells at once is a dynamic array, and @ is the row's cell.
func TestTypedNamesAndTables(t *testing.T) {
	noClock(t)
	path := writeBook(t, [][]string{{"Region", "Units"}, {"North", "4"}, {"South", "7"}, {"East", "9"}})
	f, err := excelize.OpenFile(path)
	must(t, err)
	must(t, f.AddTable("Data", &excelize.Table{Range: "A1:B4", Name: "Sales"}))
	for name, ref := range map[string]string{"Units": "Data!$B$2:$B$4", "First": "Data!$B$2", "Twice": "Data!$B$2:$B$4*2", "Factor": "3"} {
		must(t, f.SetDefinedName(&excelize.DefinedName{Name: name, RefersTo: ref}))
	}
	must(t, f.Save())
	f.Close()
	data, err := os.ReadFile(path)
	must(t, err)
	cases := []struct {
		formula string
		kind    excel.FormulaKind
		want    string
	}{
		{"=SUM(IF(Sales[Units]>5,Sales[Units]))", excel.Dynamic, "16"},
		{"=SUM(IF(Units>5,Units))", excel.Dynamic, "16"},
		{"=SUM(Sales[Units]*2)", excel.Dynamic, "40"},
		{"=SUM(Twice*1)", excel.Dynamic, "40"},
		{"=SUM(Twice)", excel.Plain, "40"},
		{"=SUMPRODUCT((Sales[Region]=\"South\")*Sales[Units])", excel.Dynamic, "7"},
		{"=SUM(Sales[Units])", excel.Plain, "20"},
		{"=SUMIFS(Units,Sales[Region],\"East\")", excel.Plain, "9"},
		{"=First*Factor", excel.Plain, "12"},
		{"=@Units*2", excel.Plain, "8"},
		{"=SUM(@Units,1)", excel.Plain, "5"},
	}
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, func(e fixEditor) error {
			for i, c := range cases {
				// All in row 2, the first of the range, for @.
				if err := e.Set("Data", 2, 5+2*i, input.Parse(c.formula, false)); err != nil {
					return err
				}
			}
			return nil
		})
		got, err := excel.ReadBook(out)
		must(t, err)
		for i, c := range cases {
			cell := got.Sheet("Data").Cells[[2]int{2, 5 + 2*i}]
			if cell == nil || cell.Kind != c.kind || got.Sheet("Data").Result(2, 5+2*i).String() != c.want {
				t.Errorf("%s: %+v, want %s %s", c.formula, cell, c.kind, c.want)
			}
		}
	})
}

var newer = regexp.MustCompile(`(?i)\b(LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|ISOMITTED|GROUPBY|PIVOTBY|PERCENTOF|REGEX\w+|TRIMRANGE|TREND|LINEST|GROWTH|LOGEST)\b|[.]:|:[.]`)

// TestTypedBooks writes the newer functions' formulas, as both editors store
// them, into workbooks of a hundred, for desktop Excel to open (docs/excel-oracle.md):
//
//	SHEETS_TYPED_OUT=/tmp/typed go test ./internal/xlsx -run TestTypedBooks
//	scripts/oracle.sh desktop --no-pdf --timeout 3m --out /tmp/typed/excel /tmp/typed/*.xlsx
func TestTypedBooks(t *testing.T) {
	noClock(t)
	out := os.Getenv("SHEETS_TYPED_OUT")
	if out == "" {
		t.Skip("SHEETS_TYPED_OUT is not set")
	}
	b, err := os.ReadFile("testdata/excel-typed.txt")
	if err != nil {
		t.Fatal(err)
	}
	answers, err := excel.ParseTyped(b)
	if err != nil {
		t.Fatal(err)
	}
	var all []string
	for _, x := range answers.Typed {
		if x.Kind != excel.Constant && newer.MatchString(x.Formula) && !deep.MatchString(x.Formula) {
			all = append(all, x.Formula)
		}
	}
	book := typedBook(t)
	for n := 0; len(all) > 0; n++ {
		part := all[:min(100, len(all))]
		all = all[len(part):]
		// Every other book by the editor that streams, until it hands over.
		open := func() (interface {
			Set(sheet string, row, col int, v input.Value) error
			Render() ([]byte, error)
		}, error) {
			if n%2 == 0 {
				return OpenAuto("t.xlsx", book)
			}
			return OpenEditorData("t.xlsx", book)
		}
		e, err := open()
		if err != nil {
			t.Fatal(err)
		}
		for i, f := range part {
			row, col := excel.TypedCell(i + 1)
			must(t, e.Set("T", row, col, input.Value{Formula: "=" + f}))
		}
		b, err := e.Render()
		if err != nil {
			t.Fatal(err)
		}
		must(t, writeAtomic(fmt.Sprintf("%s/typed-%02d.xlsx", out, n), b)) // as a command saves it
	}
}
