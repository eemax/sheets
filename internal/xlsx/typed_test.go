package xlsx

import (
	"fmt"
	"os"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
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
	b, err := excel.CaseBook(data, []excel.Case{{Family: "T", Cell: "A1", Formula: "1"}})
	if err != nil {
		t.Fatal(err)
	}
	return b
}

// formulasIn lists the formulas of a file with a finding on every line.
func formulasIn(t testing.TB, file string) map[string]string {
	t.Helper()
	b, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	out := map[string]string{}
	for _, l := range strings.Split(string(b), "\n") {
		if f := strings.Split(l, "\t"); len(f) > 1 && !strings.HasPrefix(l, "#") {
			out[strings.TrimLeft(f[1], "~=")] = f[0]
		}
	}
	return out
}

// TestTypedAsExcel types every formula of the recorded cases, and holds both
// editors to what desktop Excel did with it: the result it shows, or none
// where the engine does not know it, and how it is stored.
func TestTypedAsExcel(t *testing.T) {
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
	names := map[string]string{"rate": "D!$S$1", "nums": "D!$A$1:$A$8", "ten": "10", "tot": "Ten*2", "twice": "D!$A$1:$A$8*2"}
	define := func(name, _ string) (string, bool) { d, ok := names[strings.ToLower(name)]; return d, ok }
	var plain, all []excel.Typed
	for _, x := range answers.Typed {
		if x.Kind == excel.Constant {
			continue // Excel refused it
		}
		all = append(all, x)
		if !dynamicFormula(formula.ToFile(x.Formula), "T", define) {
			plain = append(plain, x)
		}
	}
	type editor interface {
		Set(sheet string, row, col int, v input.Value) error
		Render() ([]byte, error)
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
				if cell.Kind != x.Kind && apart[x.Formula] == "" {
					t.Errorf("=%s is stored %s, Excel stores it %s", x.Formula, cell.Kind, x.Kind)
				}
				if cell.V.Kind == excel.Blank {
					n["unknown"]++
					continue
				}
				shows := s.Result(row, col)
				if m := excel.CompareGrids(shows, x.Shows); m == excel.Differs {
					if known[x.Formula] == "" && apart[x.Formula] == "" {
						t.Errorf("=%s: %s, Excel shows %s", x.Formula, shows, x.Shows)
					}
					met[x.Formula] = true
					n["known to differ"]++
					continue
				}
				n["as Excel"]++
			}
			t.Log(len(c.of), n)
			for f, why := range apart {
				if c.name == "full" && !met[f] {
					t.Errorf("=%s (%s) is as in Excel now: take its line out of excel-typed-known.txt", f, why)
				}
			}
		})
	}
}

// Names and table columns are what they stand for: a formula over several of
// their cells at once is a dynamic array, and @ is the row's cell.
func TestTypedNamesAndTables(t *testing.T) {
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
		out := auditEdit(t, data, func(e fixEditor) error {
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
