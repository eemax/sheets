package xlsx

import (
	"os"
	"path/filepath"
	"reflect"
	"sort"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// What a person's typing does below a plain range: typed by hand in desktop
// Excel 16.118 on 2026-12-22, as no program can (testdata/edits/desktop:
// X.xlsx before, X-excel.xlsx after; names and paths of the Mac taken out
// of them, nothing else). Five rows alike or more give their left and right
// borders too. Both editors leave the same looks, and where a
// cell is not as in Excel, the report says so. The tab "3 of last 5" is left
// out: a formula was typed there first.
func TestTypedAsDesktopExcel(t *testing.T) {
	noClock(t)
	values := func(sheet string, row int) func(oracleEditor) error {
		return func(ed oracleEditor) error {
			if err := ed.Set(sheet, row, 1, input.Value{Kind: grid.Text, Text: "new"}); err != nil {
				return err
			}
			return ed.Set(sheet, row, 2, input.Value{Kind: grid.Number, Num: 99.5})
		}
	}
	formula := func(sheet string, row int) func(oracleEditor) error {
		return func(ed oracleEditor) error { return ed.Set(sheet, row, 2, input.Value{Formula: "B9+1"}) }
	}
	for _, c := range []struct {
		book, sheet string
		row         int
		edit        func(string, int) func(oracleEditor) error
		unfilled    bool // Excel filled column C down; sheets says it does not
	}{
		{"typing", "2 rows", 4, values, false},
		{"typing", "3 rows", 5, values, false},
		{"typing", "5 rows", 7, values, true},
		{"typing", "8 rows", 10, values, true},
		{"typing", "Formula", 10, formula, false},
		{"typing2", "A", 10, values, true}, // rows 5, 7 and 9 have the look
		{"typing2", "B", 10, values, true}, // rows 5, 6, 8 and 9
		{"typing2", "C", 10, formula, false},
	} {
		dir := filepath.Join("testdata", "edits", "desktop")
		want := sheetFacts(t, filepath.Join(dir, c.book+"-excel.xlsx"))[c.sheet]
		at := grid.CellName(c.row, 3)
		if (want[at+" formula"] != "") != c.unfilled {
			t.Fatalf("%s: Excel's %s holds %q", c.sheet, at, want[at+" formula"])
		}
		var apart []Apart
		if c.unfilled {
			apart = []Apart{{Sheet: c.sheet, Row: c.row, Col: 3, Kind: ApartEmpty, Note: "=B{r}*2"}}
			delete(want, at+" formula")
			delete(want, at+" look")
		}
		for _, editor := range []string{"full", "stream"} {
			t.Run(c.book+"/"+c.sheet+"/"+editor, func(t *testing.T) {
				data, err := os.ReadFile(filepath.Join(dir, c.book+".xlsx"))
				must(t, err)
				path := filepath.Join(t.TempDir(), "t.xlsx")
				var ed interface {
					oracleEditor
					Effects() []Effects
				}
				if editor == "full" {
					ed, err = OpenEditorData(path, data)
				} else {
					ed, err = OpenAuto(path, data)
				}
				must(t, err)
				must(t, c.edit(c.sheet, c.row)(ed))
				out, err := ed.Render()
				must(t, err)
				must(t, os.WriteFile(path, out, 0o644))
				diffFacts(t, c.sheet, sheetFacts(t, path)[c.sheet], want)
				var got []Apart
				for _, ef := range ed.Effects() {
					got = append(got, ef.Apart...)
				}
				if !reflect.DeepEqual(got, apart) {
					t.Errorf("said to differ from Excel: %+v, want %+v", got, apart)
				}
			})
		}
	}
}

// Each way sheets departs from Excel below a plain range is told, the same
// by both editors, and what follows Excel is not.
func TestApartSaid(t *testing.T) {
	type cell struct {
		at   string
		kind ApartKind
	}
	for _, c := range []struct {
		name string
		book string
		do   func(ed oracleEditor) error
		want []cell
	}{
		{"appended with borders", "8 rows", func(ed oracleEditor) error {
			ed.ExtendTable("8 rows", grid.Range{R1: 2, C1: 1, R2: 9, C2: 3}, 2)
			for r := 10; r <= 11; r++ {
				for col := 1; col <= 2; col++ {
					if err := ed.Set("8 rows", r, col, input.Value{Kind: grid.Number, Num: 1}); err != nil {
						return err
					}
				}
				if err := ed.Set("8 rows", r, 3, input.Value{Formula: "B" + grid.CellName(r, 1)[1:] + "*2"}); err != nil {
					return err
				}
			}
			return nil
		}, []cell{{"A10", ApartBorders}, {"A11", ApartBorders}, {"B10", ApartBorders}, {"B11", ApartBorders}, {"C10", ApartBorders}, {"C11", ApartBorders}}},
		{"a formula under formulas", "8 rows", func(ed oracleEditor) error {
			return ed.Set("8 rows", 10, 3, input.Value{Formula: "B10*2"})
		}, []cell{{"C10", ApartFormula}}},
		{"a formula under values, reading another column", "8 rows", func(ed oracleEditor) error {
			return ed.Set("8 rows", 10, 2, input.Value{Formula: "C9+1"})
		}, []cell{{"B10", ApartReads}}},
	} {
		for _, editor := range []string{"full", "stream"} {
			t.Run(c.name+"/"+editor, func(t *testing.T) {
				data, err := os.ReadFile(filepath.Join("testdata", "edits", "desktop", "typing.xlsx"))
				must(t, err)
				path := filepath.Join(t.TempDir(), "t.xlsx")
				var ed interface {
					oracleEditor
					Effects() []Effects
				}
				if editor == "full" {
					ed, err = OpenEditorData(path, data)
				} else {
					ed, err = OpenAuto(path, data)
				}
				must(t, err)
				must(t, c.do(ed))
				_, err = ed.Render()
				must(t, err)
				var got []cell
				for _, ef := range ed.Effects() {
					for _, a := range ef.Apart {
						got = append(got, cell{grid.CellName(a.Row, a.Col), a.Kind})
					}
				}
				sort.Slice(got, func(i, j int) bool { return got[i].at < got[j].at })
				if !reflect.DeepEqual(got, c.want) {
					t.Errorf("%v, want %v", got, c.want)
				}
			})
		}
	}
}
