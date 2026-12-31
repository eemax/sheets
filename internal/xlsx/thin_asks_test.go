package xlsx

import (
	"fmt"
	"go/ast"
	"go/parser"
	gotoken "go/token"
	"os"
	"path/filepath"
	"reflect"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// besideCalls are what may be asked of excelize's file while the rows of a held workbook
// are left out of it (sheetFile.beside): nothing here looks at a cell or a row, or it
// says why that does no harm.
var besideCalls = strings.Fields(`
	Pkg.Store Pkg.Load Pkg.Range Pkg.Delete Drawings.Load Drawings.Range Drawings.Delete
	Relationships.Load Relationships.Range ContentTypes.Overrides Theme Styles
	WorkBook SetDefinedName DeleteDefinedName SetCalcProps
	GetComments DeleteComment Comments VMLDrawing SetCellHyperLink GetCellHyperLink GetHyperLinkCells
	AddDataValidation DeleteDataValidation GetDataValidations NewConditionalStyle
	GetSheetProps SetSheetProps GetSheetView SetSheetView GetPanes GetSheetMap
	GetActiveSheetIndex SetActiveSheet SetSheetVisible GetDefaultFont GetBaseColor
	AddChart
	Sheet.Load
`)

// Styles holds the workbook-wide formats, independent of the sheet rows.
// Sheet.Load asks whether a sheet was read, no more.

// besideGiven are the functions excelize's file may be handed to, under the same rule.
var besideGiven = strings.Fields(`
	CellStyle newXfs readRecords addRecord loadRunRecords addRunRecord recordStyle dropRecords keepNames chartParts
	autoFilterOn freeze moveSheet validations worksheetIn loadRows patched writeWorkbook
`)

// TestThinCalls holds the code to those: a new call that goes past the rows in memory has
// to be looked at first. One about cells or rows is a method of sheetFile.
func TestThinCalls(t *testing.T) {
	files, err := filepath.Glob("*.go")
	if err != nil {
		t.Fatal(err)
	}
	set := gotoken.NewFileSet()
	seen := map[string]bool{}
	for _, name := range files {
		if strings.HasSuffix(name, "_test.go") {
			continue
		}
		src, err := os.ReadFile(name)
		if err != nil {
			t.Fatal(err)
		}
		tree, err := parser.ParseFile(set, name, src, 0)
		if err != nil {
			t.Fatal(err)
		}
		var above []ast.Node
		ast.Inspect(tree, func(n ast.Node) bool {
			if n == nil {
				above = above[:len(above)-1]
				return true
			}
			above = append(above, n)
			if s, ok := n.(*ast.SelectorExpr); ok && s.Sel.Name == "f" && name != "thin_file.go" {
				if in, ok := s.X.(*ast.SelectorExpr); ok && in.Sel.Name == "f" {
					t.Errorf("%s: excelize's file is taken out of sheetFile: ask that, or beside", set.Position(n.Pos()))
				}
			}
			if l, ok := n.(*ast.BasicLit); ok && l.Value == `"SheetData"` && !slices.Contains([]string{"thin_file.go", "sheet_rows.go", "richerrors.go", "tablecols.go"}, name) {
				t.Errorf("%s: the rows as excelize holds them: ask sheetFile.sheetData", set.Position(n.Pos()))
			}
			call, ok := n.(*ast.CallExpr)
			if !ok {
				return true
			}
			sel, ok := call.Fun.(*ast.SelectorExpr)
			if !ok || sel.Sel.Name != "beside" || len(call.Args) > 0 {
				return true
			}
			at := set.Position(n.Pos())
			switch up := above[len(above)-2].(type) {
			case *ast.SelectorExpr:
				what := up.Sel.Name
				if next, ok := above[len(above)-3].(*ast.SelectorExpr); ok && !slices.Contains(besideCalls, what) {
					what += "." + next.Sel.Name
				}
				if seen[what] = true; !slices.Contains(besideCalls, what) {
					t.Errorf("%s: %s is asked of a file that may be without rows", at, what)
				}
			case *ast.CallExpr:
				fn := ""
				switch f := up.Fun.(type) {
				case *ast.Ident:
					fn = f.Name
				case *ast.SelectorExpr:
					fn = f.Sel.Name
				}
				if seen[fn] = true; !slices.Contains(besideGiven, fn) {
					t.Errorf("%s: %s is given a file that may be without rows", at, fn)
				}
			case *ast.ReturnStmt: // bakeLooks, to its own
			default:
				t.Errorf("%s: a file that may be without rows is kept", at)
			}
			return true
		})
	}
	for _, what := range slices.Concat(besideCalls, besideGiven) {
		if !seen[what] {
			t.Errorf("%s is not called: take it off the list", what)
		}
	}
}

// TestThinAsks asks everything a full editor can of its file, by name, once of a file
// with its rows and once of one without: the answer is the same, or the way without has
// said that it needs the whole file. So a method added is tried too, and one there is no
// question for fails.
func TestThinAsks(t *testing.T) {
	t.Parallel()
	type question = []any
	cells := func(more ...any) (qs []question) {
		for _, c := range []string{"A1", "B2", "C3", "D5", "B40", "AB1", "XFD1048576"} {
			qs = append(qs, append(question{"", c}, more...))
		}
		return qs
	}
	rows := func(more ...any) (qs []question) {
		for _, r := range []int{1, 2, 4, 60, grid.MaxRows} {
			qs = append(qs, append(question{"", r}, more...))
		}
		return qs
	}
	areas := func(more ...any) []question {
		return []question{append(question{"", "A2", "B3"}, more...), append(question{"", "B3", "A2"}, more...), append(question{"", "C1", "C9"}, more...), append(question{"", "D30", "D31"}, more...)}
	}
	raw := excelize.Options{RawCellValue: true}
	array, ref := excelize.STCellFormulaTypeArray, "E8:E9"
	asked := map[string][]question{
		"GetCellStyle":    cells(),
		"GetCellValue":    append(cells(), cells(raw)...),
		"GetCellType":     cells(),
		"GetCellFormula":  cells(),
		"GetRowVisible":   rows(),
		"GetColStyle":     {{"", "A"}, {"", "AB"}},
		"GetColWidth":     {{"", "A"}, {"", "AB"}},
		"GetRowHeight":    rows(),
		"GetMergeCells":   {{""}, {"", true}},
		"GetSheetList":    {{}},
		"GetSheetName":    {{0}, {7}},
		"GetSheetIndex":   {{""}, {"none"}},
		"GetSheetVisible": {{""}},
		"GetDefinedName":  {{}},

		"SetCellStyle":   areas(0),
		"SetCellDefault": append(append(cells("text"), cells("12.5")...), cells("")...),
		"SetCellStr":     cells("a < b"),
		"SetCellBool":    cells(true),
		"SetCellFloat":   append(cells(0.1, -1, 64), cells(0.123456, 3, 64)...),
		"SetCellFormula": append(append(cells("A1*2"), cells("")...), question{"", "E8", "A1:A2*2", excelize.FormulaOpts{Type: &array, Ref: &ref}}),
		"MergeCell":      areas(),
		"UnmergeCell":    areas(),
		"SetRowVisible":  append(rows(false), rows(true)...),
		"SetRowHeight":   append(append(rows(31.5), rows(0.0)...), rows(-1.0)...),
		"SetRowStyle":    {{"", 2, 4, 0}, {"", 50, 51, 0}},
		"SetColStyle":    {{"", "B", 0}, {"", "B:D", 0}},
		"SetColWidth":    {{"", "B", "C", 22.5}},
		"SetColWidths":   {{"", map[int]float64{2: 22.5, 3: 9, 700: 14}}},
		"SetColVisible":  {{"", "B", false}},
		"InsertRows":     {{"", 1, 1}, {"", 3, 2}, {"", 90, 1}, {"", 2, grid.MaxRows}},
		"RemoveRow":      {{"", 1}, {"", 3}, {"", 90}},
		"InsertCols":     {{"", "A", 1}, {"", "C", 2}, {"", "XFD", 1}, {"", "B", grid.MaxCols}},
		"RemoveCol":      {{"", "A"}, {"", "C"}, {"", "XFD"}},
		"AddComment":     {{"", excelize.Comment{Cell: "B2", Author: "a", Text: "b"}}},
		"NewSheet":       {{"New"}},
		"CopySheet":      {{0, 0}},
		"DeleteSheet":    {{""}},
		"SetSheetName":   {{"", "Other"}},
		"NewStyle":       {{&excelize.Style{Font: &excelize.Font{Bold: true}}}},
	}
	kind := reflect.TypeFor[*sheetFile]()
	for i := range kind.NumMethod() {
		if name := kind.Method(i).Name; asked[name] == nil && name != "Close" {
			t.Errorf("no question for %s", name)
		}
	}

	// ask gives the answers, and an error as whether there is one.
	ask := func(x *sheetFile, name, sheet string, q question) string {
		in := []reflect.Value{reflect.ValueOf(x)}
		for i, a := range q {
			if a == "" && i == 0 {
				a = sheet
			}
			in = append(in, reflect.ValueOf(a))
		}
		m, _ := kind.MethodByName(name)
		var said []string
		for _, v := range m.Func.Call(in) {
			if v.Type() == reflect.TypeFor[error]() {
				said = append(said, fmt.Sprint("fails: ", !v.IsNil()))
				continue
			}
			if name == "GetCellType" { // how a file writes a text or a number is of no matter to who asks
				switch v.Interface() {
				case excelize.CellTypeInlineString:
					v = reflect.ValueOf(excelize.CellTypeSharedString)
				case excelize.CellTypeNumber:
					v = reflect.ValueOf(excelize.CellTypeUnset)
				}
			}
			said = append(said, fmt.Sprintf("%v", v.Interface()))
		}
		return strings.Join(said, ", ")
	}
	var same, whole int
	books := map[string]bool{}
	for _, name := range []string{"against_before.xlsx", "aud_plain.xlsx", "aud_tasks.xlsx", "drawn.xlsx", "orchard.xlsx"} {
		// Each question opens fresh editors on the same immutable input.
		data, err := os.ReadFile(filepath.Join("testdata", name))
		if err != nil {
			t.Fatal(err)
		}
		st := NewState(data)
		open := func(t *testing.T) (whole, thin *sheetFile, by *Thin) {
			t.Helper()
			full, err := OpenEditorData("a.xlsx", data)
			if err != nil {
				t.Fatal(err)
			}
			by = &Thin{}
			e, err := thinly("a.xlsx", st, by)
			if err != nil {
				t.Fatal(err)
			}
			if e == nil {
				t.Skip(by.Kept())
			}
			t.Cleanup(func() { full.Close(); e.Close() })
			return full.f, e.f, by
		}

		for method, qs := range asked {
			t.Run(name+"/"+method, func(t *testing.T) {
				full, thin, by := open(t)
				for i, q := range qs {
					if i > 0 && (by.Why() != "" || !strings.HasPrefix(method, "Get")) {
						full, thin, by = open(t)
					}
					sheet := full.GetSheetList()[0]
					a, b := ask(full, method, sheet, q), ask(thin, method, sheet, q)
					if books[name] = true; by.Why() != "" {
						whole++
						continue
					}
					if same++; a != b {
						t.Errorf("%s%q: %s, without rows %s", method, q, a, b)
						continue
					}
					if strings.HasPrefix(method, "Get") {
						continue
					}
					for row := 1; row <= 12; row++ { // what it left
						for col := 1; col <= 8; col++ {
							c := grid.CellName(row, col)
							for _, get := range []string{"GetCellValue", "GetCellStyle", "GetCellFormula"} {
								if get == "GetCellFormula" && (strings.HasPrefix(method, "Insert") || strings.HasPrefix(method, "Remove")) {
									continue // the editor has the formulas follow by itself, whatever excelize made of them
								}
								of := question{"", c}
								if get == "GetCellValue" {
									if method == "SetCellFormula" && q[1] == c {
										continue // what it had before, which its result takes the place of
									}
									of = append(of, raw)
								}
								if a, b := ask(full, get, sheet, of), ask(thin, get, sheet, of); a != b {
									t.Errorf("after %s%q, %s of %s: %s, without rows %s", method, q, get, c, a, b)
								}
							}
						}
						if a, b := ask(full, "GetRowVisible", sheet, question{"", row}), ask(thin, "GetRowVisible", sheet, question{"", row}); a != b {
							t.Errorf("after %s%q, row %d is seen: %s, without rows %s", method, q, row, a, b)
						}
					}
				}
			})
		}
	}
	t.Logf("%d workbooks: %d answers the same, %d times the whole file", len(books), same, whole)
	if len(books) < 4 || same < 300 || whole < 10 {
		t.Error("too few to tell")
	}
}
