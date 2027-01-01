package xlsx

import (
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// The total of a column whose header was empty names the column, which got its
// name as the table was made (found by the fuzzer: SUBTOTAL(109,Table1[]) was
// written, #NAME? in Excel).
func TestTotalOfNamedColumn(t *testing.T) {
	path := filepath.Join(t.TempDir(), "b.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	for c, v := range map[string]any{"A1": "Price", "A2": 1, "B1": "price", "B2": 2, "C2": 3, "C3": 4} {
		if err := f.SetCellValue("Sheet1", c, v); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	e := edit(t, path, func(e *Editor) error {
		_, err := e.AddTable("Sheet1", grid.Range{R1: 1, C1: 1, R2: 3, C2: 3}, TableOptions{Total: true})
		return err
	})
	if x := sheetXML(t, path, "xl/worksheets/sheet1.xml"); !strings.Contains(x, "SUBTOTAL(109,Table1[Column1])") {
		t.Errorf("the total row does not sum Column1: %s", x)
	}
	x := sheetXML(t, path, "xl/tables/table1.xml")
	for _, n := range []string{"Price", "price2", "Column1"} {
		if !strings.Contains(x, ` name="`+n+`"`) {
			t.Errorf("no column %s: %s", n, x)
		}
	}
	said := strings.Join(e.Warnings(), "\n")
	if strings.Count(said, "as Excel would name it") != 2 {
		t.Errorf("warnings: %s", said)
	}
}

// A total names its column as the table's part does: _x0020_ in a header is
// _x005F_x0020_ in both, or Excel reads a space there.
func TestTotalOfEscapedColumn(t *testing.T) {
	path := filepath.Join(t.TempDir(), "b.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetCellValue("Sheet1", "A2", 1); err != nil {
		t.Fatal(err)
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	edit(t, path, func(e *Editor) error { return e.Set("Sheet1", 1, 1, input.Parse("A_x0020_B", false)) })
	edit(t, path, func(e *Editor) error {
		_, err := e.AddTable("Sheet1", grid.Range{R1: 1, C1: 1, R2: 2, C2: 1}, TableOptions{Total: true})
		return err
	})
	if x := sheetXML(t, path, "xl/tables/table1.xml"); !strings.Contains(x, ` name="A_x005F_x0020_B"`) {
		t.Errorf("table part: %s", x)
	}
	if x := sheetXML(t, path, "xl/worksheets/sheet1.xml"); !strings.Contains(x, "<f>SUBTOTAL(109,Table1[A_x005F_x0020_B])</f><v>1</v>") {
		t.Errorf("sheet: %s", x)
	}
}

// Cells a resize leaves out of the table name it where they said a column
// alone, as Excel has them (table-resize-shrink).
func TestResizeNamesTableOutside(t *testing.T) {
	b, err := os.ReadFile(filepath.Join("..", "fuzz", "testdata", "structure", "xlsxwriter-table.xlsx"))
	if err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "b.xlsx")
	if err := os.WriteFile(path, b, 0o644); err != nil {
		t.Fatal(err)
	}
	if x := sheetXML(t, path, "xl/worksheets/sheet2.xml"); !strings.Contains(x, "=0,[[#This Row],Qty]") {
		t.Fatalf("no reference without a table's name to begin with: %s", x)
	}
	edit(t, path, func(e *Editor) error {
		_, err := e.ResizeTable("Stock", grid.Range{R1: 1, C1: 1, R2: 6, C2: 3})
		return err
	})
	if x := sheetXML(t, path, "xl/worksheets/sheet2.xml"); regexp.MustCompile(`[^\w]\[\[#This Row\]`).MatchString(x) || !strings.Contains(x, "Stock[[#This Row],Qty]") {
		t.Errorf("a cell left out names a column of no table: %s", x)
	}
}

// Columns grouped keep the width they had: the sheet's, where none was set.
func TestGroupKeepsWidth(t *testing.T) {
	for _, c := range []struct {
		name string
		set  func(f *excelize.File) error
		want float64
	}{
		{"none", func(*excelize.File) error { return nil }, 8.83203125},
		{"characters", func(f *excelize.File) error {
			n := uint8(10)
			return f.SetSheetProps("Sheet1", &excelize.SheetPropsOptions{BaseColWidth: &n})
		}, 10.83203125},
		{"the sheet's", func(f *excelize.File) error {
			w := 20.0
			return f.SetSheetProps("Sheet1", &excelize.SheetPropsOptions{DefaultColWidth: &w})
		}, 20},
	} {
		path := filepath.Join(t.TempDir(), "b.xlsx")
		f := excelize.NewFile()
		if err := c.set(f); err != nil {
			t.Fatal(err)
		}
		if err := f.SetColWidth("Sheet1", "C", "C", 30); err != nil {
			t.Fatal(err)
		}
		if err := f.SaveAs(path); err != nil {
			t.Fatal(err)
		}
		f.Close()
		edit(t, path, func(e *Editor) error {
			_, err := e.Group("Sheet1", true, 2, 3, nil)
			return err
		})
		x := sheetXML(t, path, "xl/worksheets/sheet1.xml")
		cols := regexp.MustCompile(`<col [^>]*>`).FindAllString(x, -1)
		if len(cols) != 2 || strings.Contains(cols[0], "customWidth") || !strings.Contains(cols[1], "customWidth") ||
			!strings.Contains(cols[1], `width="30"`) || attrText(cols[0], "width") != grid.FormatNumber(c.want) {
			t.Errorf("%s: want width %v in B, not set by hand, and C as it was: %v", c.name, c.want, cols)
		}
	}
}

// A table made larger enters a calculated column's formula as its rows have
// it: with Ctrl+Shift+Enter; and the total of a column that leaves stays where
// it is.
func TestResizeArrayColumnAndTotals(t *testing.T) {
	path := filepath.Join(t.TempDir(), "b.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	for c, v := range map[string]any{"A1": "Item", "B1": "Units", "C1": "Most", "A2": "a", "B2": 1, "A3": "b", "B3": 2} {
		if err := f.SetCellValue("Sheet1", c, v); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	edit(t, path, func(e *Editor) error {
		for r, text := range map[int]string{2: "MAX(IF($A$2:$A$3=A2,$B$2:$B$3))", 3: "MAX(IF($A$2:$A$3=A3,$B$2:$B$3))"} {
			if err := e.SetArray("Sheet1", grid.Range{R1: r, C1: 3, R2: r, C2: 3}, text); err != nil {
				return err
			}
		}
		return nil
	})
	// filledAlike makes no calculated column of array formulas; the part says it.
	edit(t, path, func(e *Editor) error {
		_, err := e.AddTable("Sheet1", grid.Range{R1: 1, C1: 1, R2: 3, C2: 3}, TableOptions{Total: true})
		if err == nil {
			src := &e.patches.tables[0]
			src.eachColumn(func(k int, el string) string {
				if k != 2 {
					return el
				}
				return strings.Replace(strings.Replace(el, "/>", "></tableColumn>", 1), "></tableColumn>", "><calculatedColumnFormula>MAX(IF($A$2:$A$3=A2,$B$2:$B$3))</calculatedColumnFormula></tableColumn>", 1)
			})
		}
		return err
	})
	resize := func(ref string) {
		r, err := grid.ParseRange(ref)
		if err != nil {
			t.Fatal(err)
		}
		edit(t, path, func(e *Editor) error { _, err := e.ResizeTable("Table1", r); return err })
	}
	resize("A1:C5")
	x := sheetXML(t, path, "xl/worksheets/sheet1.xml")
	if m := regexp.MustCompile(`<c r="C4"[^>]*><f [^>]*>`).FindString(x); !strings.Contains(m, `t="array"`) || strings.Contains(m, " cm=") {
		t.Errorf("C4 is not entered with Ctrl+Shift+Enter: %q in %s", m, x)
	}
	resize("A1:B6")
	x = sheetXML(t, path, "xl/worksheets/sheet1.xml")
	if !regexp.MustCompile(`<c r="C5"[^>]*><f`).MatchString(x) || strings.Contains(x, `<c r="C6"`) || !strings.Contains(x, `<c r="A6"`) {
		t.Errorf("the total of a column that left did not stay in C5: %s", x)
	}
}

// Cells beside a table move right with their looks, in rows that hold nothing
// as in the others.
func TestAddColumnMovesLooksOfEmptyRows(t *testing.T) {
	path := filepath.Join(t.TempDir(), "b.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	id, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	if err != nil {
		t.Fatal(err)
	}
	if err := f.SetColStyle("Sheet1", "C", id); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellValue("Sheet1", "A1", "Item"); err != nil {
		t.Fatal(err)
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	edit(t, path, func(e *Editor) error {
		_, err := e.AddTable("Sheet1", grid.Range{R1: 1, C1: 1, R2: 4, C2: 1}, TableOptions{})
		return err
	})
	edit(t, path, func(e *Editor) error { _, err := e.AddTableColumn("Table1", "Net", "", ""); return err })
	g, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer g.Close()
	for _, row := range []string{"1", "2", "4"} {
		c, _ := g.GetCellStyle("Sheet1", "C"+row)
		d, _ := g.GetCellStyle("Sheet1", "D"+row)
		cs, _ := g.GetStyle(c)
		ds, _ := g.GetStyle(d)
		if cs.Font != nil && cs.Font.Bold || ds.Font == nil || !ds.Font.Bold {
			t.Errorf("row %s: the look of C did not move to D", row)
		}
	}
}

// A table made right below another one, or right of it, is not taken in by it
// as rows or columns typed there are, though making it writes its headers.
func TestTableBesideTable(t *testing.T) {
	path := filepath.Join(t.TempDir(), "b.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	for i, row := range [][]any{{"Item", "Qty", 1}, {"a", 1, 5}, {"b", 2, 6}, {2024, 2025}, {3, 4}} {
		if err := f.SetSheetRow("Sheet1", "A"+string(rune('1'+i)), &row); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	for i, r := range []grid.Range{{R1: 1, C1: 1, R2: 3, C2: 2}, {R1: 4, C1: 1, R2: 5, C2: 2}, {R1: 1, C1: 3, R2: 3, C2: 3}} {
		e := edit(t, path, func(e *Editor) error { _, err := e.AddTable("Sheet1", r, TableOptions{}); return err })
		if now := e.allTables(); len(now) != i+1 || now[0].ref.String() != "A1:B3" || now[i].ref != r {
			t.Errorf("a table made at %s: %v", r, now)
		}
	}
}

// Rows a resize puts in read all of a column's rows where those above do, and
// so does the column's formula.
func TestResizeGrowsCalculated(t *testing.T) {
	path := filepath.Join(t.TempDir(), "b.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	for c, v := range map[string]any{"A1": "Item", "B1": "Part", "A2": 1, "A3": 2} {
		if err := f.SetCellValue("Sheet1", c, v); err != nil {
			t.Fatal(err)
		}
	}
	for c, v := range map[string]string{"B2": "A2/SUM($A$2:$A$3)", "B3": "A3/SUM($A$2:$A$3)"} {
		if err := f.SetCellFormula("Sheet1", c, v); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	edit(t, path, func(e *Editor) error {
		_, err := e.AddTable("Sheet1", grid.Range{R1: 1, C1: 1, R2: 3, C2: 2}, TableOptions{})
		return err
	})
	edit(t, path, func(e *Editor) error {
		_, err := e.ResizeTable("Table1", grid.Range{R1: 1, C1: 1, R2: 5, C2: 2})
		return err
	})
	x := sheetXML(t, path, "xl/worksheets/sheet1.xml")
	for _, want := range []string{"A2/SUM($A$2:$A$5)", "A4/SUM($A$2:$A$5)", "A5/SUM($A$2:$A$5)"} {
		if !strings.Contains(x, want) {
			t.Errorf("no =%s: %s", want, x)
		}
	}
	if x := sheetXML(t, path, "xl/tables/table1.xml"); !strings.Contains(x, "<calculatedColumnFormula>A2/SUM($A$2:$A$5)<") {
		t.Errorf("the column's formula: %s", x)
	}
}

// Rows a resize puts in do not name a column it leaves out: their formula says
// #REF! there, as the rows above do.
func TestResizeDropsColumnAndGrows(t *testing.T) {
	path := filepath.Join(t.TempDir(), "b.xlsx")
	f := excelize.NewFile()
	defer f.Close()
	for i, row := range [][]any{{"Qty", "Price", "Net"}, {1, 2}, {3, 4}} {
		if err := f.SetSheetRow("Sheet1", "A"+string(rune('1'+i)), &row); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	edit(t, path, func(e *Editor) error {
		_, err := e.AddTable("Sheet1", grid.Range{R1: 1, C1: 1, R2: 3, C2: 2}, TableOptions{Name: "T"})
		return err
	})
	edit(t, path, func(e *Editor) error { _, err := e.AddTableColumn("T", "Sum", "", "=[@Qty]*[@Price]"); return err })
	edit(t, path, func(e *Editor) error {
		_, err := e.ResizeTable("T", grid.Range{R1: 1, C1: 2, R2: 5, C2: 3})
		return err
	})
	x := sheetXML(t, path, "xl/worksheets/sheet1.xml")
	if strings.Contains(x, "Qty]") || strings.Count(x, "<f>#REF!*T[[#This Row],[Price]]</f>") != 4 {
		t.Errorf("the rows of the column do not agree: %s", x)
	}
}
