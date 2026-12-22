package xlsx

import (
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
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
		{"none", func(*excelize.File) error { return nil }, 9.140625},
		{"characters", func(f *excelize.File) error {
			n := uint8(10)
			return f.SetSheetProps("Sheet1", &excelize.SheetPropsOptions{BaseColWidth: &n})
		}, 11.140625},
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
