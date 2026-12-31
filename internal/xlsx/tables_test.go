package xlsx

import (
	"archive/zip"
	"bytes"
	"os"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

var (
	tableRef  = regexp.MustCompile(`<table [^>]*\sref="([^"]+)"`)
	filterRef = regexp.MustCompile(`<autoFilter ref="([^"]+)"`)
)

// tableState reads the table part: its range, filter range, and whether it
// still counts a totals row.
func tableState(t *testing.T, path string) (ref, filter string, totals bool) {
	t.Helper()
	x := sheetXML(t, path, "xl/tables/table1.xml")
	m, f := tableRef.FindStringSubmatch(x), filterRef.FindStringSubmatch(x)
	if m == nil || f == nil {
		t.Fatalf("table part: %s", x)
	}
	return m[1], f[1], strings.Contains(x, `totalsRowCount="1"`)
}

func edit(t *testing.T, path string, fn func(e *Editor) error) *Editor {
	t.Helper()
	e, err := OpenEditor(path, false)
	if err != nil {
		t.Fatal(err)
	}
	if err := fn(e); err != nil {
		t.Fatal(err)
	}
	if err := e.Save(false); err != nil {
		t.Fatal(err)
	}
	return e
}

// An Excel table (stored under an absolute path, as openpyxl writes it,
// which excelize does not adjust) follows rows added above its totals row,
// keeps that totals row, and loses it only when it is deleted.
func TestTablesFollowRows(t *testing.T) {
	path := fixture(t, "tables.xlsx")

	// Append one row the way write --append does.
	edit(t, path, func(e *Editor) error {
		if err := e.InsertRows("Sales", 5, 1); err != nil {
			return err
		}
		e.ExtendTable("Sales", grid.Range{R1: 2, C1: 1, R2: 4, C2: 3}, 1)
		return e.Set("Sales", 5, 1, input.Parse("West", false))
	})
	if ref, filter, totals := tableState(t, path); ref != "A1:C6" || filter != "A1:C5" || !totals {
		t.Errorf("after append: ref %s, filter %s, totals row %v", ref, filter, totals)
	}

	// What a table cannot do without is refused.
	e, _ := OpenEditor(path, false)
	for what, err := range map[string]error{
		"header row":    e.DeleteRows("Sales", 1, 1),
		"all data rows": e.DeleteRows("Sales", 2, 5),
		"every column":  e.DeleteCols("Sales", 1, 4),
		"clear":         e.Clear("Sales"),
	} {
		if err == nil || !strings.Contains(err.Error(), "SalesT") {
			t.Errorf("%s: err = %v", what, err)
		}
	}

	// Rows above and columns to the left move it; deleting its totals row
	// leaves a table without one.
	edit(t, path, func(e *Editor) error {
		if err := e.InsertCols("Sales", 1, 1); err != nil {
			return err
		}
		return e.DeleteRows("Sales", 6, 6)
	})
	if ref, filter, totals := tableState(t, path); ref != "B1:D5" || filter != "B1:D5" || totals {
		t.Errorf("after moves: ref %s, filter %s, totals row %v", ref, filter, totals)
	}
}

// Column names follow the header cells, as Excel requires; an emptied
// header gets a name, as Excel would give it.
func TestTableColumnNames(t *testing.T) {
	path := fixture(t, "tables.xlsx")
	e := edit(t, path, func(e *Editor) error {
		if err := e.Set("Sales", 1, 2, input.Parse("Qty", false)); err != nil {
			return err
		}
		return e.Set("Sales", 1, 3, input.Value{})
	})
	x := sheetXML(t, path, "xl/tables/table1.xml")
	if !strings.Contains(x, `name="Region"`) || !strings.Contains(x, `name="Qty"`) || !strings.Contains(x, `name="Column1"`) {
		t.Errorf("columns: %s", x)
	}
	if !strings.Contains(x, `<tableStyleInfo name="TableStyleMedium2"`) {
		t.Errorf("table style lost: %s", x)
	}
	f, _ := excelize.OpenFile(path)
	defer f.Close()
	if v, _ := f.GetCellValue("Sales", "C1"); v != "Column1" {
		t.Errorf("C1 = %q", v)
	}
	// The totals row and E2 name SalesT[Units]: they follow the rename.
	w := strings.Join(e.Warnings(), "\n")
	if !strings.Contains(w, `columns of Excel table "SalesT" renamed after their headers: "Units" → "Qty", "Price" → "Column1"; formulas naming them now use the new names`) ||
		!strings.Contains(w, `header C1 of Excel table "SalesT" was empty; it is now "Column1"`) {
		t.Errorf("warnings: %s", w)
	}
	for cell, want := range map[string]string{"B5": "SUBTOTAL(109,SalesT[Qty])", "E2": "SUM(SalesT[Qty])"} {
		if got, _ := f.GetCellFormula("Sales", cell); got != want {
			t.Errorf("%s = %s, want %s", cell, got, want)
		}
	}
}

// Formulas inside a table name its columns without the table's name, in
// cells and in the table's own definitions; they follow renames too.
func TestRenameInsideTable(t *testing.T) {
	path := writeBook(t, [][]string{{"Name", "Units", "Price", "Total"}, {"Ada", "2", "3"}, {"Bob", "4", "5"}})
	f, _ := excelize.OpenFile(path)
	if err := f.AddTable("Data", &excelize.Table{Range: "A1:D3", Name: "Orders"}); err != nil {
		t.Fatal(err)
	}
	for _, at := range []string{"D2", "D3"} {
		if err := f.SetCellFormula("Data", at, "[@Units]*[@Price]"); err != nil {
			t.Fatal(err)
		}
	}
	f.SetCellFormula("Data", "F1", "SUM(Orders[Units])")
	f.Save()
	f.Close()
	edit(t, path, func(e *Editor) error { return e.Set("Data", 1, 2, input.Parse("Qty", false)) })
	f, _ = excelize.OpenFile(path)
	defer f.Close()
	for cell, want := range map[string]string{"D2": "[@Qty]*[@Price]", "D3": "[@Qty]*[@Price]", "F1": "SUM(Orders[Qty])"} {
		if got, _ := f.GetCellFormula("Data", cell); got != want {
			t.Errorf("%s = %s, want %s", cell, got, want)
		}
	}
}

// A table excelize made (a relative part path, which excelize does adjust,
// rewriting the part its own way) comes out as sheets writes it.
func TestTablesExcelizeMade(t *testing.T) {
	path := writeBook(t, [][]string{{"Name", "Score"}, {"Ada", "9"}, {"Bob", "4"}})
	f, _ := excelize.OpenFile(path)
	if err := f.AddTable("Data", &excelize.Table{Range: "A1:B3", Name: "Scores", StyleName: "TableStyleLight9"}); err != nil {
		t.Fatal(err)
	}
	if err := f.Save(); err != nil {
		t.Fatal(err)
	}
	f.Close()
	edit(t, path, func(e *Editor) error { return e.InsertRows("Data", 3, 2) })
	if ref, filter, _ := tableState(t, path); ref != "A1:B5" || filter != "A1:B5" {
		t.Errorf("ref %s, filter %s", ref, filter)
	}
	if x := sheetXML(t, path, "xl/tables/table1.xml"); !strings.Contains(x, "TableStyleLight9") {
		t.Errorf("table style lost: %s", x)
	}
}

// Formulas that use a sheet's tables by name use the sheet.
func TestReferencesThroughTables(t *testing.T) {
	path := fixture(t, "tables.xlsx")
	edit(t, path, func(e *Editor) error {
		if _, _, err := e.EnsureSheet("Report"); err != nil {
			return err
		}
		for c, f := range []string{"=SUM(SalesT[Units])", "=ROWS(SalesT)", `="SalesTx"`, "=SalesTotal*2"} {
			if err := e.Set("Report", 1, c+1, input.Parse(f, false)); err != nil {
				return err
			}
		}
		return nil
	})
	e, _ := OpenEditor(path, false)
	if refs := strings.Join(e.References("Sales"), ", "); refs != "Report!A1, Report!B1" {
		t.Errorf("references = %s", refs)
	}
}

// A pivot table that reads a table by its name follows a rename, and is told
// of when the table goes.
func TestPivotOfATable(t *testing.T) {
	book := func() string {
		path := fixture(t, "tables.xlsx")
		rewriteParts(t, path, func(name string, b []byte) []byte {
			// Give the cache a live owner. An orphan is discarded at save.
			if name == "xl/worksheets/_rels/sheet1.xml.rels" {
				return []byte(strings.Replace(string(b), "</Relationships>", `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`, 1))
			}
			if name == "xl/workbook.xml" {
				return []byte(strings.Replace(string(b), "</workbook>", `<pivotCaches><pivotCache cacheId="1" r:id="rId99"/></pivotCaches></workbook>`, 1))
			}
			if name == "xl/workbook.xml.rels" || name == "xl/_rels/workbook.xml.rels" {
				return []byte(strings.Replace(string(b), "</Relationships>", `<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>`, 1))
			}
			return b
		})
		addPart(t, path, "xl/pivotTables/pivotTable1.xml", `<pivotTableDefinition name="Summary" cacheId="1"><location ref="K1:M4"/></pivotTableDefinition>`)
		addPart(t, path, "xl/pivotCache/pivotCacheDefinition1.xml", `<pivotCacheDefinition xmlns="x"><cacheSource type="worksheet"><worksheetSource name="`+firstTable(t, path)+`"/></cacheSource></pivotCacheDefinition>`)
		return path
	}
	path := book()
	name := firstTable(t, path)
	edit(t, path, func(e *Editor) error { _, err := e.RenameTable(name, "Orders"); return err })
	if x := sheetXML(t, path, "xl/pivotCache/pivotCacheDefinition1.xml"); !strings.Contains(x, `name="Orders"`) {
		t.Errorf("renamed, the pivot table reads %s", x)
	}
	path = book()
	edit(t, path, func(e *Editor) error {
		res, err := e.RemoveTable(name)
		if notes := strings.Join(res.Notes, "\n"); !strings.Contains(notes, "a pivot table read from "+name) {
			t.Errorf("removed: %q", notes)
		}
		return err
	})
}

func firstTable(t *testing.T, path string) string {
	t.Helper()
	wb, err := Read(path)
	if err != nil {
		t.Fatal(err)
	}
	for _, s := range wb.Sheets {
		for _, tb := range s.Tables {
			return tb.Name
		}
	}
	t.Fatal("no table")
	return ""
}

func addPart(t *testing.T, path, name, text string) {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		if err := zw.Copy(zf); err != nil {
			t.Fatal(err)
		}
	}
	w, err := zw.Create(name)
	if err == nil {
		_, err = w.Write([]byte(text))
	}
	if err == nil {
		err = zw.Close()
	}
	if err == nil {
		err = os.WriteFile(path, out.Bytes(), 0o644)
	}
	if err != nil {
		t.Fatal(err)
	}
}

// A span may end on the table's own sheet. Even when it reads a name
// instead of a cell, its sheets follow the rename in the table part.
func TestTableSpanRename(t *testing.T) {
	src := tableSource{sheet: "Mar", tablePart: tablePart{
		ref: grid.Range{R1: 1, C1: 1, R2: 3, C2: 1}, headers: 1,
		xml: []byte(`<table ref="A1:A3"><tableColumns><tableColumn name="Units"><calculatedColumnFormula>SUM(Jan:Mar!Tax)</calculatedColumnFormula><totalsRowFormula>SUM(Jan:Mar!$B$1)</totalsRowFormula></tableColumn></tableColumns></table>`),
	}}
	out, ok := tablePartNow(src, []func(string) string{
		func(f string) string { return formula.RenameSheet(f, "Mar", "Dec") },
	})
	if !ok || strings.Count(string(out), "SUM(Jan:Dec!") != 2 {
		t.Errorf("table formulas after rename: %s", out)
	}
}
