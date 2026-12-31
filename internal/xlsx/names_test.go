package xlsx

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// The names Excel keeps for filters and printing are not local names
// that an INDIRECT might resolve differently across sheets.
func TestIndirectAcrossBuiltInNames(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	must(t, f.SetSheetName("Sheet1", "Src"))
	_, err := f.NewSheet("Dst")
	must(t, err)
	must(t, f.SetCellValue("Src", "A1", "Qty"))
	must(t, f.SetCellValue("Src", "A2", 7))
	must(t, f.SetCellFormula("Src", "B2", `INDIRECT("Src!A"&2)`))
	must(t, f.AutoFilter("Src", "A1:A2", nil))
	must(t, f.SetDefinedName(&excelize.DefinedName{Name: "_xlnm.Print_Area", Scope: "Dst", RefersTo: "Dst!$A$1:$B$4"}))
	buf, err := f.WriteToBuffer()
	must(t, err)
	e, err := OpenEditorData("book.xlsx", buf.Bytes())
	must(t, err)
	defer e.Close()
	res, err := e.CopyRange("Src", rng("B2"), "Dst", rng("B2"), CopyOptions{})
	must(t, err)
	if strings.Contains(strings.Join(res.Notes, " "), "sheet-local") {
		t.Error(res.Notes)
	}
	_, err = e.MoveRange("Src", rng("B2"), "Dst", rng("B3"))
	must(t, err)
	_, err = e.SetName("Units", "Src", "Src!$A$2", "")
	must(t, err)
	if _, err := e.MoveRange("Dst", rng("B3"), "Src", rng("B2")); err == nil || !strings.Contains(err.Error(), "sheet-local") {
		t.Errorf("expected refusal with a local name, got %v", err)
	}
}

// namesBook is testdata/names.xlsx, each named part passed through fn, and
// extra parts added.
func namesBook(t *testing.T, edit map[string]func(string) string, extra map[string]string) string {
	t.Helper()
	zr, err := zip.OpenReader("testdata/names.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	put := func(name, text string) {
		w, err := zw.Create(name)
		if err == nil {
			_, err = io.WriteString(w, text)
		}
		if err != nil {
			t.Fatal(err)
		}
	}
	for _, zf := range zr.File {
		r, err := zf.Open()
		if err != nil {
			t.Fatal(err)
		}
		b, err := io.ReadAll(r)
		if err != nil {
			t.Fatal(err)
		}
		text := string(b)
		if fn := edit[zf.Name]; fn != nil {
			if text = fn(text); text == string(b) {
				t.Fatalf("%s: the edit changed nothing", zf.Name)
			}
		}
		put(zf.Name, text)
	}
	for name, text := range extra {
		put(name, text)
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "names.xlsx")
	if err := os.WriteFile(path, buf.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}
	return path
}

// editNames runs one change on a workbook, saved.
func editNames(t *testing.T, path string, fn func(e *Editor) error) {
	t.Helper()
	e, err := OpenEditor(path, false)
	if err != nil {
		t.Fatal(err)
	}
	defer e.Close()
	if err := fn(e); err != nil {
		t.Fatal(err)
	}
	if err := e.Save(false); err != nil {
		t.Fatal(err)
	}
}

func hasAll(t *testing.T, what, text string, want ...string) {
	t.Helper()
	for _, w := range want {
		if !strings.Contains(text, w) {
			t.Errorf("%s: no %s in\n%s", what, w, text)
		}
	}
}

// A rename reaches the places excelize does not write itself, and leaves
// every formula the kind it was.
func TestRenameNameReaches(t *testing.T) {
	const x14 = `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">` +
		`<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">` +
		`<x14:cfRule type="expression" priority="9" id="{00000000-0000-0000-0000-000000000001}"><xm:f>$B2&gt;Tax*"Tax"</xm:f></x14:cfRule><xm:sqref>B2:B4</xm:sqref>` +
		`</x14:conditionalFormatting></x14:conditionalFormattings></ext>` +
		`<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">` +
		`<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:sparklines>` +
		`<x14:sparkline><xm:f>Tax</xm:f><xm:sqref>E2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`
	path := namesBook(t, map[string]func(string) string{
		// These caches must belong to live pivots to survive a save.
		"xl/worksheets/_rels/sheet2.xml.rels": func(s string) string {
			return strings.Replace(s, "</Relationships>", `<Relationship Id="rId91" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable9.xml"/><Relationship Id="rId92" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable10.xml"/></Relationships>`, 1)
		},
		"xl/worksheets/sheet2.xml": func(s string) string {
			return strings.Replace(s, "</worksheet>", x14+"</worksheet>", 1)
		},
		"xl/charts/chart1.xml": func(s string) string { return strings.Replace(s, "[0]!Steps", "[0]!Tax", 1) },
		"[Content_Types].xml": func(s string) string {
			for part, typ := range map[string]string{
				"ctrlProps/ctrlProp1":               "application/vnd.ms-excel.controlproperties+xml",
				"pivotTables/pivotTable9":           "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml",
				"pivotTables/pivotTable10":          "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml",
				"pivotCache/pivotCacheDefinition9":  "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml",
				"pivotCache/pivotCacheDefinition10": "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml",
			} {
				s = strings.Replace(s, "</Types>", `<Override PartName="/xl/`+part+`.xml" ContentType="`+typ+`"/></Types>`, 1)
			}
			return s
		},
	}, map[string]string{
		"xl/ctrlProps/ctrlProp1.xml":                 `<formControlPr xmlns="x" objectType="Drop" fmlaLink="Tax" fmlaRange="Tax!$A$1:$A$2"/>`,
		"xl/pivotTables/pivotTable10.xml":            `<pivotTableDefinition name="Report10" cacheId="10"><location ref="L1:L3"/></pivotTableDefinition>`,
		"xl/pivotTables/_rels/pivotTable10.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition10.xml"/></Relationships>`,
		"xl/pivotTables/pivotTable9.xml":             `<pivotTableDefinition name="Report9" cacheId="9"><location ref="K1:K3"/></pivotTableDefinition>`,
		"xl/pivotTables/_rels/pivotTable9.xml.rels":  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition9.xml"/></Relationships>`,
		"xl/pivotCache/pivotCacheDefinition9.xml":    `<pivotCacheDefinition xmlns="x"><cacheSource type="worksheet"><worksheetSource name="Tax"/></cacheSource></pivotCacheDefinition>`,
		"xl/pivotCache/pivotCacheDefinition10.xml":   `<pivotCacheDefinition xmlns="x"><cacheSource type="worksheet"><worksheetSource ref="A1:B2" sheet="Tax"/></cacheSource></pivotCacheDefinition>`,
	})
	editNames(t, path, func(e *Editor) error {
		ch, err := e.RenameName("tax", "", "VAT")
		kinds := map[string]int{}
		for _, u := range ch.Uses {
			kinds[u.Kind]++
		}
		for k, n := range map[string]int{"formula": 10, "name": 1, "table": 1, "conditional format": 2, "validation": 2, "sparkline": 1, "chart": 1, "form control": 1, "pivot table": 1} {
			if kinds[k] != n {
				t.Errorf("%d %s uses, want %d (%v)", kinds[k], k, n, ch.Uses)
			}
		}
		return err
	})
	hasAll(t, "Rates", sheetXML(t, path, "xl/worksheets/sheet1.xml"),
		`t="shared" ref="D3:D5" si="0">B3*VAT<`, `Rate+RATE(1,-2,1)`)
	hasAll(t, "Sales", sheetXML(t, path, "xl/worksheets/sheet2.xml"),
		`$B2&gt;VAT*&#34;Tax&#34;`, `<xm:f>VAT</xm:f>`)
	hasAll(t, "Plan", sheetXML(t, path, "xl/worksheets/sheet3.xml"),
		`t="array" ref="B1:B3">Steps*VAT<`, `Rates!VAT*Tax!A1`, `_xlfn.LET(_xlpm.Tax,2,_xlpm.Tax*3)+VAT`,
		`<xm:f>Rates!$B$3+VAT</xm:f>`, `<formula1>VAT</formula1>`, `$A1&gt;VAT`)
	hasAll(t, "chart", sheetXML(t, path, "xl/charts/chart1.xml"), "[0]!VAT")
	hasAll(t, "table", sheetXML(t, path, "xl/tables/table1.xml"), "[Units]]*VAT")
	hasAll(t, "control", sheetXML(t, path, "xl/ctrlProps/ctrlProp1.xml"), `fmlaLink="VAT" fmlaRange="Tax!$A$1:$A$2"`)
	hasAll(t, "pivot", sheetXML(t, path, "xl/pivotCache/pivotCacheDefinition9.xml"), `name="VAT"`)
	hasAll(t, "pivot of a sheet", sheetXML(t, path, "xl/pivotCache/pivotCacheDefinition10.xml"), `sheet="Tax"`)
	validPackage(t, path)
}

// Names keep their attributes when renamed, moved and carried through rows
// inserted and sheets moved, and stay the sheet's they were.
func TestNamesKeptWhole(t *testing.T) {
	path := namesBook(t, nil, nil)
	names := func(want ...string) {
		t.Helper()
		b := sheetXML(t, path, "xl/workbook.xml")
		hasAll(t, "names", b[strings.Index(b, "<definedNames>"):strings.Index(b, "</definedNames>")], want...)
	}
	editNames(t, path, func(e *Editor) error { _, err := e.RenameName("Net", "", "Rest"); return err })
	names(`hidden="true" name="Rest">1-Tax<`)
	editNames(t, path, func(e *Editor) error { return e.InsertRows("Rates", 1, 2) })
	names(`comment="VAT, as of 2026" name="Tax">Rates!$B$4<`, `hidden="true" name="Rest">1-Tax<`, `localSheetId="0" name="Rate">Rates!$B$4<`)
	editNames(t, path, func(e *Editor) error { _, err := e.SetName("TAX", "", "Rates!$B$5", ""); return err })
	names(`comment="VAT, as of 2026" name="Tax">Rates!$B$5<`)
	editNames(t, path, func(e *Editor) error { return e.MoveSheet("Rates", "", "Plan", false, false) })
	names(`localSheetId="2" name="Rate">Rates!$B$4<`)
	validPackage(t, path)
}
