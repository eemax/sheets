package sheets

import (
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// A small pivot with a shared text dictionary and directly stored numbers.
// Include the report filter above it and blank cells inside its rectangle.
func pivotData(t *testing.T, records string) []byte {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	if _, err := f.NewSheet("Summary"); err != nil {
		t.Fatal(err)
	}
	for i, row := range [][]any{{"Place", "Qty"}, {"North", 2}, {"West", 8}} {
		cell, err := excelize.CoordinatesToCellName(1, i+1)
		if err != nil {
			t.Fatal(err)
		}
		if err := f.SetSheetRow("Sheet1", cell, &row); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.AddPivotTable(&excelize.PivotTableOptions{
		Name: "Totals", DataRange: "Sheet1!A1:B3", PivotTableRange: "Summary!C5:E9",
		Rows: []excelize.PivotTableField{{Data: "Place"}},
		Data: []excelize.PivotTableField{{Data: "Qty", Subtotal: "Sum"}},
	}); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellValue("Summary", "D8", 10); err != nil {
		t.Fatal(err)
	}
	if records != "" {
		f.Pkg.Store("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", []byte(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>`))
		f.Pkg.Store("xl/pivotCache/pivotCacheRecords1.xml", []byte(`<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2">`+records+`</pivotCacheRecords>`))
	}
	buf, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	b := editPart(t, buf.Bytes(), "xl/pivotTables/pivotTable1.xml", func(s string) string {
		return strings.Replace(s, "<location ", `<location rowPageCount="1" colPageCount="1" `, 1)
	})
	if records == "" {
		return b
	}
	return editPart(t, b, "xl/pivotCache/pivotCacheDefinition1.xml", func(string) string {
		return `<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" refreshOnLoad="1" recordCount="2">
			<cacheSource type="worksheet"><worksheetSource ref="A1:B3" sheet="Sheet1"/></cacheSource>
			<cacheFields count="2"><cacheField name="Place"><sharedItems><s v="West"/><s v="North"/></sharedItems></cacheField><cacheField name="Qty"/></cacheFields></pivotCacheDefinition>`
	})
}

const pivotRecords = `<r><x v="1"/><n v="2"/></r><r><x v="0"/><n v="8"/></r>`

func TestPivotAges(t *testing.T) {
	for _, tc := range []struct {
		records        string
		stale, unknown bool
	}{
		{pivotRecords, false, false},
		{strings.Replace(pivotRecords, `<x v="1"/>`, `<s v="north"/>`, 1), false, false},
		{strings.Replace(pivotRecords, `v="8"`, `v="9"`, 1), true, false},
		{strings.Replace(pivotRecords, `v="1"`, `v="0"`, 1), true, false},
		{strings.Replace(pivotRecords, `v="1"`, `v="3"`, 1), false, true},
		{"", false, true},
	} {
		b := pivotData(t, tc.records)
		w, err := Begin("Sales.xlsx", b)
		if err != nil {
			t.Fatal(err)
		}
		ps, err := w.Pivots()
		if err != nil || len(ps) != 1 {
			t.Fatalf("pivots: %+v %v", ps, err)
		}
		p := ps[0]
		if p.Name != "Totals" || p.Area != (Area{"Summary", 3, 3, 9, 5}) || p.Stale != tc.stale || (p.Unknown != "") != tc.unknown {
			t.Errorf("%s: %+v", tc.records, p)
		}
	}
}

func TestPivotAfterEdit(t *testing.T) {
	for _, records := range []string{"", pivotRecords} {
		b := pivotData(t, records)
		for _, mode := range []string{"always", "never"} {
			t.Setenv("SHEETS_STREAM", mode)
			w, err := Open("Sales.xlsx", b)
			if err != nil {
				t.Fatal(err)
			}
			check := func(book *Workbook, want bool, top int) {
				t.Helper()
				ps, err := book.Pivots()
				if err != nil || len(ps) != 1 || ps[0].Stale != want || ps[0].Area.Row1 != top || (ps[0].Unknown != "") != (records == "" && !want) {
					t.Fatalf("%s (%s) want stale=%t top=%d: %+v %v", mode, records, want, top, ps, err)
				}
			}
			check(w, false, 3)
			moved := run(t, w, "rows", "insert", "Summary!1").After
			check(moved, false, 4)
			changed := run(t, moved, "set", "Sheet1!B3", "9").After
			check(changed, true, 4)
			check(run(t, changed, "set", "Sheet1!C3", "5").After, true, 4)
			check(run(t, changed, "set", "Sheet1!B3", "8").After, false, 4)
			check(w, false, 3)
		}
	}
}

// A change can also make a stale file current again. The records,
// where available, take precedence over the state at opening.
func TestPivotRestored(t *testing.T) {
	b := pivotData(t, strings.Replace(pivotRecords, `v="8"`, `v="9"`, 1))
	w, err := Open("Sales.xlsx", b)
	if err != nil {
		t.Fatal(err)
	}
	after := run(t, w, "set", "Sheet1!B3", "9").After
	if ps, err := after.Pivots(); err != nil || len(ps) != 1 || ps[0].Stale || ps[0].Unknown != "" {
		t.Fatalf("table agrees with its source: %+v %v", ps, err)
	}
}

func TestPivotInvalid(t *testing.T) {
	b := editPart(t, pivotData(t, pivotRecords), "xl/pivotCache/pivotCacheDefinition1.xml", func(s string) string {
		return strings.Replace(s, "<pivotCacheDefinition ", `<pivotCacheDefinition invalid="1" `, 1)
	})
	w, err := Open("Sales.xlsx", b)
	if err != nil {
		t.Fatal(err)
	}
	if ps, err := w.Pivots(); err != nil || len(ps) != 1 || !ps[0].Stale || ps[0].Unknown != "" {
		t.Fatalf("invalid cache: %+v %v", ps, err)
	}
}

// Excel can give differently cased labels the same shared item, and
// represent the blank tail of a whole column by a single missing item.
func TestPivotSharedItems(t *testing.T) {
	b := pivotData(t, pivotRecords)
	cache := "xl/pivotCache/pivotCacheDefinition1.xml"
	b = editPart(t, b, cache, func(s string) string {
		s = strings.Replace(s, `ref="A1:B3"`, `ref="A1:B1048576"`, 1)
		s = strings.Replace(s, `recordCount="2"`, `recordCount="3"`, 1)
		return strings.Replace(s, `<s v="West"/><s v="North"/>`, `<s v="North"/><m/>`, 1)
	})
	b = editPart(t, b, "xl/pivotCache/pivotCacheRecords1.xml", func(s string) string {
		s = strings.Replace(s, `count="2"`, `count="3"`, 1)
		return strings.Replace(s, pivotRecords, `<r><x v="0"/><n v="2"/></r><r><x v="0"/><n v="8"/></r><r><x v="1"/><m/></r>`, 1)
	})
	w, err := Open("Sales.xlsx", b)
	if err != nil {
		t.Fatal(err)
	}
	check := func(book *Workbook, stale bool) {
		t.Helper()
		if ps, err := book.Pivots(); err != nil || len(ps) != 1 || ps[0].Stale != stale || ps[0].Unknown != "" {
			t.Fatalf("want stale=%t: %+v %v", stale, ps, err)
		}
	}
	check(w, true) // West is not North
	check(run(t, w, "set", "Sheet1!A3", "North").After, false)
	match := run(t, w, "set", "Sheet1!A3", "north").After
	check(match, false)
	check(run(t, match, "set", "Sheet1!C500", "9").After, false)
	check(run(t, match, "set", "Sheet1!B500", "0").After, true)
	check(run(t, match, "set", "Sheet1!B4", "0").After, true)
}
