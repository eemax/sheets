package xlsx

import (
	"archive/zip"
	"bytes"
	"math"
	"path/filepath"
	"regexp"
	"slices"
	"testing"

	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// Which formulas count the rows a filter hides: judged by the call each range
// stands in, not by the formula.
func TestFilterReaders(t *testing.T) {
	const counted, left, not = "counted", "left", ""
	f := excelize.NewFile()
	for r := 1; r <= 11; r++ {
		f.SetCellValue("Sheet1", grid.CellName(r, 1), []string{"State", "Open", "Shut"}[map[bool]int{true: 0, false: 1 + r%2}[r == 1]])
		f.SetCellValue("Sheet1", grid.CellName(r, 2), r*10)
	}
	f.SetCellValue("Sheet1", "B1", "Units")
	f.SetDefinedName(&excelize.DefinedName{Name: "Units", RefersTo: "Sheet1!$B$2:$B$11"})
	f.SetDefinedName(&excelize.DefinedName{Name: "Mängd.1", RefersTo: "Sheet1!$B$2:$B$11"})
	f.NewSheet("Other")
	f.SetDefinedName(&excelize.DefinedName{Name: "Here", RefersTo: "Sheet1!$B$2:$B$11", Scope: "Other"})
	cases := []struct{ formula, want string }{
		{"SUM(B2:B11)", counted}, {"SUM(Units)", counted}, {"SUM(units)+1", counted}, {"SUM(MÄNGD.1)", counted}, {"SUM(Here)", counted}, {"SUM(Other!Here)", counted}, {"SUBTOTAL(9,Units)", left},
		{"SUBTOTAL(9,B2:B11)", left}, {"SUBTOTAL(109,B2:B11)", left},
		{"AGGREGATE(9,5,B2:B11)", left}, {"AGGREGATE(9,7,B2:B11)", left}, {"AGGREGATE(9,4,B2:B11)", counted}, {"AGGREGATE(9,6,B2:B11)", counted}, {"AGGREGATE(9,0,B2:B11)", counted},
		{"SUM(B2:B11)-SUBTOTAL(9,B2:B11)", counted},
		{"SUMX2MY2(B2:B11,B2:B11)", counted}, {"RANK(B2,B2:B11)", counted}, {"MAXA(B2:B11)", counted}, {"SUMSQ(B2:B11)", counted}, {"GEOMEAN(B2:B11)", counted},
		{"TEXTJOIN(\",\",TRUE,B2:B11)", counted}, {"COUNTIF(A2:A11,\"Open\")", counted}, {"SUM(INDEX(A2:B11,0,2))", counted},
		{"ROWS(B2:B11)", not}, {"VLOOKUP(\"Open\",A2:B11,2,FALSE)", not}, {"SUM(B2:B2)", not}, {"SUM(B2:B3)", counted}, {"SUM(D20:D30)", not}, {"B2*2", not},
		{"SUMPRODUCT(SUBTOTAL(103,OFFSET(A2,ROW(A2:A11)-2,0))*B2:B11)", left},
	}
	for i, c := range cases {
		if err := f.SetCellFormula("Other", grid.CellName(i+1, 1), sheet1Of(c.formula)); err != nil {
			t.Fatal(err)
		}
	}
	book := filepath.Join(t.TempDir(), "b.xlsx")
	if err := f.SaveAs(book); err != nil {
		t.Fatal(err)
	}
	ed, err := OpenEditor(book, false)
	if err != nil {
		t.Fatal(err)
	}
	defer ed.Close()
	if _, err := ed.Filter("Sheet1", FilterOptions{Range: grid.Range{R1: 1, C1: 1, R2: 11, C2: 2}, Set: []FilterChoice{{Col: 1, Cond: "= Open"}}}); err != nil {
		t.Fatal(err)
	}
	count, leave := FilterReaders(ed.Workbook(), "Sheet1", grid.Range{R1: 1, C1: 1, R2: 11, C2: 2})
	for i, c := range cases {
		at, got := grid.FormatRef("Other", grid.Range{R1: i + 1, C1: 1, R2: i + 1, C2: 1}), not
		switch {
		case slices.Contains(count, at):
			got = counted
		case slices.Contains(leave, at):
			got = left
		}
		if got != c.want {
			t.Errorf("%s: %q, want %q", c.formula, got, c.want)
		}
	}
}

var onSheet1 = regexp.MustCompile(`\b[A-D]\d+(:[A-D]\d+)?\b`)

// sheet1Of has a formula's references read Sheet1.
func sheet1Of(f string) string { return onSheet1.ReplaceAllString(f, "Sheet1!$0") }

// The sheet's own filter as read: with what the scanner knows, and as encoding/xml
// reads it where something odd stands before it.
func TestFilterXML(t *testing.T) {
	const el = `autoFilter ref="A1:B9"><x:filterColumn colId="0"><x:filters><x:filter val="a &amp; b"/></x:filters></x:filterColumn></`
	for _, before := range []string{"", "<!-- odd -->"} {
		part := before + `<x:worksheet xmlns:x="m"><x:sheetData></x:sheetData><x:` + el + `x:autoFilter></x:worksheet>`
		var zipped bytes.Buffer
		zw := zip.NewWriter(&zipped)
		w, _ := zw.Create("s.xml")
		w.Write([]byte(part))
		zw.Close()
		zr, err := zip.NewReader(bytes.NewReader(zipped.Bytes()), int64(zipped.Len()))
		if err != nil {
			t.Fatal(err)
		}
		p := &pkg{files: map[string]*zip.File{"s.xml": zr.File[0]}}
		sh := grid.NewSheet("S")
		if _, err := p.worksheet("s.xml", math.MaxInt, sh, &layout{}, nil, nil, nil, func(int, int) bool { return false }, nil); err != nil {
			t.Fatal(err)
		}
		f, err := filter.Parse(sh.FilterXML)
		if err != nil || len(f.Columns) != 1 || !f.Active() {
			t.Fatalf("%q is read as %q: %v", part, sh.FilterXML, err)
		}
		if says := f.Columns[0].Words(false, false); says != "= a & b" {
			t.Errorf("%q says %q", sh.FilterXML, says)
		}
	}
}
