package xlsx

import (
	"fmt"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/input"
)

// Whole columns in arithmetic are 1,048,576 rows, blanks and all.
func TestWholeColumns(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "1", "A2": "2", "A3": "1", "B1": "10", "B2": "20", "B3": "30",
		"D1": "=SUMPRODUCT((A:A=1)*Rates!A:A)|1000", "D2": "=SUMPRODUCT((A:A=1)*ROW(A:A))|4", "D3": `=SUMPRODUCT(--(A:A=""))|1048573`}, "")
	bothEditors(t, func(t *testing.T) {
		if res := checkData(t, "a.xlsx", data); len(res.Differ) > 0 {
			t.Errorf("called wrong: %+v", res.Differ)
		}
		out := editedBy(t, data, func(e fixEditor) error { return e.Set("S", 1, 1, input.Parse("2", false)) })
		wantResults(t, resultsOf(t, out), "D1=0 D2=3 D3=1048573")
	})
}

// SUBTOTAL(109) and AGGREGATE(9,5) leave out rows hidden by hand.
func TestHiddenRows(t *testing.T) {
	data := linkedParts(t, map[string]string{"B1": "1", "B2": "2", "B3": "3", "D1": "=SUBTOTAL(109,B1:B3)|4", "D3": "=AGGREGATE(9,5,B1:B3)|4", "D4": "=SUBTOTAL(109,B1:B3)"}, "")
	data = patchZip(t, data, "xl/worksheets/sheet1.xml", func(x string) string { return strings.Replace(x, `<row r="2">`, `<row r="2" hidden="1">`, 1) })
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, func(e fixEditor) error { return e.Set("S", 1, 2, input.Parse("5", false)) })
		got := resultsOf(t, out)
		for _, c := range []string{"D1", "D3", "D4"} {
			if got[c] != "8" && got[c] != "?" {
				t.Errorf("%s = %s, want 8 or unknown", c, got[c])
			}
		}
	})
}

// No formula takes the program down.
func TestPanics(t *testing.T) {
	for _, f := range []string{"=TAKE((A1:A3,B1:B3),2)", "=DROP((A1:A3,B1:B3),1)", "=OFFSET(A2,0,0,1E+20)", "=SUM(OFFSET(A2,0,0,1E+30,1))"} {
		data := linkedParts(t, map[string]string{"A1": "1", "A2": "2"}, "")
		bothEditors(t, func(t *testing.T) {
			defer func() {
				if r := recover(); r != nil {
					t.Errorf("%s panics: %s", f, strings.SplitN(fmt.Sprint(r), "\n", 2)[0])
				}
			}()
			out := editedBy(t, data, func(e fixEditor) error { return e.Set("S", 5, 5, input.Parse(f, false)) })
			if got := resultsOf(t, out)["E5"]; got == "0" {
				t.Errorf("%s = 0", f)
			}
		})
	}
}

// LET's names end at its parenthesis.
func TestLetScope(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "10", "D1": "=_xlfn.LET(_xlpm.Base,5,Tot)", "D2": `=_xlfn.LET(_xlpm.x,A1:A3,ROWS(INDIRECT("x")))`}, "")
	data = patchZip(t, data, "xl/workbook.xml", func(x string) string {
		return strings.Replace(x, "<definedNames>", `<definedNames><definedName name="Base">S!$A$1</definedName><definedName name="Tot">Base*2</definedName>`, 1)
	})
	bothEditors(t, func(t *testing.T) { wantResults(t, resultsOf(t, fixedBy(t, data)), "D1=20") })
}

// AGGREGATE 12 to 19 skip nested subtotals under options 0 to 3.
func TestAggregateNested(t *testing.T) {
	data := linkedParts(t, map[string]string{"C1": "1", "C2": "2", "C3": "=SUBTOTAL(9,C1:C2)", "D1": "=AGGREGATE(14,0,C1:C3,1)", "D2": "=AGGREGATE(12,0,C1:C3)"}, "")
	bothEditors(t, func(t *testing.T) { wantResults(t, resultsOf(t, fixedBy(t, data)), "D1=2 D2=1.5") })
}

// A sheet without <sheetViews>, as other programs may write it, is copied.
func TestCopySheetWithoutViews(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "1", "B1": "=A1*2|2"}, "")
	e, err := OpenEditorData("a.xlsx", data)
	must(t, err)
	defer e.Close()
	must(t, e.MoveSheet("Rates", "S", "", false, false))
	_, err = e.CopySheet("S", "S2")
	must(t, err)
	out, err := e.Render()
	must(t, err)
	wb, err := ReadBytes(out)
	must(t, err)
	if s := wb.Sheet("S2"); s == nil || s.Get(1, 2).Num != 2 {
		t.Error("no copy")
	}
}
