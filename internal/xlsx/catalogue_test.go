package xlsx

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// An untouched result can be read by a new formula. An edit of its input
// must leave no result, not even the fallback in a reader's IFERROR.
func TestUnsupportedExcelCache(t *testing.T) {
	data := linkedParts(t, map[string]string{
		"A1": "5",
		"B1": `=_xlfn.ENCODEURL("a "&A1)|"a%205"`,
		"C1": `=IFERROR(B1,"fallback")|"a%205"`,
		"D1": `=IFERROR(_xlfn.ENCODEURL("a "&A1),"fallback")|"a%205"`,
		"E1": `=_xlfn.MAP(A1,_xleta.ENCODEURL)|"5"`,
		"B2": `=_xlfn.TRANSLATE("hello","en","fr")|"bonjour"`,
	}, "")
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, setIn("S", "F1", `=B1&":"&E1`))
		wantResults(t, resultsOf(t, out), `B1="a%205" C1="a%205" D1="a%205" E1="5" F1="a%205:5" B2="bonjour"`)
		out = editedBy(t, out, setIn("S", "A1", "6"))
		wantResults(t, resultsOf(t, out), `B1=? C1=? D1=? E1=? F1=? B2="bonjour"`)
		wb, err := ReadBytes(out)
		must(t, err)
		sh := wb.Sheet("S")
		for col := 2; col <= 6; col++ {
			if cell := sh.Get(1, col); cell.Kind != grid.Empty || !wb.Value(sh, 1, col).Pending {
				t.Errorf("%s: stored %+v, reads as %+v", grid.CellName(1, col), cell, wb.Value(sh, 1, col))
			}
		}
		res := checkData(t, "calls.xlsx", out)
		if len(res.Unknown) != 5 || res.Data != nil {
			t.Errorf("check: unknown %+v, changes %+v", res.Unknown, res.Changes)
		}
		for _, u := range res.Unknown {
			if !strings.Contains(u.Why, "ENCODEURL is not supported") {
				t.Errorf("reason: %q", u.Why)
			}
		}
	})
}

func TestUnsupportedExcelFix(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "1", "B1": `=IFERROR(ENCODEURL(A1),"fallback")`, "C1": "=NETWORKDAYS.INTL(45292,45322,1)|23"}, "")
	bothEditors(t, func(t *testing.T) {
		res := checkData(t, "calls.xlsx", data)
		if res.Unprefixed != 1 || res.Data == nil || !strings.Contains(partOf(t, res.Data, dataPart), "IFERROR(_xlfn.ENCODEURL(") {
			t.Fatalf("prefixes: %d missing, changes %+v", res.Unprefixed, res.Changes)
		}
		wantResults(t, resultsOf(t, res.Data), "B1=? C1=23")
		fixedTwice(t, data, res)
	})
}

func TestUnsupportedExcelEntry(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "5"}, "")
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, func(e fixEditor) error {
			for i, f := range []string{`=IFERROR(encodeurl(A1),"fallback")`, `=STOCKHISTORY("MSFT",45000)`, "=ISO.CEILING(4.3)", "=THAIDIGIT(A1)"} {
				if err := e.Set("S", 1, i+2, input.Parse(f, false)); err != nil {
					return err
				}
			}
			return nil
		})
		wantResults(t, resultsOf(t, out), "B1=? C1=? D1=5 E1=?")
		xml := partOf(t, out, dataPart)
		for _, want := range []string{"IFERROR(_xlfn.ENCODEURL(A1)", `t="array"`, "_xlfn.STOCKHISTORY(", ">ISO.CEILING(", ">THAIDIGIT("} {
			if !strings.Contains(xml, want) {
				t.Errorf("did not store %q: %s", want, xml)
			}
		}
	})
}
