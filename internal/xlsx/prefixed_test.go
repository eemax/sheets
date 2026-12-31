package xlsx

import "testing"

// A result for a call outside the catalogue can still serve a new reader.
// Once its input changes, neither it nor its readers can supply a result.
func TestPrefixedCallResults(t *testing.T) {
	data := linkedParts(t, map[string]string{
		"A1": "5",
		"B1": "=_xlfn.BRANDNEW(A1)|12",
		"C1": "=_xll.MYADDIN(A1)|7",
		"D1": "=IFERROR(_xlfn._xlws.NEW.CALL(A1),42)|3",
		"E1": "=IFERROR(B1,42)|12",
		"F1": "=_xlfn.IMPORTCSV(A1)|4",
		"G1": "=_xlfn.IMPORTTEXT(A1)|6",
		"B2": "=_xlfn.BRANDNEW(1)|8",
	}, "")
	bothEditors(t, func(t *testing.T) {
		if res := checkData(t, "calls.xlsx", data); len(res.Unknown) != 0 || res.Data != nil {
			t.Errorf("check before edit: unknown %+v, changes %+v", res.Unknown, res.Changes)
		}
		out := editedBy(t, data, setIn("S", "H1", "=SUM(B1:G1)"))
		wantResults(t, resultsOf(t, out), "B1=12 C1=7 D1=3 E1=12 F1=4 G1=6 H1=44 B2=8")
		out = editedBy(t, out, setIn("S", "A1", "6"))
		wantResults(t, resultsOf(t, out), "B1=? C1=? D1=? E1=? F1=? G1=? H1=? B2=8")
		if res := checkData(t, "calls.xlsx", out); len(res.Unknown) != 7 || res.Data != nil {
			t.Errorf("check: unknown %+v, changes %+v", res.Unknown, res.Changes)
		}
	})
}
