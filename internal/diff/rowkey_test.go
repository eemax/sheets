package diff

import "testing"

func TestDeletedRowKey(t *testing.T) {
	// The heading row changed too, so the common suffix decides
	// which record remained. The formula patterns cannot tell us.
	for _, rows := range [][][]any{
		{{1e-8, "=A2*1E15"}, {1.0000001e-8, "=A3*1E15"}},
		{{"x\x001:y", "z"}, {"x", "y\x001:z"}},
		{{"x\x00ty", "z"}, {"x", "y\x00tz"}},
	} {
		a := book("T", [][]any{{"X", "Y", "=A3"}, rows[0], rows[1]})
		b := book("T", [][]any{{"X", "Y", "=#REF!"}, rows[0]})
		for _, opts := range []Options{{}, {Moves: true, LostRefs: true}} {
			got := Workbooks(a, b, opts).Sheets[0]
			if len(got.RowsRemoved) != 1 || got.RowsRemoved[0].From != 3 || len(got.Cells) != 1 || got.Cells[0].Cell != "C1" {
				t.Errorf("%v: %+v", rows, got)
			}
		}
	}
}

func TestPairingStillReportsSpelling(t *testing.T) {
	a := book("T", [][]any{{"Key"}, {"straße"}})
	b := book("T", [][]any{{"Key"}, {"STRASSE"}})
	got := Workbooks(a, b, Options{}).Sheets[0]
	if len(got.Cells) != 1 || got.Cells[0].Cell != "A2" {
		t.Errorf("change of spelling: %+v", got)
	}
}
