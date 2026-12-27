package xlsx

import (
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// With no calculation time at all, only a result the edit could change
// may go. Check the file, not a value computed on first reading it.
func TestLineResultsWithoutTime(t *testing.T) {
	data := linkedParts(t, map[string]string{
		"A1": "2", "A2": "3", "B1": "8", "B2": "6",
		"D2": "=MATCH(A2&B2,A:A&B:B,0)|2", "E2": "=D2+1|3",
		"F2": "=ROW()|2", "G2": "=SUBTOTAL(9,A1:A2)|5",
		"H1": "3", "H2": "1", "I2": "=H2*2|2", "J2": "=COLUMNS(1:1)|16384",
		"K2": "=ROWS(A1:A100)|100",
	}, "")
	const same = "D2=2 E2=3 F2=2 G2=5 I2=2 J2=16384"
	bothEditors(t, func(t *testing.T) {
		for _, tc := range []struct {
			name string
			edit func(bothEditor) error
			want string
		}{
			{"insert column beyond", func(e bothEditor) error { return e.InsertCols("S", 26, 1) }, same + " K2=100"},
			{"delete column beyond", func(e bothEditor) error { return e.DeleteCols("S", 26, 26) }, same + " K2=100"},
			{"insert row below", func(e bothEditor) error { return e.InsertRows("S", 9, 1) }, same + " K2=?"},
			{"delete row below", func(e bothEditor) error { return e.DeleteRows("S", 9, 9) }, same + " K2=?"},
			{"sort beside", func(e bothEditor) error {
				_, err := e.SortRange("S", grid.Range{R1: 1, C1: 8, R2: 2, C2: 8}, []SortKey{{Col: 8}})
				return err
			}, "D2=2 E2=3 F2=2 G2=5 I2=? J2=16384 K2=100"},
			{"sort inputs", func(e bothEditor) error {
				_, err := e.SortRange("S", grid.Range{R1: 1, C1: 1, R2: 2, C2: 2}, []SortKey{{Col: 2}})
				return err
			}, "D2=? E2=? F2=2 G2=? I2=2 J2=16384 K2=100"},
			{"inside inputs", func(e bothEditor) error { return e.InsertRows("S", 2, 1) }, "D3=? E3=? F3=? G3=? I3=2 K3=?"},
			{"delete input", func(e bothEditor) error { return e.DeleteCols("S", 2, 2) }, "C2=? D2=?"},
		} {
			t.Run(tc.name, func(t *testing.T) {
				out := editedBy(t, data, func(e fixEditor) error {
					e.allow(-time.Second)
					return tc.edit(e.(bothEditor))
				})
				wantResults(t, resultsOf(t, out), tc.want)
			})
		}
	})
}

// A plain formula can read the cell in its own row of a range on another
// sheet. Moving either one against the other changes that input; an edit
// past both does not, and must not forget an earlier change.
func TestIntersectionAfterLines(t *testing.T) {
	data := linkedParts(t, map[string]string{
		"D2": "=Rates!A1:A2*2|4000", "E2": "=D2+1|4001",
		"F2": "=SUM(Rates!A1:A2)|3000",
	}, "")
	bothEditors(t, func(t *testing.T) {
		for _, sheet := range []string{"", "S", "Rates"} {
			out := editedBy(t, data, func(e fixEditor) error {
				e.allow(-time.Second)
				if sheet != "" {
					must(t, e.(bothEditor).InsertRows(sheet, 1, 1))
				}
				return e.(bothEditor).InsertRows("Rates", 12, 1)
			})
			wantResults(t, resultsOf(t, out), map[string]string{
				"": "D2=4000 E2=4001 F2=3000", "S": "D3=? E3=? F3=3000", "Rates": "D2=? E2=? F2=3000",
			}[sheet])
		}
	})
}

// The index handed on between edits of a held workbook must make the
// same distinction as a fresh reading. A value edit cannot change ROWS,
// but it can change the formula beside it.
func TestShapeResultHeldWithoutTime(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	must(t, f.SetSheetName("Sheet1", "S"))
	buf, err := f.WriteToBuffer()
	must(t, err)
	data := editedBy(t, buf.Bytes(), func(e fixEditor) error {
		e.allow(time.Hour)
		for i, text := range []string{"2", "=ROWS(A1:A4)", "=B1+1", "=A1+ROWS(A1:A4)"} {
			must(t, e.Set("S", 1, i+1, input.Parse(text, false)))
		}
		return nil
	})
	wantResults(t, resultsOf(t, data), "B1=4 C1=5 D1=6")
	st := NewState(data)
	facts, err := st.factsOf()
	must(t, err)
	if facts.slow != "" {
		t.Fatal(facts.slow)
	}
	after := changedBy(t, st, func(a *Auto) error {
		a.allow(-time.Second)
		return a.Set("S", 1, 1, input.Parse("3", false))
	})
	out, err := after.Data()
	must(t, err)
	wantResults(t, resultsOf(t, out), "B1=4 C1=5 D1=?")
}

// The formula typed here is stored as an array: it reads both columns,
// not the cells at the intersection with its own row or column.
func TestArrayResultMovesWithoutTime(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "4", "B1": "7", "A2": "3", "B2": "9"}, "")
	data = editedBy(t, data, func(e fixEditor) error {
		e.allow(time.Hour)
		return e.Set("S", 2, 4, input.Parse("=MATCH(A2&B2,A:A&B:B,0)", false))
	})
	wantResults(t, resultsOf(t, data), "D2=2")
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, func(e fixEditor) error {
			e.allow(-time.Second)
			return e.(bothEditor).InsertCols("S", 2, 1)
		})
		wantResults(t, resultsOf(t, out), "E2=2")
	})
}
