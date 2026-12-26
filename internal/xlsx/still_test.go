package xlsx

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// Thirty cells here and there made bold are thirty commands: each leaves its own version, and
// takes over from the one before what a look cannot have changed. What the version looks like
// is not worked out till somebody asks. A value that changes a formula's result ends that.
func TestLooksOfABatchAreHandedOn(t *testing.T) {
	f := excelize.NewFile()
	for row := 1; row <= 9; row++ {
		if err := f.SetSheetRow("Sheet1", grid.CellName(row, 1), &[]any{row, row * 2, "x"}); err != nil {
			t.Fatal(err)
		}
	}
	data, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	const at = "/held/still.xlsx"
	b := Hold(at, NewState(data.Bytes()))
	defer b.End()
	by := b.Thinly(nil)
	b.AsBatch()
	bold := true
	act := func(do func(a *Auto) error) *State {
		t.Helper()
		a, err := OpenState(at, b.State())
		if err != nil {
			t.Fatal(err)
		}
		defer a.Close()
		if err := do(a); err != nil {
			t.Fatal(err)
		}
		if err := a.Save(false); err != nil {
			t.Fatal(err)
		}
		if by.Kept() != "" || by.Why() != "" {
			t.Fatalf("the run took the full way: %s%s", by.Kept(), by.Why())
		}
		return b.State()
	}
	style := func(row int) func(a *Auto) error {
		return func(a *Auto) error {
			_, err := a.Style("Sheet1", grid.Range{R1: row, C1: 2, R2: row, C2: 2}, &Look{Bold: &bold})
			return err
		}
	}
	set := func(a *Auto) error { return a.Set("Sheet1", 4, 1, input.Parse("7", false)) }
	first := act(style(2))
	second := act(style(5))
	for i, st := range []*State{first, second} {
		l := st.lays["Sheet1"]
		if !st.still {
			t.Errorf("version %d: a look is said to have changed a formula or value", i)
		}
		if l == nil || l.unseen == nil || l.unseen.made != nil {
			t.Errorf("version %d: what it looks like was worked out, and nobody asked", i)
		}
	}
	if l := first.lays["Sheet1"].looks; len(l.rows[4].cells) < 2 || l.rows[4].cells[1] != 0 {
		t.Errorf("the version before was changed with the one after it: %+v", l.rows[4])
	}
	if s := second.lays["Sheet1"].sighted(); s == nil || s.err != nil {
		t.Errorf("what it looks like cannot be told when asked: %+v", s)
	}
	if st := act(set); st.still {
		t.Error("a value typed is said to have changed none")
	}
}
