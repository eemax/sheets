package cli

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// The number format must already be present in memory, not just when
// writing the file. A later act may itself reference that formula.
func TestFormulaDatesThin(t *testing.T) {
	const name = "schedule.xlsx"
	base, err := RunHeld(name, nil, []HeldStep{{Args: []string{"set", "Plan!A1", "Start"}}})
	if err != nil {
		t.Fatal(err)
	}
	steps := []HeldStep{
		{Args: []string{"set", "Plan!A2", "=DATE(2031,5,6)"}},
		{Args: []string{"style", "Plan!B2", "bold"}},
		{Args: []string{"set", "Plan!B2", "=A2"}},
	}
	run, by, err := runOn(name, base.After, steps, nil, runKind{thin: true})
	if err != nil || by.Why() != "" {
		t.Fatalf("thin edit: %v (%s)", err, by.Why())
	}
	run.tell()
	wb, err := run.After.Grid()
	if err != nil {
		t.Fatal(err)
	}
	for _, col := range []int{1, 2} {
		c := wb.Sheet("Plan").Get(2, col)
		if c.Formula == "" || c.Kind != grid.Number || wb.FormatOf(&c).Kind != grid.Date {
			t.Errorf("%s: got %+v with %q", grid.CellName(2, col), c, wb.FormatOf(&c).Code)
		}
	}
	if err := run.After.AsWritten(); err != nil {
		t.Fatal(err)
	}
}
