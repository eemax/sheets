package sheets

import (
	"os"
	"testing"
)

// No commands change nothing, and that is no fault.
func TestRunNothing(t *testing.T) {
	data, err := os.ReadFile("internal/xlsx/testdata/greenhouse.xlsx") // a new one has no file to go without the rows of
	if err != nil {
		t.Fatal(err)
	}
	w, err := Open("greenhouse.xlsx", data)
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run()
	if err != nil {
		t.Fatal(err)
	}
	if c.After != w || len(c.Commands) != 0 {
		t.Errorf("no commands left another workbook, or say some were run: %+v", c)
	}
}

// A cell that was emptied and one that never was are the same nothing, in a workbook whose
// days count from 1904 too: a program compares cells with ==.
func TestEmptiedIsNoCell(t *testing.T) {
	data, err := os.ReadFile("internal/xlsx/testdata/greenhouse.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	w, err := Open("greenhouse.xlsx", data)
	if err != nil {
		t.Fatal(err)
	}
	for _, first := range []string{"set 'Growers!C7' Soil", "rows insert 'Growers!5:6'"} { // in the rows, and without them
		cmds, err := Parse(first + "\nset 'Growers!C7' Soil\nclear 'Growers!C7'")
		if err != nil {
			t.Fatal(err)
		}
		c, err := w.Run(cmds...)
		if err != nil {
			t.Fatal(err)
		}
		if got := c.After.Cell(Place{"Growers", 7, 3}); got != (Cell{}) {
			t.Errorf("after %s, a cell emptied is %#v", first, got)
		}
	}
}
