package sheets

import "testing"

// No commands change nothing, and that is no fault.
func TestRunNothing(t *testing.T) {
	w, err := New("none.xlsx")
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
