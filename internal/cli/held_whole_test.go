package cli

import (
	"testing"

	"github.com/xuri/excelize/v2"

	"github.com/eemax/sheets/internal/xlsx"
)

// A command that makes a sheet or takes one's name goes to the whole file at once: its
// work would be done twice else. Each that addsSheet knows does need it, and the others try.
func TestWholeAtOnce(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	for cell, v := range map[string]any{"A1": "Item", "B1": "Units", "A2": "Pen", "B2": 3, "A3": "Ink", "B3": 5} {
		if err := f.SetCellValue("Sheet1", cell, v); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.SetSheetName("Sheet1", "Data"); err != nil {
		t.Fatal(err)
	}
	buf, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	data := buf.Bytes()
	const sql = "SELECT Item, SUM(Units) AS Units FROM Data GROUP BY 1"
	for _, c := range []struct {
		args []string
		want bool
	}{
		{[]string{"sheet", "add", "New"}, true},
		{[]string{"sheet", "copy", "Data", "Two"}, true},
		{[]string{"sheet", "rename", "Data", "Goods"}, true},
		{[]string{"query", sql, "--into", "Sums"}, true},
		{[]string{"query", sql, "--into=Sums!B2"}, true},
		{[]string{"query", sql, "--into", "Data!E1"}, false},
		{[]string{"query", sql, "--into", "data!E1"}, false},
		{[]string{"query", sql}, false},
		{[]string{"set", "Data!B2", "4"}, false},
	} {
		st := xlsx.NewState(data)
		if _, err := st.Cells(); err != nil {
			t.Fatal(err)
		}
		steps := []HeldStep{{Args: c.args}}
		if got := addsSheet(st, steps); got != c.want {
			t.Errorf("%v: %v, not %v", c.args, got, c.want)
		}
		_, by, err := runOn("a.xlsx", st, steps, nil, runKind{thin: true})
		switch why := by.Why(); {
		case c.want && why == "":
			t.Errorf("%v goes without the rows of the file", c.args)
		case err != nil && why == "":
			t.Errorf("%v: %v", c.args, err)
		}
	}
}
