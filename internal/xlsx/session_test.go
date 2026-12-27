package xlsx

import (
	"errors"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/testwork"
	"github.com/xuri/excelize/v2"
)

// plainBook is a workbook of one sheet: a header row and three of data.
func plainBook(t *testing.T) *Editor {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	for r, row := range [][]any{{"Item", "Units"}, {"a", 1}, {"b", 2}, {"c", 3}} {
		must(t, f.SetSheetRow("Sheet1", grid.CellName(r+1, 1), &row))
	}
	b, err := f.WriteToBuffer()
	must(t, err)
	e, err := OpenEditorData("book.xlsx", b.Bytes())
	must(t, err)
	return e
}

// An app holds one session open: a table may be made, changed and taken away
// after other edits, and before more, and the file has them all.
func TestTableActsAfterOtherEdits(t *testing.T) {
	e := plainBook(t)
	must(t, e.Set("Sheet1", 2, 2, input.Parse("10", false)))
	_, err := e.AddTable("Sheet1", grid.Range{R1: 1, C1: 1, R2: 4, C2: 2}, TableOptions{Name: "Sales", Total: true})
	must(t, err)
	must(t, e.Set("Sheet1", 3, 2, input.Parse("20", false)))
	_, err = e.Group("Sheet1", false, 2, 3, nil)
	must(t, err)
	_, err = e.ResizeTable("Sales", grid.Range{R1: 1, C1: 1, R2: 5, C2: 3})
	must(t, err)
	must(t, e.Set("Sheet1", 4, 2, input.Parse("30", false)))
	_, err = e.RemoveTable("Sales")
	must(t, err)
	data, err := e.Render()
	must(t, err)
	e, err = OpenEditorData("book.xlsx", data)
	must(t, err)
	s := e.wb.Sheets[0]
	for row, want := range map[int]float64{2: 10, 3: 20, 4: 30, 5: 60} {
		if got := s.Get(row, 2).Num; got != want {
			t.Errorf("B%d is %v, want %v", row, got, want)
		}
	}
	if got := s.Get(5, 2).Formula; got != "SUBTOTAL(109,B2:B4)" && got != "SUBTOTAL(109,Sheet1!$B$2:$B$4)" {
		t.Errorf("the total is =%s", got)
	}
	if len(s.Tables) != 0 || s.Outline.LevelOf(false, 2) != 1 {
		t.Errorf("tables %v, row 2 at level %d", s.Tables, s.Outline.LevelOf(false, 2))
	}
}

// What is refused is refused for a person: the reason names no command, which
// is apart for the command line to add.
func TestCannotDoIsForAPerson(t *testing.T) {
	e := plainBook(t)
	whole := grid.Range{R1: 1, C1: 1, R2: 4, C2: 2}
	_, err := e.AddTable("Sheet1", whole, TableOptions{Name: "Sales"})
	must(t, err)
	_, over := e.AddTable("Sheet1", grid.Range{R1: 3, C1: 1, R2: 6, C2: 2}, TableOptions{})
	_, gone := e.RemoveTable("Other")
	_, apart := e.ResizeTable("Sales", grid.Range{R1: 8, C1: 1, R2: 9, C2: 2})
	_, group := e.Fold("Sheet1", false, 2, 3, true)
	for name, err := range map[string]error{"overlap": over, "no such table": gone, "resize elsewhere": apart, "no group": group} {
		if err == nil {
			t.Errorf("%s: done", name)
			continue
		}
		why := &CannotDo{Why: err.Error()} // one no command helps with
		if errors.As(err, &why) && !strings.Contains(why.Try, "sheets ") {
			t.Errorf("%s: try %q", name, why.Try)
		}
		if why.Why == "" || strings.Contains(why.Why, "sheets ") {
			t.Errorf("%s: why %q", name, why.Why)
		}
	}
}

// Groups of very many lines are made in time in step with them.
func TestGroupManyLines(t *testing.T) {
	e := plainBook(t)
	start := testwork.CPU()
	_, err := e.Group("Sheet1", true, 8, grid.MaxCols, nil)
	must(t, err)
	_, err = e.Fold("Sheet1", true, 8, grid.MaxCols, true)
	must(t, err)
	_, err = e.Group("Sheet1", false, 15, 60_000, nil)
	must(t, err)
	_, err = e.Ungroup("Sheet1", false, 15, 60_000)
	must(t, err)
	if d := testwork.CPU() - start; d > 20*time.Second {
		t.Errorf("took %s", d)
	}
	l, err := e.linesOf("Sheet1", true)
	must(t, err)
	if st := l.get(grid.MaxCols); st.level != 1 || !st.hidden || l.get(7) != (lineState{}) {
		t.Errorf("XFD is %+v, G %+v", st, l.get(7))
	}
}
