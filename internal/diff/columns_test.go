package diff

import (
	"reflect"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func cols(before, after [][]any) SheetPair {
	return Align(book("S", before), book("S", after), Options{Moves: true, ColumnShifts: true}).Sheets[0]
}

// Columns are known by their headings, and by what they hold where those are
// others, whatever order the rows are in.
func TestColumnsKnown(t *testing.T) {
	before := [][]any{
		{"Name", "Units", "Cost", "Code"},
		{"a", 1, 20, "p"}, {"b", 2, 40, "q"}, {"c", 3, 60, "r"}, {"d", 4, 80, "s"}, {"e", 5, 90, "t"},
	}
	for _, c := range []struct {
		name  string
		after [][]any
		want  []Pair
		moved []ColsMoved
	}{
		{"one added and the rows turned about", [][]any{
			{"Name", "New", "Units", "Cost", "Code"},
			{"e", 7, 5, 90, "t"}, {"d", 7, 4, 80, "s"}, {"c", 8, 3, 60, "r"}, {"b", 9, 2, 41, "q"}, {"a", 9, 1, 20, "p"},
		}, []Pair{{1, 1}, {0, 2}, {2, 3}, {3, 4}, {4, 5}}, nil},
		{"one renamed, one gone, turned about", [][]any{
			{"Name", "Price", "Code"},
			{"e", 90, "t"}, {"d", 80, "s"}, {"c", 60, "r"}, {"b", 41, "q"}, {"a", 20, "p"},
		}, []Pair{{1, 1}, {2, 0}, {3, 2}, {4, 3}}, nil},
		{"one moved", [][]any{
			{"Name", "Code", "Units", "Cost"},
			{"a", "p", 1, 20}, {"b", "q", 2, 40}, {"c", "r", 3, 60}, {"d", "s", 4, 80}, {"e", "t", 5, 90},
		}, []Pair{{1, 1}, {2, 3}, {3, 4}, {4, 2}}, []ColsMoved{{From: 4, To: 2, Cols: 1}}},
		{"one gone and another at the end, as many as before", [][]any{
			{"Name", "Cost", "Code", "Late"},
			{"a", 20, "p", "x"}, {"b", 40, "q", "y"}, {"c", 60, "r", "x"}, {"d", 80, "s", "y"}, {"e", 90, "t", "x"},
		}, []Pair{{1, 1}, {2, 0}, {3, 2}, {4, 3}, {0, 4}}, nil},
		{"two headings in each other's place", [][]any{
			{"Name", "Cost", "Units", "Code"},
			{"a", 1, 20, "p"}, {"b", 2, 40, "q"}, {"c", 3, 60, "r"}, {"d", 4, 80, "s"}, {"e", 5, 90, "t"},
		}, []Pair{{1, 1}, {2, 2}, {3, 3}, {4, 4}}, nil},
	} {
		p := cols(before, c.after)
		if !reflect.DeepEqual(p.Cols, c.want) || !reflect.DeepEqual(p.ColsMoved, c.moved) {
			t.Errorf("%s: columns %v, moved %v; want %v, %v", c.name, p.Cols, p.ColsMoved, c.want, c.moved)
		}
		if g := NotCompared(p); g != nil {
			t.Errorf("%s: not compared: %+v", c.name, g)
		}
	}
}

// Cells beside a table, with nothing over or under them, are the same ones where a column put
// in the table took them along, though each changed.
func TestLoneCellsGoAlong(t *testing.T) {
	before := [][]any{{"Name", "Units", nil, 100000000, "open"}, {"a", 1}, {"b", 2}, {"c", 3}}
	after := [][]any{{"Name", "New", "Units", nil, 100000000.05, "shut"}, {"c", 7, 3}, {"b", 7, 2}, {"a", 7, 1}}
	r := Workbooks(book("S", before), book("S", after), Options{Moves: true, ColumnShifts: true})
	var got []string
	for _, c := range r.Sheets[0].Cells {
		got = append(got, c.Cell+" "+c.Old+" "+c.New)
	}
	if want := []string{"E1 100000000 100000000.05", `F1 "open" "shut"`}; !reflect.DeepEqual(got, want) {
		t.Errorf("%q, want %q", got, want)
	}
}

// Rows that changed are known by their keys wherever a sort took them; with
// nothing alike, the sheet is said not to be compared.
func TestRowsKnownByKeys(t *testing.T) {
	before := [][]any{{"Name", "Units", "Cost"}, {"a", 1, 20}, {"b", 2, 40}, {"c", 3, 60}, {"d", 4, 80}}
	after := [][]any{{"Name", "Units", "Cost"}, {"d", 40, 81}, {"c", 3, 60}, {"b", 7, 41}, {"a", 1, 20}}
	p := cols(before, after)
	for old, now := range map[int]int{2: 5, 3: 4, 4: 3, 5: 2} {
		if got := pairOf(p.Rows, old); got != now {
			t.Errorf("row %d is %d now, want %d", old, got, now)
		}
	}
	p = cols(before, [][]any{{"Ship", "Tons"}, {"x", 900}, {"y", 800}, {"z", 700}})
	if g := NotCompared(p); len(g) != 1 || g[0].Old != "A1:C5" || g[0].New != "A1:B4" {
		t.Errorf("nothing alike: %+v", g)
	}
}

// A number typed in is another when a bit of it is; a result that differs as
// rounding leaves it is no change, and is told.
func TestRoundingIsNoInput(t *testing.T) {
	x, y := 0.1, 0.2
	sum := x + y
	res := func(v, w float64, col int) Result {
		mk := func(v float64) *grid.Workbook {
			wb := book("S", [][]any{{1, "=A1*1"}})
			c := *wb.Sheets[0].At(1, col)
			c.Kind, c.Num, c.Pending = grid.Number, v, false
			wb.Sheets[0].Set(1, col, c)
			return wb
		}
		return Workbooks(mk(v), mk(w), Options{})
	}
	const typed, result = 1, 2
	if r := res(sum, 0.3, typed); r.Same || len(r.Sheets[0].Cells) != 1 || r.Sheets[0].Cells[0].Old != "0.30000000000000004" || r.Sheets[0].Cells[0].New != "0.3" {
		t.Errorf("typed: %+v", r)
	}
	if r := res(sum, 0.3, result); !r.Same || len(r.Rounded) != 1 || r.Rounded[0].First != "B1" || r.Rounded[0].Old != "0.30000000000000004" {
		t.Errorf("a result: %+v", r)
	}
	if r := res(100000000, 100000000.05, result); r.Same || len(r.Rounded) != 0 {
		t.Errorf("a result that moved: %+v", r)
	}
}
