package analyze_test

import (
	"testing"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/grid"
)

// What is said of a row that is left out is true of it: it sums up the others, or its label
// alone makes it a total, and then its figure is told where it is another.
func TestWhyARowIsLeftOut(t *testing.T) {
	num := func(n float64) grid.Cell { return grid.Cell{Kind: grid.Number, Num: n} }
	of := func(f string, n float64) grid.Cell { return grid.Cell{Kind: grid.Number, Num: n, Formula: f} }
	p := func(c grid.Cell) *grid.Cell { return &c }
	for _, c := range []struct {
		label string
		last  *grid.Cell
		want  string // "" for a row that is a record
	}{
		{"Total", p(num(15)), analyze.SumsUp},
		{"Total", p(num(99)), " is left out for its label, though its 99 is not the sum of the rows above (15)"},
		{"Total", p(of("SUM(B2:B3)", 15)), analyze.SumsUp},
		{"Total", p(of("B2*3", 30)), " is left out for its label, though its 30 is not the sum of the rows above (15)"},
		{"Total", p(of("B2+B3", 15)), analyze.SumsUp},
		{"Total", &grid.Cell{Formula: "NOW()", Pending: true}, " is left out for its label"},
		{"Total", nil, " is left out for its label"},
		{"", p(of("SUM(B2:B3)", 15)), analyze.SumsUp},
		{"Total Energies", p(num(7)), ""},
		// Each row of a summary sums up a sheet of its own: the last is no total.
		{"West", p(of("SUM(West!B2:B9)", 7)), ""},
		{"Total West", p(of("SUM(West!B2:B9)", 7)), ""},
	} {
		wb := &grid.Workbook{Formats: []grid.Format{{}}}
		s := grid.NewSheet("S")
		wb.Sheets = append(wb.Sheets, s)
		text := func(row int, v string) {
			if v != "" {
				s.Set(row, 1, grid.Cell{Kind: grid.Text, Text: v})
			}
		}
		text(1, "Name")
		s.Set(1, 2, grid.Cell{Kind: grid.Text, Text: "Units"})
		text(2, "East")
		s.Set(2, 2, num(10))
		text(3, "North")
		s.Set(3, 2, num(5))
		text(4, c.label)
		if c.last != nil {
			s.Set(4, 2, *c.last)
		}
		got, _ := analyze.LeftOut(wb, s, grid.Range{R1: 2, C1: 1, R2: 3, C2: 2}, analyze.Regions(wb, s))
		want := c.want
		if want != "" {
			want = "row 4" + map[bool]string{true: " (" + c.label + ")"}[c.label != ""] + want
		}
		if got != want {
			t.Errorf("%q: %q, not %q", c.label, got, want)
		}
	}
}

// The totals row of an Excel table is one because the table says so, whatever it holds.
func TestWhyATotalsRowIsLeftOut(t *testing.T) {
	wb := &grid.Workbook{Formats: []grid.Format{{}}}
	s := grid.NewSheet("S")
	wb.Sheets = append(wb.Sheets, s)
	for row, n := range []float64{10, 5, 7.5} {
		s.Set(row+2, 1, grid.Cell{Kind: grid.Number, Num: n})
	}
	s.Tables = append(s.Tables, grid.NamedTable{Name: "T", Range: grid.Range{R1: 1, C1: 1, R2: 4, C2: 1}, Totals: 1})
	if got := analyze.WhyLeftOut(wb, s, 4, []grid.Range{{R1: 2, C1: 1, R2: 3, C2: 1}}); got != " is the totals row of its Excel table, and is left out" {
		t.Error(got)
	}
}

// A row that sums up the others in one column may hold a wrong total in the next: it is named.
func TestWhyNamesTheFigureThatIsNoSum(t *testing.T) {
	const but = " sums up the others, but for C4 (9, where the rows above add up to 3), and is left out"
	num := func(n float64) grid.Cell { return grid.Cell{Kind: grid.Number, Num: n} }
	of := func(f string, n float64) grid.Cell { return grid.Cell{Kind: grid.Number, Num: n, Formula: f} }
	text := grid.Cell{Kind: grid.Text, Text: "n/a"}
	for _, c := range []struct {
		name   string
		a, b   grid.Cell // the total row
		c2     grid.Cell // the first of the second column, over a 2
		format uint16
		want   string
	}{
		{"typed", num(15), num(9), num(1), 0, but},
		{"the second adds up", num(99), num(3), num(1), 0, " sums up the others, but for B4 (99, where the rows above add up to 15), and is left out"},
		{"beside a formula", of("SUM(B2:B3)", 15), num(9), num(1), 0, but},
		{"both", num(15), num(3), num(1), 0, analyze.SumsUp},
		{"an average", num(15), num(1.5), num(1), 0, analyze.SumsUp},
		{"a formula of its own", num(15), of("B4/2", 7.5), num(1), 0, analyze.SumsUp},
		{"a text in the column", num(15), num(9), text, 0, analyze.SumsUp},
		{"a rate", num(15), num(9), num(1), 1, analyze.SumsUp},
		{"unknown", num(15), num(9), grid.Cell{Formula: "NOW()", Pending: true}, 0, analyze.SumsUp},
	} {
		wb := &grid.Workbook{Formats: []grid.Format{{}, {Kind: grid.Percent}}}
		s := grid.NewSheet("S")
		wb.Sheets = append(wb.Sheets, s)
		c.b.Fmt = c.format
		for i, row := range [][]grid.Cell{{num(10), c.c2}, {num(5), num(2)}, {c.a, c.b}} {
			s.Set(i+2, 2, row[0])
			s.Set(i+2, 3, row[1])
		}
		if got := analyze.WhyLeftOut(wb, s, 4, []grid.Range{{R1: 2, C1: 1, R2: 3, C2: 3}}); got != c.want {
			t.Errorf("%s: %q, not %q", c.name, got, c.want)
		}
	}
}
