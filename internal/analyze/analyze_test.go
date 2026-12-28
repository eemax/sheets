package analyze

import (
	"fmt"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func sheet(rows ...[]any) (*grid.Workbook, *grid.Sheet) {
	s := grid.NewSheet("S")
	for r, row := range rows {
		for c, v := range row {
			var cell grid.Cell
			switch x := v.(type) {
			case nil:
				continue
			case string:
				if len(x) > 1 && x[0] == '=' {
					cell = grid.Cell{Formula: x[1:], Kind: grid.Number}
				} else {
					cell = grid.Cell{Kind: grid.Text, Text: x}
				}
			case int:
				cell = grid.Cell{Kind: grid.Number, Num: float64(x)}
			case float64:
				cell = grid.Cell{Kind: grid.Number, Num: x}
			}
			s.Set(r+1, c+1, cell)
		}
	}
	return &grid.Workbook{Sheets: []*grid.Sheet{s}, Formats: []grid.Format{{}}}, s
}

func TestRegions(t *testing.T) {
	wb, s := sheet(
		[]any{"Report"},
		nil,
		[]any{"Name", "Qty", "Price"},
		[]any{"a", 1, 2.5},
		[]any{"b", 3, 4.5},
		[]any{"Total", "=SUM(B4:B5)", nil},
		nil,
		[]any{"note"},
		nil,
		[]any{nil, nil, nil, nil, "x", "y"},
		[]any{nil, nil, nil, nil, "z", "w"},
	)
	regs := Regions(wb, s)
	if len(regs) != 4 {
		t.Fatalf("got %d regions: %+v", len(regs), regs)
	}
	if !regs[0].IsTitle {
		t.Errorf("A1 should caption the table: %+v", regs[0])
	}
	tb := regs[1]
	if !tb.IsTable() || tb.HeaderRow != 3 || tb.TotalRow != 6 || tb.Body.String() != "A4:C5" {
		t.Errorf("table = %+v", tb)
	}
	if regs[2].IsTitle || regs[2].Range.String() != "A8" {
		t.Errorf("note = %+v", regs[2])
	}
	if regs[3].IsTable() || regs[3].Range.String() != "E10:F11" {
		t.Errorf("text block = %+v", regs[3])
	}

	cols := Profile(wb, s, tb)
	if cols[0].Type != "text" || cols[1].Type != "integer" || cols[2].Type != "decimal" {
		t.Errorf("types = %s %s %s", cols[0].Type, cols[1].Type, cols[2].Type)
	}
	if cols[1].Sum != 4 || cols[2].Min != 2.5 || cols[2].Max != 4.5 {
		t.Errorf("stats = %+v %+v", cols[1], cols[2])
	}
}

func TestTitleRowsInsideRegion(t *testing.T) {
	wb, s := sheet(
		[]any{"Q3"},
		[]any{"Region", "Units"},
		[]any{"North", 5},
		[]any{"South", 7},
	)
	r := Regions(wb, s)[0]
	if r.TitleRows != 1 || r.HeaderRow != 2 || r.Body.String() != "A3:B4" || r.TotalRow != 0 {
		t.Errorf("region = %+v", r)
	}
}

func TestFormulaGroups(t *testing.T) {
	wb, s := sheet(
		[]any{"A", "B", "C"},
		[]any{1, 2, "=A2+B2"},
		[]any{3, 4, "=A3+B3"},
		[]any{5, 6, "=A4*B4"},
	)
	cols := Profile(wb, s, Regions(wb, s)[0])
	g := cols[2].Formulas
	if len(g) != 2 || g[0].Pattern != "A{r}+B{r}" || g[0].Range.String() != "C2:C3" || g[1].Range.String() != "C4" {
		t.Errorf("groups = %+v", g)
	}
}

func TestHeaderShapes(t *testing.T) {
	tests := []struct {
		name   string
		rows   [][]any
		header int
		title  int
	}{
		{"years as labels", [][]any{{"Region", 2024, 2025}, {"North", 5, 6}, {"South", 7, 8}}, 1, 0},
		{"duplicate labels", [][]any{{"Name", "Amount", "Amount"}, {"a", 1, 2}, {"b", 3, 4}}, 1, 0},
		{"crosstab corner", [][]any{{nil, "Total"}, {"North", 5}, {"South", 7}}, 1, 0},
		{"numbers are data", [][]any{{2024, 5}, {2025, 6}}, 0, 0},
		{"title over table", [][]any{{"Q3"}, {"Region", "Units"}, {"North", 5}}, 2, 1},
		{"all-text, distinct", [][]any{{"Name", "City"}, {"Ada", "London"}, {"Bob", "Paris"}}, 1, 0},
		{"all-text, too short", [][]any{{"x", "y"}, {"z", "w"}}, 0, 0},
	}
	for _, tt := range tests {
		wb, s := sheet(tt.rows...)
		r := Regions(wb, s)[0]
		if r.HeaderRow != tt.header || r.TitleRows != tt.title {
			t.Errorf("%s: header %d title %d, want %d %d", tt.name, r.HeaderRow, r.TitleRows, tt.header, tt.title)
		}
	}
}

func TestGroupHeader(t *testing.T) {
	wb, s := sheet(
		[]any{"Region", "Q1", nil, "Q2", nil},
		[]any{nil, "Units", "Revenue", "Units", "Revenue"},
		[]any{"North", 5, 100, 6, 120},
		[]any{"South", 7, 140, 8, 160},
	)
	r := Regions(wb, s)[0]
	if r.GroupRow != 1 || r.HeaderRow != 2 || r.Body.String() != "A3:E4" {
		t.Fatalf("region = %+v", r)
	}
	var labels []string
	for col := 1; col <= 5; col++ {
		labels = append(labels, ColumnLabel(wb, s, r, col))
	}
	if got := strings.Join(labels, ","); got != "Region,Q1 / Units,Q1 / Revenue,Q2 / Units,Q2 / Revenue" {
		t.Errorf("labels = %s", got)
	}

	// With merges, a group covers exactly its merged range.
	s.Merges = []grid.Range{{R1: 1, C1: 2, R2: 1, C2: 3}, {R1: 1, C1: 1, R2: 2, C2: 1}}
	s.Set(1, 4, grid.Cell{}) // drop Q2: its columns now have no group
	r = Regions(wb, s)[0]
	if got := ColumnLabel(wb, s, r, 3); got != "Q1 / Revenue" {
		t.Errorf("merged = %s", got)
	}
	if got := ColumnLabel(wb, s, r, 5); got != "Revenue" {
		t.Errorf("outside merges = %s", got)
	}
}

func TestNotGroupHeader(t *testing.T) {
	// A plain header over text data is not a group row over a header.
	wb, s := sheet(
		[]any{"Name", "City", "Score"},
		[]any{"Ada", "London", 9},
		[]any{"Bob", "Paris", 4},
	)
	if r := Regions(wb, s)[0]; r.GroupRow != 0 || r.HeaderRow != 1 {
		t.Errorf("region = %+v", r)
	}
	// Repeated group labels on every column are still a group row.
	wb, s = sheet(
		[]any{"Region", "Q1", "Q1", "Q2", "Q2"},
		[]any{"Region", "Units", "Revenue", "Units", "Revenue"},
		[]any{"North", 5, 100, 6, 120},
	)
	r := Regions(wb, s)[0]
	if r.GroupRow != 1 || r.HeaderRow != 2 {
		t.Errorf("repeated groups: %+v", r)
	}
	if got := ColumnLabel(wb, s, r, 1); got != "Region" {
		t.Errorf("same label in both rows = %s", got)
	}
}

// An Excel table says which row is its totals row, whatever it holds.
func TestExcelTotalsRow(t *testing.T) {
	wb, s := sheet(
		[]any{"Name", "Qty"},
		[]any{"a", 1},
		[]any{"b", 3},
		[]any{"Mean", 2},
	)
	if reg := Regions(wb, s)[0]; reg.TotalRow != 0 {
		t.Fatalf("a plain block's last row is data: %+v", reg)
	}
	s.Tables = []grid.NamedTable{{Name: "T", Range: grid.Range{R1: 1, C1: 1, R2: 4, C2: 2}, Totals: 1}}
	if reg := Regions(wb, s)[0]; reg.TotalRow != 4 || reg.Body.String() != "A2:B3" {
		t.Errorf("table = %+v", reg)
	}
}

// An Excel table is a block of its own: a label beside it does not join it.
func TestExcelTableBlock(t *testing.T) {
	wb, s := sheet(
		[]any{"Region", "Q1", "Trend"},
		[]any{"North", 10},
		[]any{"South", 20},
	)
	s.Tables = []grid.NamedTable{{Name: "Sales", Range: grid.Range{R1: 1, C1: 1, R2: 3, C2: 2}, Columns: []string{"Region", "Q1"}}}
	var got []string
	for _, r := range Regions(wb, s) {
		got = append(got, r.Range.String())
	}
	if strings.Join(got, " ") != "A1:B3 C1" {
		t.Errorf("regions = %v", got)
	}
}

// A report in sections: heading rows are not data, and the blocks below
// the header carry its table on, a grand total last.
func TestSections(t *testing.T) {
	wb, s := sheet(
		[]any{"Product", "Units"},
		[]any{"West"},
		[]any{"  Alpha", 1},
		[]any{"West total", "=SUM(B3:B3)"},
		nil,
		[]any{"East"},
		[]any{"  Alpha", 3},
		[]any{"  Bravo", 4},
		[]any{"East total", "=SUM(B7:B8)"},
		nil,
		[]any{"Grand total", "=B4+B9"},
		nil,
		[]any{"Figures in $000."},
	)
	regs := Regions(wb, s)
	var got []string
	for _, r := range regs {
		got = append(got, fmt.Sprintf("%s h%d c%d body %s total %d %q", r.Range, r.Heading, r.Continues, r.Body, r.TotalRow, HeadingText(s, r)))
	}
	want := []string{
		`A1:B4 h2 c0 body A3:B3 total 4 "West"`,
		`A6:B9 h6 c1 body A7:B8 total 9 "East"`,
		`A11:B11 h0 c1 body A11:B10 total 11 ""`,
		`A13 h0 c0 body A13 total 0 ""`,
	}
	if strings.Join(got, "\n") != strings.Join(want, "\n") {
		t.Errorf("regions:\n%s\nwant:\n%s", strings.Join(got, "\n"), strings.Join(want, "\n"))
	}
	first := regs[0].Extent(nil)
	if b, n := first.Below(s); first.String() != "A1:B4" || b.String() != "A6:B13" || n != 6 {
		t.Errorf("first %s, below %s (%d rows)", first, b, n)
	}
	whole := regs[0].Extent(regs[1:])
	if b, n := whole.Below(s); whole.String() != "A1:B11" || len(whole.Sections) != 2 || b.String() != "A13:B13" || n != 1 {
		t.Errorf("whole %s with %d more sections, below %s (%d rows)", whole, len(whole.Sections), b, n)
	}
}

// A note below a table is not a section of it.
func TestNoteBelowTable(t *testing.T) {
	wb, s := sheet(
		[]any{"Product", "Units", "Sales", "Margin"},
		[]any{"Alpha", 1, 10, 0.1},
		[]any{"Bravo", 2, 20, 0.2},
		nil,
		[]any{"Source:", "CRM"},
	)
	regs := Regions(wb, s)
	if len(regs) != 2 || regs[1].Continues != 0 || regs[1].Range.String() != "A5:B5" {
		t.Errorf("regions = %+v", regs)
	}
}

// A total is known by its figures: a customer named Total Energies is none.
func TestTotalByItsFigures(t *testing.T) {
	for _, c := range []struct {
		last  []any
		total bool
	}{
		{[]any{"Total Energies", 7, "=B5*2"}, false},
		{[]any{"Sum Ltd", 7, 14}, false},
		{[]any{"Total war", nil, 14}, false},
		{[]any{"Total Energies", 7, "=B5*$B$2"}, false},
		{[]any{"Total Energies", 7, "=VLOOKUP(A5,Rates!A1:B4,2)"}, false},
		{[]any{"Total Energies", 7, "=C4+B5"}, false}, // a balance, as in the row before
		{[]any{"Total", "=SUM(B2:B4)", 14}, true},
		{[]any{"Total sales", "=B2+B3+B4", "=C4"}, true},
		{[]any{"Total 2026", "=SUMIF(A2:A4,\"a\",B2:B4)", nil}, true},
		{[]any{"Total 2026", 10.8, nil}, true},
		{[]any{"Total 2026", 11, nil}, true}, // rounded
		{[]any{"Total 2026", 12, nil}, false},
		{[]any{"Total:", 12, nil}, true}, // typed long ago
		{[]any{"Grand total", nil, nil}, true},
		{[]any{"All", "=SUM(B2:B4)", nil}, true},
		{[]any{"All", 10.8, nil}, false},
	} {
		wb, s := sheet(
			[]any{"Name", "Qty", "Balance"},
			[]any{"a", 1.3, "=B2"},
			[]any{"b", 3.5, "=C2+B3"},
			[]any{"c", 6, "=C3+B4"},
			c.last,
		)
		if reg := Regions(wb, s)[0]; reg.TotalRow > 0 != c.total {
			t.Errorf("%v: total row %d", c.last, reg.TotalRow)
		}
	}
}
