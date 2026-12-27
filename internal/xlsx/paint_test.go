package xlsx

import (
	"fmt"
	"os"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/testwork"
)

func paintingOf(t *testing.T, file string, r grid.Range) *Painting {
	t.Helper()
	data, err := os.ReadFile("testdata/" + file)
	must(t, err)
	wb, err := ReadBytes(data)
	must(t, err)
	rules, err := SheetRules(data, "Rules")
	must(t, err)
	return Paint(wb, rules, "Rules", r)
}

// shown is a column's fills from top to bottom: "." for none, "?" for unknown.
func fillsOf(p *Painting, col, r1, r2 int) string {
	var out []string
	for r := r1; r <= r2; r++ {
		c := p.At(r, col)
		x := c.Look.Fill
		if len(c.Unknown) > 0 {
			x = "?"
		} else if x == "" {
			x = "."
		}
		out = append(out, map[string]string{"FF0000": "R", "0000FF": "B", "00FF00": "G"}[x])
		if out[len(out)-1] == "" {
			out[len(out)-1] = x
		}
	}
	return strings.Join(out, " ")
}

func TestPaintKinds(t *testing.T) {
	p := paintingOf(t, "paint_xlsxwriter.xlsx", rng("A1:N20"))
	for col, want := range map[string]string{
		"A": ". . . . . . . R R R",
		"B": ". . . . . R . . . .", // a fifth of eight numbers is one
		"C": ". . . . . R R R R R",
		"D": "R . R . . ? . ? ? .",
		"E": ". . R R R R . . . .",
		"F": "R . R . . . . R . .",
		"G": "FFFFFF BFBFBF 808080 404040 000000 000000 . . FFFFFF FFFFFF",
		"J": "G G G B B R R R R R",
		"K": ". R . R R . . . . .",
		"L": "R ? . . R . . . . .", // whether an empty cell is under 3
		"M": ". . . . . . . . . .",
		"N": "? ? ? ? ? ? ? ? ? ?",
	} {
		c, _ := grid.ColIndex(col)
		if got := fillsOf(p, c, 2, 11); got != want {
			t.Errorf("%s: %s\nwant %s", col, got, want)
		}
	}
	var icons, bars, order []string
	for r := 2; r <= 11; r++ {
		icons = append(icons, fmt.Sprint(p.At(r, 8).Icon.N))
		if b := p.At(r, 9).Bar; b != nil {
			bars = append(bars, fmt.Sprintf("%.2f-%.2f %s", b.From, b.To, b.Color))
		}
		c := p.At(r, 10)
		order = append(order, fmt.Sprint(c.Look.Bold != nil, c.Look.Italic != nil))
	}
	if got, want := strings.Join(icons, ""), "0001111222"; got != want {
		t.Errorf("icons %s, want %s", got, want)
	}
	if got, want := strings.Join(bars, ", "), "0.00-0.25 FF0000, 0.25-0.25 63BE7B, 0.25-0.50 63BE7B, 0.25-1.00 63BE7B, 0.25-0.38 63BE7B, 0.25-0.75 63BE7B, 0.25-0.62 63BE7B, 0.25-0.88 63BE7B"; got != want {
		t.Errorf("bars %s\nwant %s", got, want)
	}
	// Three rules: the look of the last where the first does not stop it.
	if got, want := strings.Join(order, ","), "false true,false true,false true,true true,true true,false false,false false,false false,false false,false false"; got != want {
		t.Errorf("bold and italic: %s\nwant %s", got, want)
	}
}

func TestPaintOpenpyxl(t *testing.T) {
	p := paintingOf(t, "paint_openpyxl.xlsx", rng("A1:F20"))
	alt := func(a, b string, n int) string { return strings.TrimSpace(strings.Repeat(a+" "+b+" ", n)) }
	for col, want := range map[string]string{
		"A": alt(".", "DCE6F1", 10),
		"B": ". . . . FFFF99 FFFF99 FFFF99 FFFF99 FFFF99 FFFF99", // formulas without results: worked out
		"C": alt("?", "?", 10),
		"D": ". . . G . . G . . . . . G . . G . . G .",
		"E": ". . 123456 . . 123456",
		"F": "? ? ? ?", // openpyxl's solid fill has its colour in the wrong place
	} {
		c, _ := grid.ColIndex(col)
		if got := fillsOf(p, c, 1, len(strings.Fields(want))); got != want {
			t.Errorf("%s: %s\nwant %s", col, got, want)
		}
	}
}

func TestPaintStripes(t *testing.T) {
	for f, want := range map[string]string{
		"MOD(ROW()-2,2)=1":           "1010",
		"MOD(ROW(),2)=0":             "0101",
		"= mod( row( ) , 2 ) = 1":    "1010",
		"(MOD((ROW()-1),2)=0)":       "1010",
		"MOD(ROW()-ROW($A$2),3)=0":   "0100",
		"MOD(ROW(A1),2)":             "1010",
		"0<>MOD(ROW()+1,2)":          "0101",
		"ISODD(ROW()-1)":             "0101",
		"MOD(COLUMN()+ROW(),2)=0":    "1010",
		"(MOD(ROW(),4))>=2":          "0110",
		"MOD(ROW(),2)=$A$1":          "",
		"MOD($A1,2)=0":               "",
		"MOD(ROW(),2)=0+COUNTA(A:A)": "",
		"MOD(ROW(),0)=0":             "",
		"AND(MOD(ROW(),2)=0,A1>1)":   "",
	} {
		got := ""
		if l := lineTestOf(f, 1, 1); l != nil {
			for r := 1; r <= 4; r++ {
				got += map[bool]string{true: "1", false: "0"}[l.holds(r, 1)]
			}
		}
		if got != want {
			t.Errorf("%s: %q, want %q", f, got, want)
		}
	}
	// Whole columns cost what a few rows do.
	s := grid.NewSheet("S")
	s.Set(1, 1, grid.Cell{Kind: grid.Number, Num: 1})
	rules := []Rule{{Type: "expression", Formulas: []string{"MOD(ROW()-5,2)=1"}, Look: RuleLook{Fill: "F2F2F2"}, cells: []grid.Range{rng("A5:Z1048576")}}}
	start := testwork.CPU()
	n := 0
	for range 100 {
		p := Paint(&grid.Workbook{Sheets: []*grid.Sheet{s}}, rules, "S", rng("A:D"))
		n = p.tally(rng("A:D"), func(*Rule) bool { return true }, func(c *CellPaint) string { return c.Look.Fill })["F2F2F2"].n
	}
	if n != 4*524286 || testwork.CPU()-start > time.Second*raceSlow {
		t.Errorf("%d cells, a hundred times in %v", n, testwork.CPU()-start)
	}
}
