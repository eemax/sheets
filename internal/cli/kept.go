package cli

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// A text that reads as a number and was taken for an id (007, 12E5, a card number) is right
// among other ids. In a column of numbers it goes missing from every sum, so a command that
// put one there says so.

type keptColumn struct {
	numbers, others int
	cells           []string
	like            string // the first of them
	cut             string // a whole number that lost digits, and where
	cutAt           string
	rows            [2]int // written, first and last
}

// keptTexts goes over what a command writes, a column's cells from top to bottom.
type keptTexts map[string]map[int]*keptColumn // by sheet

func (k keptTexts) add(sheet string, row, col int, v input.Value) {
	if v.IsEmpty() {
		return
	}
	if k[sheet] == nil {
		k[sheet] = map[int]*keptColumn{}
	}
	c := k[sheet][col]
	if c == nil {
		c = &keptColumn{rows: [2]int{row, row}}
		k[sheet][col] = c
	}
	c.rows = [2]int{min(c.rows[0], row), max(c.rows[1], row)}
	if v.Kept {
		if len(c.cells) == 0 {
			c.like = v.Text
		}
		c.cells = append(c.cells, grid.CellName(row, col))
		return
	}
	if v.Cut && c.cut == "" {
		c.cut, c.cutAt = v.Typed, grid.CellName(row, col)
	}
	c.count(v.Kind, v.Fmt)
}

func (c *keptColumn) count(kind grid.Kind, f grid.Format) {
	switch {
	case kind == grid.Number && f.Kind != grid.Date && f.Kind != grid.DateTime && f.Kind != grid.Time:
		c.numbers++
	case kind == grid.Text && c.numbers > 0: // above them it is a label
		c.others++
	}
}

// say tells of them, wb being the workbook as it was.
func (k keptTexts) say(wb *grid.Workbook) (out []string) {
	for sheet, cols := range k {
		s := wb.Sheet(sheet)
		for col, c := range cols {
			if c.cut != "" {
				out = append(out, fmt.Sprintf("%s: a number holds 15 to 17 digits, and %s has more: the last are lost. If it is an id, give it as text (a JSON string)", grid.QuoteSheet(sheet)+"!"+c.cutAt, c.cut))
			}
			if len(c.cells) == 0 {
				continue
			}
			for r := 1; s != nil && r <= s.Rows(); r++ {
				if cell := s.At(r, col); cell != nil && !cell.IsEmpty() && (r < c.rows[0] || r > c.rows[1]) && !(cell.Kind == grid.Text && input.KeptText(cell.Text)) {
					c.count(cell.Kind, wb.FormatOf(cell))
				}
			}
			if c.numbers < len(c.cells) || c.numbers < 4*c.others {
				continue
			}
			why := "reads as an id"
			if strings.Contains(c.like, ",") {
				why = "has a comma that could mark decimals or thousands"
			}
			out = append(out, fmt.Sprintf("%s: %s stored as text in a column of numbers, and sums leave it out (%q %s). If it is a number, write it plainly, like 1.5, 12E+5 or 4111111111111111.0",
				grid.QuoteSheet(sheet)+"!"+listCells(c.cells, 5), plural(len(c.cells), "value"), c.like, why))
		}
	}
	slices.Sort(out)
	return out
}

// keptIn is say for a workbook just read from a CSV file.
func keptIn(wb *grid.Workbook) []string {
	k := keptTexts{}
	for _, s := range wb.Sheets {
		s.Each(s.Used(), func(r, col int, c *grid.Cell) {
			k.add(s.Name, r, col, input.Value{Kind: c.Kind, Text: c.Text, Fmt: wb.FormatOf(c), Kept: c.Kind == grid.Text && input.KeptText(c.Text)})
		})
	}
	return k.say(&grid.Workbook{})
}

// formulaTexts says what became of the formulas in a CSV file that is made a workbook: they are
// text, and one nobody quoted is in as many cells as it has commas, as in Excel.
func formulaTexts(wb *grid.Workbook, from, to string) []string {
	var whole, split []string
	for _, s := range wb.Sheets {
		s.Each(s.Used(), func(r, col int, c *grid.Cell) {
			if c.Kind != grid.Text || len(c.Text) < 2 || c.Text[0] != '=' {
				return
			}
			if formula.Check(c.Text[1:]) == nil {
				whole = append(whole, grid.CellName(r, col))
				return
			}
			text := c.Text
			for k := col + 1; k <= col+255; k++ {
				next := s.At(r, k)
				if next == nil || next.IsEmpty() {
					return
				}
				text += "," + grid.Display(next, wb.FormatOf(next), wb.Date1904)
				if formula.Check(text[1:]) == nil {
					split = append(split, grid.CellName(r, col))
					return
				}
			}
		})
	}
	sheet := grid.QuoteSheet(wb.Sheets[0].Name)
	enter := fmt.Sprintf("sheets write %s %s -i %s enters them as formulas", shellQuote(to), shellQuote(sheet+"!A1"), shellQuote(from))
	var out []string
	if len(split) > 0 {
		out = append(out, fmt.Sprintf("%s in %s %s, as Excel splits what is not quoted: %s", plural(len(split), "formula"), from,
			map[bool]string{true: "is split at its commas", false: "are split at their commas"}[len(split) == 1], listCells(split, 8)))
	}
	if len(whole)+len(split) > 0 {
		out = append(out, fmt.Sprintf("a CSV file holds values, so %s stayed text%s; %s", plural(len(whole)+len(split), "formula"),
			map[bool]string{true: " (" + listCells(whole, 8) + ")", false: ""}[len(whole) > 0], enter))
	}
	return out
}
