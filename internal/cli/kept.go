package cli

import (
	"bytes"
	"fmt"
	"slices"
	"strings"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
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
	old             []string // dates before 1900
	early           []string // dates before 1904
	offset          string   // first timestamp with a UTC offset
	rows            [2]int   // written, first and last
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
	if v.Old {
		c.old = append(c.old, grid.CellName(row, col))
	}
	if v.Offset && c.offset == "" {
		c.offset = grid.CellName(row, col)
	}
	if v.Old || v.Before1904() {
		c.early = append(c.early, grid.CellName(row, col))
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
			if c.offset != "" {
				out = append(out, grid.QuoteSheet(sheet)+"!"+c.offset+": timestamps with a UTC offset are stored as text: they sort by spelling, not by instant")
			}
			if c.cut != "" {
				out = append(out, fmt.Sprintf("%s: a number holds 15 to 17 digits, and %s has more: the last are lost. If it is an id, give it as text (a JSON string)", grid.QuoteSheet(sheet)+"!"+c.cutAt, c.cut))
			}
			old, first, none := c.old, "1900", ""
			if wb.Date1904 {
				old, first, none = c.early, "1904", " in this workbook (it counts days from 1904)"
			}
			if len(old) > 0 {
				out = append(out, fmt.Sprintf("%s: %s before %s stored as text, as in Excel, which has no such dates%s: they sort among texts, and no formula takes them for dates",
					grid.QuoteSheet(sheet)+"!"+listCells(old, 5), plural(len(old), "date"), first, none))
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
			k.add(s.Name, r, col, input.Value{Kind: c.Kind, Text: c.Text, Fmt: wb.FormatOf(c), Kept: c.Kind == grid.Text && input.KeptText(c.Text), Old: c.Kind == grid.Text && input.OldDate(c.Text)})
		})
	}
	return k.say(&grid.Workbook{})
}

// formulaTexts says what became of the formulas in a CSV file that is made a workbook: they are
// text, and one nobody quoted is in as many cells as it has commas, as in Excel.
func (a *app) formulaTexts(wb *grid.Workbook, from, to string) []string {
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
	enter := "sheets set enters one as a formula"
	if len(whole)+len(split) > 0 {
		if how, ok := a.writesAs(wb.Sheets[0], from); ok {
			enter = fmt.Sprintf("sheets write %s %s -i %s --clear%s enters them as formulas", shellQuote(to), shellQuote(sheet+"!A1"), shellQuote(from), how)
		}
	}
	var out []string
	if len(split) > 0 {
		out = append(out, fmt.Sprintf("%s in %s %s, as Excel splits what is not quoted: %s", plural(len(split), "formula"), from,
			map[bool]string{true: "is split at the separators in it", false: "are split at the separators in them"}[len(split) == 1], listCells(split, 8)))
	}
	if len(whole)+len(split) > 0 {
		out = append(out, fmt.Sprintf("a CSV file holds values, so %s stayed text%s; %s", plural(len(whole)+len(split), "formula"),
			map[bool]string{true: " (" + listCells(whole, 8) + ")", false: ""}[len(whole) > 0], enter))
	}
	return out
}

// writesAs tells whether write reads the file at from as the sheet has it, but for its
// formulas, and the flag it needs for that. It knows commas and tabs, in UTF-8: a file with
// semicolons, say, would go into one column.
func (a *app) writesAs(s *grid.Sheet, from string) (flag string, ok bool) {
	path, err := a.beside(from)
	if err != nil {
		return "", false
	}
	data, err := xlsx.ReadFile(path)
	if err != nil || !utf8.Valid(data) {
		return "", false
	}
	used := s.Used()
	for _, f := range []string{"auto", "csv", "tsv"} {
		rows, _, err := input.Table(bytes.NewReader(data), f, false)
		if err != nil || len(rows) != used.R2 {
			continue
		}
		if same := func() bool {
			for i, row := range rows {
				col := 1
				for _, v := range row {
					c := s.At(i+1, col)
					if c == nil {
						c = &grid.Cell{}
					}
					col++
					if v.Formula == "" {
						if v.Kind != c.Kind || v.Num != c.Num || v.Text != c.Text || v.Bool != c.Bool {
							return false
						}
						continue
					}
					f := strings.TrimPrefix(v.Formula, "=")
					if formula.Check(f) != nil {
						return false
					}
					if c.Text != "="+f { // in as many cells as it has commas
						if !strings.HasPrefix("="+f, c.Text) || c.Text == "" {
							return false
						}
						col += strings.Count(f, ",")
					}
				}
				for ; col <= s.RowLen(i+1); col++ {
					if c := s.At(i+1, col); c != nil && !c.IsEmpty() {
						return false
					}
				}
			}
			return true
		}(); same {
			if f != "auto" {
				flag = " --from " + f
			}
			return flag, true
		}
	}
	return "", false
}
