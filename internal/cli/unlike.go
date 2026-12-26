package cli

import (
	"fmt"
	"io"
	"strings"

	"github.com/eemax/sheets/internal/delim"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/query"
)

// unlike gathers what a value taken out of a workbook as text does not tell whoever takes it
// in again: that 2024-02-29 is a text and no date, and that a cell has no value.
type unlike struct {
	texts []string // cells
	first string   // what the first of them holds, and would be
	none  []query.NoValue
}

// readsAsText tells whether a text typed is that text.
func readsAsText(s string) bool {
	v := input.Parse(s, false)
	return v.Kind == grid.Text && v.Text == s
}

// text looks at a text as it stands in a cell.
func (u *unlike) text(cell, text string) {
	u.value(cell, &grid.Cell{Kind: grid.Text, Text: text}, grid.Format{}, text, false)
}

// value looks at a value, and the text it is given out as.
func (u *unlike) value(cell string, c *grid.Cell, f grid.Format, text string, date1904 bool) {
	x, same := delim.Reads(c, f, text, date1904)
	if same {
		return
	}
	if u.texts = append(u.texts, cell); len(u.texts) > 1 {
		return
	}
	was := "the text " + grid.Truncate(grid.Escape(text), 40)
	if c.Kind != grid.Text {
		was = grid.Display(c, f, date1904)
	}
	reads := ""
	switch {
	case x.Formula != "":
		reads = "a formula"
	case x.Kind == grid.Bool:
		reads = "a truth value"
	case x.Kind == grid.Error:
		reads = "an error"
	case x.Kind == grid.Number && x.Fmt.Kind.IsTemporal():
		reads = "a " + x.Fmt.Kind.String()
	case x.Kind == grid.Number:
		reads = "a number"
	default:
		reads = "the text " + grid.Truncate(grid.Escape(x.Text), 40)
	}
	u.first = fmt.Sprintf("%s, in %s, is %s", was, cell, reads)
}

// cell looks at a cell whose value is taken out, as text where that is what is given.
func (u *unlike) cell(wb *grid.Workbook, s *grid.Sheet, row, col int, text string) {
	c := wb.Value(s, row, col)
	if c == nil || c.IsEmpty() {
		return
	}
	at := grid.FormatRef(s.Name, grid.Range{R1: row, C1: col, R2: row, C2: col})
	switch {
	case c.Pending:
		u.none = append(u.none, query.NoValue{Cell: at, Is: query.Unknown})
	case c.Kind == grid.Error:
		u.none = append(u.none, query.NoValue{Cell: at, Is: c.Text})
	case text != "":
		u.value(at, c, wb.FormatOf(c), text, wb.Date1904)
	}
}

// said is what to say of texts; where: where they are taken in again.
func (u *unlike) said(where string) string {
	if len(u.texts) == 0 {
		return ""
	}
	return fmt.Sprintf("%s %s (%s); ' before a text, or --raw, keeps it one", u.first, where, listCells(u.texts, 12))
}

// tell says it beside values printed for another program.
func (u *unlike) tell(w io.Writer) {
	if s := u.said("where these values are typed or read as CSV"); s != "" {
		fmt.Fprintf(w, "note: %s\n", s)
	}
	var cells []string
	for _, n := range u.none {
		if n.Is == query.Unknown {
			cells = append(cells, n.Cell)
		}
	}
	if len(cells) > 0 {
		fmt.Fprintf(w, "note: ? stands for a value that is unknown: %s\n", strings.TrimSpace(listCells(cells, 5)))
	}
}
