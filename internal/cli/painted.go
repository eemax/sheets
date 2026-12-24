package cli

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// A look given to cells is not what is seen where a conditional format holds.
// A style command says so, with the command that takes the cells out of the
// rule; a batch and a script say it once, of the file they leave, since a later
// step may have put a rule there or taken one off.

// paintedListed is how many looks painted over are told of.
const paintedListed = 3

// stylingPaintedOver is paintedOver for the styling a batch or script did.
func (a *app) stylingPaintedOver(b *xlsx.Batch) []string {
	s := a.session
	if s == nil || !s.restyled || !b.Changed() {
		return nil
	}
	s.restyled = false // told
	start, after := b.Peek()
	if !isXLSX(after) {
		return nil
	}
	var wb *grid.Workbook
	if b.State().Unwritten() {
		wb, _ = b.State().Cells()
	}
	return a.paintedOver(s.path, after, wb, sameLooks(xlsx.StyledSince(start, after)))
}

// sameLooks puts the ranges of a sheet given one look together: a script gives
// it row by row.
func sameLooks(styled []xlsx.Styled) []xlsx.Styled {
	var out []xlsx.Styled
	for _, st := range styled {
		if n := len(out) - 1; n >= 0 && strings.EqualFold(out[n].Sheet, st.Sheet) && slices.Equal(out[n].Look.Words(), st.Look.Words()) {
			out[n].Areas = append(slices.Clone(out[n].Areas), st.Areas...)
			continue
		}
		out = append(out, st)
	}
	for i := range out {
		out[i].Areas = xlsx.JoinRanges(out[i].Areas)
	}
	return out
}

// saved is the file as the last command left it, but for the rows of its sheets.
func (a *app) saved(path string) []byte {
	if a.session == nil {
		return nil
	}
	if a.held {
		data, _ := xlsx.PeekBeside(path)
		return data
	}
	return a.session.after
}

// paintedOver says which looks given are not what the file saved shows.
func (a *app) paintedOver(file string, data []byte, wb *grid.Workbook, styled []xlsx.Styled) []string {
	if !isXLSX(data) {
		return nil
	}
	covered, err := xlsx.PaintedOver(data, wb, styled)
	if err != nil {
		return []string{"whether conditional formats paint over it could not be told: " + err.Error()}
	}
	var out []string
	for i, c := range covered {
		if i == paintedListed && len(covered) > i+1 {
			out = append(out, fmt.Sprintf("conditional formats paint over %d more of the looks given (sheets cond %s %s --list shows them)", len(covered)-i, shellQuote(file), shellQuote(c.Sheet)))
			break
		}
		text, cmds := coveredText(file, c)
		if len(cmds) > 0 {
			what, _, _ := strings.Cut(text, " To take ")
			a.offers = append(a.offers, toFinish{what, strings.Join(cmds, " && ")})
		}
		out = append(out, text)
	}
	return out
}

// asGiven writes a range as it is given: whole columns and rows by their
// names.
func asGiven(r grid.Range) string {
	switch {
	case r.R1 == 1 && r.R2 == grid.MaxRows:
		return grid.ColName(r.C1) + ":" + grid.ColName(r.C2)
	case r.C1 == 1 && r.C2 == grid.MaxCols:
		return fmt.Sprintf("%d:%d", r.R1, r.R2)
	}
	return r.String()
}

// sheetPart is a sheet's name as cliRef writes it in a command.
func sheetPart(sheet string) string {
	if strings.Contains(sheet, "!") {
		return grid.QuoteSheet(sheet)
	}
	return sheet
}

func coveredText(file string, c xlsx.Covered) (string, []string) {
	ref := grid.QuoteSheet(c.Sheet) + "!" + asGiven(c.Areas[0])
	if len(c.Areas) > 1 {
		ref += fmt.Sprintf(" and %s more", plural(len(c.Areas)-1, "range"))
	}
	n := func(k int) string { return grid.FormatNumber(float64(k)) }
	var says, on []string
	of := ""
	for i, s := range c.Shows {
		switch {
		case c.Cells == 1:
			says = append(says, s.What)
		case i == 0 && s.N == c.Cells && s.N == 2:
			says = append(says, "both cells of "+ref+" still show "+s.What)
		case i == 0 && s.N == c.Cells:
			says = append(says, "all "+n(s.N)+" cells of "+ref+" still show "+s.What)
		case i == 0:
			says = append(says, fmt.Sprintf("%s of %s of %s still show %s", n(s.N), plural(c.Cells, "cell"), ref, s.What))
		case i < changeListed:
			says = append(says, n(s.N)+" "+s.What)
		}
		if of != "" && of != s.Of {
			s.Of = "look"
		}
		of = s.Of
		for _, r := range s.On {
			if !slices.Contains(on, r) {
				on = append(on, r)
			}
		}
	}
	formats := func(on []string) string {
		if len(on) == 1 {
			return "the conditional format on " + on[0]
		}
		return fmt.Sprintf("the conditional formats on %s and %s", strings.Join(on[:len(on)-1], ", "), on[len(on)-1])
	}
	text := ""
	if len(says) > 0 {
		text = strings.Join(says, ", ")
		if c.Cells == 1 {
			text = ref + " still shows " + text
		}
		if k := len(c.Shows) - changeListed; k > 0 {
			text += fmt.Sprintf(" and %d looks more", k)
		}
		does := " paints"
		if len(on) > 1 {
			does = " paint"
		}
		text += ": " + formats(on) + does + " over a cell's own " + of + ", as in Excel. "
	}
	for i, m := range c.Maybe {
		if i == paintedListed {
			break
		}
		cells := plural(m.N, "cell")
		if len(says) == 0 {
			cells += " of " + ref
		}
		f := formats(m.On)
		if text != "" {
			f = "T" + f[1:]
		}
		if len(says) > 0 {
			cells = "the " + m.Of + " of " + cells
		}
		text += f + " may paint over " + cells + ", which could not be worked out: " + m.What + ". "
	}
	if c.Pivot {
		return text + "It is a PivotTable's own: change it in Excel", nil
	}
	if t := c.Then; t != nil {
		it, these, more := "judges its cells together", "these", ""
		if len(t.On) > 1 {
			it = "judge their cells together"
		}
		if c.Cells == 1 {
			these = "this one"
		}
		if k := t.N - len(t.Cells); k > 0 {
			more = " and " + plural(k, "cell") + " more"
		}
		then := strings.Join(t.Cells, ", ") + more + map[bool]string{true: " looks", false: " look"}[t.N == 1] + " different"
		if t.Unsure {
			then = "others may look different"
		}
		f := formats(t.On)
		if f = "T" + f[1:]; len(on) == 1 && len(c.Maybe) == 0 && slices.Equal(on, t.On) {
			f = "It"
		}
		text += f + " " + it + ": without " + these + ", " + then + ". "
	}
	out := "it"
	if len(on) > 1 || len(c.Maybe) > 0 && len(on)+len(c.Maybe[0].On) > 1 {
		out = "them"
	}
	if c.Others == 1 {
		out += " (and of the other conditional format there)"
	} else if c.Others > 1 {
		out += " (and of the " + plural(c.Others, "other conditional format") + " there)"
	}
	what := "these cells"
	if c.Cells == 1 {
		what = "the cell"
	}
	if len(c.Areas) > paintedListed {
		return text + "To take cells out of " + out + ": sheets cond " + shellQuote(file) + " <range> --clear", nil
	}
	var cmds []string
	for _, r := range c.Areas {
		cmds = append(cmds, fmt.Sprintf("sheets cond %s %s --clear", shellQuote(file), shellQuote(sheetPart(c.Sheet)+"!"+asGiven(r))))
	}
	return text + "To take " + what + " out of " + out + ": " + strings.Join(cmds, " && "), cmds
}
