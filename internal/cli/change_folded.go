package cli

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// foldedWrite is cells the command wrote in rows or columns that are folded
// away: the file shows none of them until the group is opened.
type foldedWrite struct {
	Group  string   `json:"group"` // the folded rows or columns
	Cells  int      `json:"cells"`
	First  []string `json:"first"`  // the first of the cells
	Unfold string   `json:"unfold"` // the command that shows them
}

// foldedAway finds what the command wrote where nobody can see it.
func (s *session) foldedAway(order map[string]int) []foldedWrite {
	if !s.outlined || len(s.written) == 0 {
		return nil
	}
	on := map[string]bool{}
	for p := range s.written {
		on[p.sheet] = true
	}
	sheets, err := xlsx.Outlines(s.after, func(name string) bool { return on[name] })
	if err != nil {
		return nil
	}
	cells := make([]cellPos, 0, len(s.written))
	for p := range s.written {
		if sh := sheets[p.sheet]; sh != nil && len(sh.Outline.Rows)+len(sh.Outline.Cols) > 0 {
			cells = append(cells, p)
		}
	}
	slices.SortFunc(cells, func(a, b cellPos) int {
		if a.sheet != b.sheet {
			return order[a.sheet] - order[b.sheet]
		}
		if a.row != b.row {
			return a.row - b.row
		}
		return a.col - b.col
	})
	var out []foldedWrite
	at := map[string]int{}
	folded := map[string]*grid.Folded{}
	for _, p := range cells {
		sh := sheets[p.sheet]
		if folded[p.sheet] == nil {
			folded[p.sheet] = sh.Folded()
		}
		g, ok := folded[p.sheet].Away(p.row, p.col)
		if !ok {
			continue
		}
		ref := grid.QuoteSheet(sh.Name) + "!" + g.Lines()
		i, seen := at[ref]
		if !seen {
			i = len(out)
			at[ref] = i
			unit := "rows"
			if g.Cols {
				unit = "cols"
			}
			out = append(out, foldedWrite{Group: ref, Unfold: fmt.Sprintf("sheets %s unfold %s %s", unit, shellQuote(s.path), shellQuote(ref))})
		}
		out[i].Cells++
		if len(out[i].First) < changeListed {
			out[i].First = append(out[i].First, grid.CellName(p.row, p.col))
		}
	}
	return out
}

func (a *app) printFolded(fs []foldedWrite) {
	for i, f := range fs {
		if i == changeListed {
			a.printf("folded away: cells written in %s more\n", plural(len(fs)-i, "folded group"))
			return
		}
		verb := "are"
		if f.Cells == 1 {
			verb = "is"
		}
		a.printf("folded away: %s%s %s in the folded %s, where nobody sees what was written (%s)\n",
			strings.Join(f.First, ", "), more(f.Cells, len(f.First)), verb, f.Group, f.Unfold)
	}
}
