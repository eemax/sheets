package cli

import (
	"cmp"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// keptCells are cells next to each other that keep a number format under
// which they do not show what was typed.
type keptCells struct {
	Range  string `json:"range"`
	Cells  int    `json:"cells"`
	Shows  string `json:"shows"` // the first of them
	Format string `json:"format"`
	Fix    string `json:"fix"` // the command that shows them as typed
	// Text: they hold what was typed as text, and Fix makes them ready for a
	// number, to be written again.
	Text bool `json:"text,omitempty"`
}

// keptFormats lists the session's, a run at a time, and counts the cells not
// listed.
func (s *session) keptFormats(order map[string]int) (out []keptCells, more int) {
	list := make([]xlsx.Kept, 0, len(s.kept))
	for _, k := range s.kept {
		list = append(list, k)
	}
	if s.parts > 1 {
		// A later step may have formatted them.
		if now, err := xlsx.RecheckKept(s.after, list); err == nil {
			list = now
		}
	}
	type like struct {
		sheet, code, symbol string
		kind                grid.FormatKind
		text                bool
	}
	by := map[like]map[int][]int{} // column → rows
	at := map[cellPos]xlsx.Kept{}
	for _, k := range list {
		l := like{k.Sheet, k.Code, k.Typed.Symbol, k.Typed.Kind, k.Text != ""}
		if by[l] == nil {
			by[l] = map[int][]int{}
		}
		by[l][k.Col] = append(by[l][k.Col], k.Row)
		at[cellPos{k.Sheet, k.Row, k.Col}] = k
	}
	type run struct {
		like
		r grid.Range
	}
	var runs []run
	for l, cols := range by {
		for _, r := range blocks(cols) {
			runs = append(runs, run{l, r})
		}
	}
	slices.SortFunc(runs, func(a, b run) int {
		return cmp.Or(cmp.Compare(order[strings.ToLower(a.sheet)], order[strings.ToLower(b.sheet)]),
			cmp.Compare(a.r.R1, b.r.R1), cmp.Compare(a.r.C1, b.r.C1))
	})
	for i, u := range runs {
		n := u.r.Rows() * u.r.Cols()
		if i >= changeListed {
			more += n
			continue
		}
		first := at[cellPos{u.sheet, u.r.R1, u.r.C1}]
		own := first.Typed
		for row := u.r.R1; row <= u.r.R2; row++ {
			for col := u.r.C1; col <= u.r.C2; col++ {
				own.Decimals = max(own.Decimals, at[cellPos{u.sheet, row, col}].Typed.Decimals)
			}
		}
		ref := grid.FormatRef(u.sheet, u.r)
		out = append(out, keptCells{ref, n, first.Shows(), u.code,
			"sheets style " + shellQuote(s.path) + " " + shellQuote(ref) + " " + shellQuote("format="+xlsx.AsTyped(own)), u.text})
	}
	return out, more
}

// printKept prints them, a line each.
func (a *app) printKept(ks []keptCells, more int) {
	for _, k := range ks {
		shows := k.Shows
		if strings.TrimSpace(shows) == "" {
			shows = "nothing"
		}
		if k.Text {
			which, do := " holds "+shows, "is"
			if k.Cells > 1 {
				which, do = fmt.Sprintf(" (%s) hold %s and the like", plural(k.Cells, "cell"), shows), "are"
			}
			a.printf("%s%s as text, which calculations leave out: %s formatted as text (@), as Excel keeps it (%s, then write %s again)\n",
				k.Range, which, map[string]string{"is": "it is", "are": "they are"}[do], k.Fix, map[string]string{"is": "it", "are": "them"}[do])
			continue
		}
		if k.Cells == 1 {
			a.printf("%s shows %s: its format is %s, which Excel keeps (%s shows it as typed)\n", k.Range, shows, k.Format, k.Fix)
			continue
		}
		a.printf("%s (%s) show %s and the like: their format is %s, which Excel keeps (%s shows them as typed)\n", k.Range, plural(k.Cells, "cell"), shows, k.Format, k.Fix)
	}
	if more > 0 {
		a.printf("and %s showing something else than was typed, for the format kept\n", plural(more, "more cell"))
	}
}
