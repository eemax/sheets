package cli

import (
	"errors"
	"fmt"
	"strings"

	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// How a fill and a filter are made again. A series goes by the order of its cells:
// it is led where all of them stand together as they stood, those --count or --until
// reached too, which no word names. A filter judges the rows there are then; its
// conditions name columns, as the keys of a sort do.

// tookFiltered notes the column that a condition, or a word of --clear, stood for.
func (a *app) tookFiltered(wb *grid.Workbook, sheet string, header, col int, word string) {
	head, letter := filter.Label(wb, wb.Sheet(sheet), header, col), grid.ColName(col)
	above := wb.Sheet(sheet).Get(header, col)
	said := strings.TrimSpace(word)
	starts := func(name string) bool {
		if len(said) < len(name) || !strings.EqualFold(said[:len(name)], name) {
			return false
		}
		rest := said[len(name):]
		return rest == "" || strings.ContainsAny(rest[:1], " =<>")
	}
	pre, name := "", false
	switch {
	case starts(head + " (" + letter + ")"): // the letter tells it from another of that name
		pre = said[:len(head)+2]
	case starts("[" + head + "]"), starts(head) && !above.IsEmpty():
		name = true
	}
	rest := ""
	if !name {
		rest = said[len(pre)+len(letter):]
	}
	a.tookColumn(sheet, header+1, col, word, rest, name)
	if a.session != nil {
		a.session.took[len(a.session.took)-1].pre = pre
	}
}

// tookSeries notes the cells of a series that was filled in.
func (a *app) tookSeries(sheet string, from grid.Range, res xlsx.FillResult) {
	p, err := grid.ParseRef(res.To, nil)
	if a.session != nil && err == nil && p.Range != nil {
		a.session.took = append(a.session.took, Took{At: xlsx.CellAt{Sheet: sheet, Row: from.R1, Col: from.C1}, from: from, all: *p.Range})
	}
}

// series is what a fill came to when it ran.
func (l leader) series() (Took, bool) {
	for _, t := range l.took {
		if t.all.R1 > 0 {
			return t, true
		}
	}
	return Took{}, false
}

// filled leads the words of a fill: its cells, and the values it starts with.
func (l leader) filled(words []string) ([]string, error) {
	t, ok := l.series()
	if !ok {
		return nil, errors.New("fill: which cells it filled is not known")
	}
	all := grid.FormatRef(t.At.Sheet, t.all)
	if err := l.whole(all, ""); err != nil {
		return nil, fmt.Errorf("%w, and a series goes by the order of its cells", err)
	}
	lots, err := l.lots(words[0])
	if err != nil {
		return nil, err
	}
	if len(lots) != 1 {
		return nil, apart(words[0], lots)
	}
	out := []string{lots[0].to}
	// Cell i of line k, as the editor counts them.
	right := t.all.C2 > t.from.C2
	along, long, lines := t.from.Rows(), t.all.Rows(), t.all.Cols()
	if right {
		along, long, lines = t.from.Cols(), lines, long
	}
	at := func(k, i int) xlsx.CellAt {
		if right {
			return xlsx.CellAt{Sheet: t.At.Sheet, Row: t.all.R1 + k, Col: t.all.C1 + i}
		}
		return xlsx.CellAt{Sheet: t.At.Sheet, Row: t.all.R1 + i, Col: t.all.C1 + k}
	}
	starts := words[1:]
	for k := 0; k < lines && len(starts) == 0; k++ {
		for i := along; i < long; i++ {
			if err := l.copied(at(k, i%along), at(k, i), t.all); err != nil {
				return nil, err
			}
		}
	}
	for i, w := range starts {
		if len(w) < 2 || w[0] != '=' {
			out = append(out, w)
			continue
		}
		f, home := w[1:], at(0, i)
		if formula.HasRowPlaceholder(f) {
			f = formula.FillRow(f, home.Row)
		}
		first := ""
		for j := i; j < long; j += along {
			p := at(0, j)
			dr, dc := p.Row-home.Row, p.Col-home.Col
			g := formula.Shift(f, dr, dc)
			led, err := l.formula(g, grid.Range{R1: p.Row, C1: p.Col, R2: p.Row, C2: p.Col}, p)
			if err != nil {
				return nil, err
			}
			if err := l.Spread(g, p); err != nil {
				return nil, fmt.Errorf("=%s %w", g, err)
			}
			if j == i {
				first = led
			} else if !strings.EqualFold(formula.Unmarked(formula.Shift(first, dr, dc)), led) {
				return nil, fmt.Errorf("%s filled on to %s would read other cells now", w, grid.CellName(p.Row, p.Col))
			}
		}
		out = append(out, "="+first)
	}
	return out, nil
}
