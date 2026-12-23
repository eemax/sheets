package cli

import (
	"bytes"
	"cmp"
	"errors"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
)

// Which rows a word of a command is about once rows were reordered (sorted, or
// added where the command found the place). There is one rule, for every command
// and every word of it that names cells:
//
//   - cells in none of those rows stay what they are, and so are all of the rows
//     together: the place is the same whatever order they are in;
//   - cells in some of the rows, in the columns that were sorted or joined to
//     them as Excel tells a table, are of those rows, and go where the rows went:
//     A2:C2 as A2 does. A command that needs them side by side is refused where
//     they are not;
//   - cells beside the rows with a gap may be of the rows, or stand by themselves
//     as a rate does: told only where that comes to the same, or where a formula
//     in them reads its own row;
//   - what does not fit any of these, a command or a flag that grammars does not
//     have included, is refused.
//
// The references of a formula have the same rule (fill.go in the package sheets);
// but as Excel keeps those as places, one to some of the rows is refused.

// beside is what is known of a command's cells.
type beside struct {
	looks bool           // it gives cells a look, or draws them, and says nothing of what they hold
	heads map[lineOf]int // the row above those reordered, for a column beside them
}

type block struct {
	sheet string
	grid.Range
}

type lineOf struct {
	sheet string
	col   int
}

func (x block) has(p xlsx.CellAt) bool {
	return p.Row > 0 && p.Col > 0 && strings.EqualFold(x.sheet, p.Sheet) && x.Contains(p.Row, p.Col)
}

// about gives the cells every word of a command names, each with what is said of
// them.
func (l leader) about(name string, words []string, kind func(int) wordKind, flags []string, in []byte) (mine []block, texts [][]string) {
	add := func(ref string, rows, cols int, said ...string) {
		if strings.Contains(ref, "[") {
			return
		}
		sheet, r, known, err := l.parse(ref)
		if err != nil || !known {
			return
		}
		if r == nil {
			if rows == 0 {
				return // all of the sheet
			}
			r = &grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}
		}
		at := *r
		if rows > 0 && at.Rows() == 1 && at.Cols() == 1 {
			at.R2, at.C2 = min(at.R1+rows-1, grid.MaxRows), min(at.C1+cols-1, grid.MaxCols)
		}
		if at.R2 == grid.MaxRows || at.C2 == grid.MaxCols {
			return
		}
		mine, texts = append(mine, block{sheet, at}), append(texts, said)
	}
	switch {
	case name == "set":
		for i := 0; i+1 < len(words); i += 2 {
			add(words[i], 0, 0, words[i+1])
		}
		return mine, texts
	case name == "write":
		if len(words) == 0 || slices.Contains(flags, "--append") {
			return
		}
		rows, _, err := input.Table(bytes.NewReader(in), "auto", false)
		if err != nil {
			return
		}
		wide := 0
		var said []string
		for i, row := range rows {
			wide = max(wide, len(row))
			for _, v := range row {
				if v.Formula != "" { // as the first row would have it
					said = append(said, "="+formula.Shift(strings.TrimPrefix(v.Formula, "="), -i, 0))
				}
			}
		}
		if wide > 0 {
			add(words[0], len(rows), wide, said...)
		}
		return mine, texts
	case (name == "copy" || name == "move") && len(words) == 2:
		add(words[0], 0, 0)
		if _, r, _, err := l.parse(words[0]); err == nil && r != nil {
			add(l.on(words[1], ""), r.Rows(), r.Cols())
		}
		return mine, texts
	}
	for i, w := range words {
		if k := kind(i); k == isCells || k == isBlock && w != "off" {
			add(w, 0, 0, words[i+1:]...)
		}
	}
	return mine, texts
}

// goes tells whether a cell beside rows is elsewhere when it goes with its own.
func (l leader) goes(p xlsx.CellAt) bool {
	to, ok := l.Place(p)
	stays, here := l.Stays(p)
	return ok != here || to != stays
}

// header is the cell above the rows that went, in the column of a cell beside them.
func (l leader) header(p xlsx.CellAt) xlsx.CellAt {
	key := lineOf{strings.ToLower(p.Sheet), p.Col}
	head, ok := l.by.heads[key]
	if !ok {
		first := p
		for first.Row = 1; first.Row < p.Row && l.Aside(first) == 0; first.Row++ {
		}
		for head = first.Row - 1; head > 0; head-- {
			if _, ok := l.Stays(xlsx.CellAt{Sheet: p.Sheet, Row: head}); ok { // not a row that is gone
				break
			}
		}
		l.by.heads[key] = head
	}
	p.Row = head
	return p
}

// apartFrom tells what is wrong with those cells of a command that stand beside
// rows that went elsewhere, with a gap.
func (l leader) apartFrom(name string, mine []block, texts [][]string) error {
	is := func(p xlsx.CellAt) bool {
		if slices.ContainsFunc(mine, func(x block) bool { return x.has(p) }) {
			return true
		}
		sh := l.was.Sheet(p.Sheet)
		if sh == nil {
			return false
		}
		x := sh.At(p.Row, p.Col)
		return x != nil && !x.IsEmpty()
	}
	for i, x := range mine {
		if !l.Sorted(x.sheet) || slices.ContainsFunc(texts[i], func(f string) bool { return readsOwnRow(f, x.R1) }) {
			continue
		}
		moved, joined := false, false
		var went, stay []xlsx.CellAt
		for r := x.R1; r <= x.R2 && !joined; r++ {
			for c := x.C1; c <= x.C2; c++ {
				p := xlsx.CellAt{Sheet: x.sheet, Row: r, Col: c}
				side := l.Aside(p)
				if to, ok := l.Place(p); ok {
					went = append(went, to)
				}
				if to, ok := l.Stays(p); ok {
					stay = append(stay, to)
				}
				if side == 0 || !l.goes(p) {
					continue
				}
				moved = true
				if joined = side < 0 || l.joined(p, is, mine); joined {
					break
				}
			}
		}
		if !moved || joined {
			continue
		}
		// All of the rows, each given the same: that is so whatever their order.
		same := func(a, b []xlsx.CellAt) bool {
			less := func(a, b xlsx.CellAt) int { return cmp.Or(strings.Compare(a.Sheet, b.Sheet), a.Row-b.Row, a.Col-b.Col) }
			slices.SortFunc(a, less)
			slices.SortFunc(b, less)
			return slices.Equal(a, b)
		}
		if (name == "write" || x.Cols() > 1 && name != "style" && name != "clear") && x.Rows() > 1 || !same(went, stay) {
			return fmt.Errorf("%s stands beside rows that went elsewhere, with a gap: whether it is of those rows cannot be told", grid.FormatRef(x.sheet, x.Range))
		}
	}
	return nil
}

// joined tells whether a cell beside rows that went elsewhere is joined to them:
// no empty cell between under no header, up to them or to one that went along.
func (l leader) joined(p xlsx.CellAt, is func(xlsx.CellAt) bool, mine []block) bool {
	for p.Col--; l.Aside(p) > 0; p.Col-- {
		switch {
		case !is(p):
			if !is(l.header(p)) {
				return false
			}
		case !slices.ContainsFunc(mine, func(x block) bool { return x.has(p) }):
			return l.goes(p) // as what it stands next to
		}
	}
	return true
}

// reported tells what is wrong with something beside a row of a query's result,
// where the result has other rows now.
func (l leader) reported(mine []block) error {
	for _, x := range mine {
		for r := x.R1; r <= min(x.R2, l.was.Sheet(x.sheet).Rows()); r++ {
			if l.Reported(xlsx.CellAt{Sheet: x.sheet, Row: r, Col: x.C1}) {
				return fmt.Errorf("%s stands beside a row of a query's result that has other rows now", grid.CellName(r, x.C1))
			}
		}
	}
	return nil
}

// readsOwnRow tells whether a formula written for a row reads a cell of it.
func readsOwnRow(f string, row int) bool {
	if formula.HasRowPlaceholder(f) {
		return true
	}
	i := strings.Index(f, "=")
	if i < 0 {
		return false
	}
	own := false
	formula.LeadEnds(f[i+1:], func(sheet string, from, till formula.End) (string, formula.Spot, formula.Spot, bool) {
		own = own || sheet == "" && from.Row == row && till.Row == row && !from.RowFixed && !till.RowFixed
		return sheet, from.Spot, till.Spot, true
	})
	return own
}

var errBeside = errors.New("rows that hold something came right beside it: whether they are meant too cannot be told")

// edged tells what is wrong with cells that a command takes as one thing (a
// table, a name, the rows to sort, what a chart draws), ref, now at to: rows that
// came right above or below it.
func (l leader) edged(ref, to string) error {
	_, r, _, err := l.parse(ref)
	if err != nil || r == nil || r.Rows() == 1 || r.R2 == grid.MaxRows || r.C2 == grid.MaxCols {
		return nil
	}
	sheet, now, err := analyze.Resolve(l.now, to)
	if err != nil || now == nil {
		return nil
	}
	sh := l.now.Sheet(sheet)
	for _, row := range []int{now.R1 - 1, now.R2 + 1} {
		for c := now.C1; sh != nil && row > 0 && c <= now.C2; c++ {
			if x := sh.At(row, c); x != nil && !x.IsEmpty() && l.Brought(xlsx.CellAt{Sheet: sheet, Row: row, Col: c}) {
				return fmt.Errorf("%s: %w", ref, errBeside)
			}
		}
	}
	return nil
}

// among leads cells in some of the rows that were reordered: where those rows are,
// which have to stand together, in whatever order.
func (l leader) among(ref string) (string, error) {
	lots, err := l.lots(ref)
	if err != nil {
		return "", err
	}
	n, was := 0, 0
	at := lots[0].at
	for _, x := range lots {
		if x.on != lots[0].on {
			return "", apart(ref, lots)
		}
		at = at.Union(x.at)
		n += x.at.Rows() * x.at.Cols()
	}
	if _, r, _, err := l.parse(ref); err == nil && r != nil {
		was = r.Rows() * r.Cols()
	}
	if n < was {
		return "", fmt.Errorf("some rows of %s are not there any more", ref)
	}
	if n != at.Rows()*at.Cols() {
		return "", fmt.Errorf("the rows of %s do not stand together now", ref)
	}
	x := lot{on: lots[0].on, at: at}
	x.name()
	return x.to, nil
}

// frozen is how many rows stay on the screen where n did: the same ones.
func (l leader) frozen(sheet string, n int) (int, error) {
	if n == 0 {
		return 0, nil
	}
	to, err := l.block(grid.QuoteSheet(sheet) + "!" + asRange(grid.Range{R1: 1, C1: 1, R2: n, C2: grid.MaxCols}))
	if err != nil {
		return 0, err
	}
	p, err := grid.ParseRef(to, func(string) bool { return false })
	if err != nil || p.Range == nil || p.Range.R1 != 1 {
		return 0, fmt.Errorf("rows 1 to %d of %s do not stand at the top now", n, grid.QuoteSheet(sheet))
	}
	return p.Range.R2, nil
}
