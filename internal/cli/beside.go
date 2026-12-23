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

// What stands beside a table that was sorted, or got rows, is of its rows where
// it is joined to them, as Excel tells a table: a column typed next to it goes
// along with them. With an empty cell between, in a column without a header, it
// stands by itself, as a rate or a small table does: it stays where it is.

// beside is what is known of that for one command.
type beside struct {
	looks bool              // it gives cells a look, or draws them, and says nothing of what they hold
	stays []block           // cells the command is about that stay
	went  []xlsx.Went       // the same, for the ways after it
	cols  map[lineOf][]int  // rows of a column that hold something beside rows that went elsewhere
	spans map[lineOf][2]int // and the rows it was beside
	heads map[lineOf]int    // the row above those, for a column beside them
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

// standing tells whether a cell is one of those that stay.
func (l leader) standing(p xlsx.CellAt) bool {
	return l.by != nil && slices.ContainsFunc(l.by.stays, func(x block) bool { return x.has(p) })
}

// Place is Lead's, but for the cells that stay.
func (l leader) Place(p xlsx.CellAt) (xlsx.CellAt, bool) {
	if l.standing(p) {
		return l.Stays(p)
	}
	to, ok := l.Lead.Place(p)
	if !ok && l.by != nil && l.by.looks {
		return l.Result(p)
	}
	return to, ok
}

// Formula and Spread are Lead's, which has to know of a cell that it stays.
func (l leader) Formula(f string, home xlsx.CellAt, of grid.Range) (string, error) {
	return l.Lead.Formula(f, home, of, l.standing(home))
}

func (l leader) Spread(f string, home xlsx.CellAt) error {
	if l.standing(home) {
		return nil
	}
	return l.Lead.Spread(f, home)
}

// about gives the cells a command writes or gives something to, each with what it
// says of them.
func (l leader) about(name string, words []string, flags []string, in []byte) (mine []block, texts [][]string) {
	add := func(ref string, rows, cols int, said ...string) {
		if strings.Contains(ref, "[") {
			return
		}
		sheet, r, known, err := l.parse(ref)
		if err != nil || !known {
			return
		}
		if r == nil {
			r = &grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}
			if rows == 0 {
				return // all of the sheet
			}
		}
		at := *r
		if rows > 0 && at.Rows() == 1 && at.Cols() == 1 {
			at.R2, at.C2 = at.R1+rows-1, at.C1+cols-1
		}
		if at.R2 == grid.MaxRows || at.C2 == grid.MaxCols {
			return
		}
		mine, texts = append(mine, block{sheet, at}), append(texts, said)
	}
	switch name {
	case "set":
		for i := 0; i+1 < len(words); i += 2 {
			add(words[i], 0, 0, words[i+1])
		}
	case "write":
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
	case "copy":
		if len(words) == 2 {
			if _, r, _, err := l.parse(words[0]); err == nil && r != nil {
				add(l.on(words[1], ""), r.Rows(), r.Cols())
			}
		}
	case "clear", "style", "cond", "validate", "note", "link":
		if len(words) > 0 {
			add(words[0], 0, 0, words[1:]...)
		}
	}
	return mine, texts
}

// goes tells whether a cell beside rows is elsewhere when it goes with its own.
func (l leader) goes(p xlsx.CellAt) bool {
	to, ok := l.Lead.Place(p)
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

// apartFrom finds those cells of a command that stand by themselves beside rows
// that went elsewhere.
func (l leader) apartFrom(mine []block, texts [][]string) error {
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
		moved, joined, col := false, false, 0
		for r := x.R1; r <= x.R2 && !joined; r++ {
			for c := x.C1; c <= x.C2; c++ {
				p := xlsx.CellAt{Sheet: x.sheet, Row: r, Col: c}
				side := l.Aside(p)
				if side == 0 {
					continue
				}
				goes := l.goes(p)
				moved = moved || goes
				if col == 0 {
					col = c
				}
				for joined = side < 0; !joined; {
					p.Col--
					switch {
					case l.Aside(p) <= 0:
						joined = true
						continue
					case !is(p):
						if is(l.header(p)) {
							continue
						}
					case goes && !slices.ContainsFunc(mine, func(x block) bool { return x.has(p) }):
						joined = l.goes(p) // as what it stands next to
					default:
						continue
					}
					break
				}
				break // the first of a row tells
			}
		}
		if joined || col == 0 {
			continue
		}
		if slices.ContainsFunc(texts[i], func(f string) bool { return readsOwnRow(f, x.R1) }) {
			continue
		}
		all := true // of the rows that went, those that hold something
		if sh := l.was.Sheet(x.sheet); sh != nil {
			for r := 1; r <= sh.Rows() && all; r++ {
				p := xlsx.CellAt{Sheet: x.sheet, Row: r, Col: col}
				all = l.Aside(p) == 0 || !holds(sh, r) || slices.ContainsFunc(mine, func(x block) bool { return x.has(p) })
			}
		}
		if all {
			if moved && x.Cols() > 1 {
				return fmt.Errorf("%s stands beside rows that went elsewhere, with a gap: whether it is of those rows cannot be told", grid.FormatRef(x.sheet, x.Range))
			}
			continue
		}
		if err := l.stay(x, moved); err != nil {
			return err
		}
	}
	return nil
}

// reported tells what is wrong with something typed right beside a row of a query's
// result, where another row stands there now.
func (l leader) reported(name string, mine []block, texts [][]string) error {
	if !slices.Contains([]string{"set", "write", "note", "link"}, name) {
		return nil
	}
	first := func(w *grid.Workbook, p xlsx.CellAt) string { // what the row begins with, if words
		sh := w.Sheet(p.Sheet)
		if sh == nil {
			return ""
		}
		text := ""
		for c := p.Col - 1; c > 0; c-- {
			x := sh.At(p.Row, c)
			if x == nil || x.IsEmpty() {
				break
			}
			text = x.Text
		}
		return text
	}
	for i, x := range mine {
		if name == "set" && x.Rows() > 1 || slices.ContainsFunc(texts[i], func(f string) bool { return readsOwnRow(f, x.R1) }) {
			continue // the same for every row, or of its own
		}
		for r := x.R1; r <= x.R2; r++ {
			p := xlsx.CellAt{Sheet: x.sheet, Row: r, Col: x.C1}
			if !l.Reported(p) {
				continue
			}
			to, ok := l.Place(p)
			if was := first(l.was, p); ok && was != "" && was != first(l.now, to) {
				return fmt.Errorf("%s stands beside %q, of a query's result that is another now", grid.CellName(r, x.C1), was)
			}
		}
	}
	return nil
}

// holds tells whether a row holds anything.
func holds(sh *grid.Sheet, row int) bool {
	for c := 1; c <= sh.RowLen(row); c++ {
		if x := sh.At(row, c); x != nil && !x.IsEmpty() {
			return true
		}
	}
	return false
}

// stay notes cells that stay where they are beside rows that went: those of them
// that are left, in as many pieces as lines came in between.
func (l leader) stay(x block, moved bool) error {
	if !moved { // what it reads is told as of cells that stay all the same
		l.by.stays = append(l.by.stays, x)
		return nil
	}
	type run struct{ first, last, to int }
	runs := func(from, till int, at func(int) (int, bool)) (out []run) {
		for i := from; i <= till; i++ {
			to, ok := at(i)
			if n := len(out) - 1; ok && n >= 0 && out[n].last == i-1 && out[n].to+i-out[n].first == to {
				out[n].last = i
			} else if ok {
				out = append(out, run{i, i, to})
			}
		}
		return out
	}
	var sheet string
	var rows, cols []run
	for c := x.C1; c <= x.C2 && len(rows) == 0; c++ {
		rows = runs(x.R1, x.R2, func(r int) (int, bool) {
			p, ok := l.Stays(xlsx.CellAt{Sheet: x.sheet, Row: r, Col: c})
			return p.Row, ok
		})
	}
	if len(rows) == 0 {
		return fmt.Errorf("%s is not there any more", grid.FormatRef(x.sheet, x.Range))
	}
	cols = runs(x.C1, x.C2, func(c int) (int, bool) {
		p, ok := l.Stays(xlsx.CellAt{Sheet: x.sheet, Row: rows[0].first, Col: c})
		sheet = cmp.Or(sheet, p.Sheet)
		return p.Col, ok
	})
	for _, r := range rows {
		for _, c := range cols {
			from := grid.Range{R1: r.first, C1: c.first, R2: r.last, C2: c.last}
			at := grid.Range{R1: r.to, C1: c.to, R2: r.to + r.last - r.first, C2: c.to + c.last - c.first}
			till, ok := l.Stays(xlsx.CellAt{Sheet: x.sheet, Row: r.last, Col: c.last})
			if !ok || till != (xlsx.CellAt{Sheet: sheet, Row: at.R2, Col: at.C2}) {
				return fmt.Errorf("%s did not stay together", grid.FormatRef(x.sheet, x.Range))
			}
			l.by.went = append(l.by.went, xlsx.Went{LineOp: xlsx.LineOp{Sheet: sheet, Src: at}, Kept: true, From: from, FromSheet: x.sheet})
		}
	}
	l.by.stays = append(l.by.stays, x)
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

// strays tells what is wrong with a formula of the cell p that reads, as a fixed
// place, cells beside a table that went along with its rows: a rate typed right
// next to them.
func (l leader) strays(f string, p xlsx.CellAt) error {
	var wrong error
	formula.LeadEnds(f, func(sheet string, from, till formula.End) (string, formula.Spot, formula.Spot, bool) {
		on := sheet
		if on == "" {
			on = p.Sheet
		}
		if wrong != nil || from.Col == 0 || from.Row == 0 ||
			sheet == "" && from.Row == p.Row && till.Row == p.Row && !from.RowFixed && !till.RowFixed {
			return sheet, from.Spot, till.Spot, true
		}
		r1, r2 := min(from.Row, till.Row), max(from.Row, till.Row)
		c1, c2 := min(from.Col, till.Col), max(from.Col, till.Col)
		for c := c1; c <= min(c2, c1+grid.MaxCols/64); c++ {
			rows, span := l.wentBeside(on, c)
			i, _ := slices.BinarySearch(rows, r1)
			if i < len(rows) && rows[i] <= r2 && (r1 > span[0] || r2 < span[1]) {
				wrong = fmt.Errorf("reads %s, right beside rows that went elsewhere: whether it is of its row cannot be told", grid.CellName(rows[i], c))
			}
		}
		return sheet, from.Spot, till.Spot, true
	})
	return wrong
}

// wentBeside are the rows of a column that hold something, beside rows that went
// elsewhere, and the first and last of those rows.
func (l leader) wentBeside(sheet string, col int) ([]int, [2]int) {
	key := lineOf{strings.ToLower(sheet), col}
	if rows, ok := l.by.cols[key]; ok {
		return rows, l.by.spans[key]
	}
	var rows []int
	var span [2]int
	if sh := l.was.Sheet(sheet); sh != nil {
		for r := 1; r <= sh.Rows(); r++ {
			p := xlsx.CellAt{Sheet: sheet, Row: r, Col: col}
			if l.Aside(p) == 0 {
				continue
			}
			if span[0] == 0 {
				span[0] = r
			}
			span[1] = r
			x := sh.At(r, col)
			if x == nil || x.IsEmpty() {
				continue
			}
			if l.goes(p) {
				rows = append(rows, r)
			}
		}
	}
	l.by.cols[key], l.by.spans[key] = rows, span
	return rows, span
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
