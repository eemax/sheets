package sheets

import (
	"fmt"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// leftEmpty lists the cells that a change made again left empty between those it
// filled: of rows that were not there when it was made, and are now. The command
// gave them nothing, and gives them nothing here. Each comes with the command that
// fills it as those beside it are, which was tried.
func (c *Change) leftEmpty() []Fix {
	c.left.Do(func() { c.empty = c.findEmpty() })
	return c.empty
}

func (c *Change) findEmpty() []Fix {
	if c.along == nil || !c.Changed() {
		return nil
	}
	wb, err := c.After.grid()
	if err != nil {
		must(err)
		return nil
	}
	type column struct {
		sheet string
		col   int
	}
	filled := map[column][]int{}
	for sheet, cells := range c.run.Wrote().Sheets() {
		for row, col := range cells.All() {
			filled[column{sheet, col}] = append(filled[column{sheet, col}], row)
		}
	}
	var out []Fix
	for _, sh := range wb.Sheets {
		var cols []int
		for at := range filled {
			if at.sheet == strings.ToLower(sh.Name) {
				cols = append(cols, at.col)
			}
		}
		slices.Sort(cols)
		for _, col := range cols {
			rows := filled[column{strings.ToLower(sh.Name), col}]
			slices.Sort(rows)
			rows = slices.DeleteFunc(rows, func(r int) bool { x := sh.At(r, col); return x == nil || x.IsEmpty() })
			out = append(out, c.emptyIn(wb, sh, col, rows)...)
		}
	}
	return out
}

// emptyIn is leftEmpty for one column, of which rows were filled.
func (c *Change) emptyIn(wb *grid.Workbook, sh *grid.Sheet, col int, rows []int) (out []Fix) {
	// came tells whether a row is there that was not, with something in it.
	came := func(r int) bool {
		if r < 1 || r > sh.Rows() {
			return false
		}
		if x := sh.At(r, col); x != nil && !x.IsEmpty() {
			return false
		}
		if !slices.ContainsFunc(jotted(sh, r), func(at int) bool { return at != col }) {
			return false
		}
		was, ok := c.Way.From(Place{Sheet: sh.Name, Row: r, Col: col})
		return ok && c.along.brings(was)
	}
	text := func(r int) (string, bool) {
		x := sh.At(r, col)
		if x.Formula != "" {
			return "=" + formula.Unmarked(x.Formula), true
		}
		return "", false
	}
	alike := func(a, b int) bool { // the one is a copy of the other
		f, isFormula := text(a)
		g, other := text(b)
		if isFormula != other {
			return false
		}
		if isFormula {
			return formula.Unmarked(formula.Shift(f[1:], b-a, 0)) == g[1:]
		}
		x, y := c.After.cellAt(wb, sh, a, col), c.After.cellAt(wb, sh, b, col)
		return x.Kind == y.Kind && x.String() == y.String()
	}
	fill := func(from, to, by int) {
		what, ok := text(by)
		if ok {
			what = "=" + formula.Unmarked(formula.Shift(what[1:], from-by, 0))
		} else {
			what = c.After.cellAt(wb, sh, by, col).input()
		}
		ref := grid.FormatRef(sh.Name, grid.Range{R1: from, C1: col, R2: to, C2: col})
		cmd := Cmd("set", ref, what)
		if strings.HasPrefix(what, "-") {
			cmd = Cmd("set", "--", ref, what)
		}
		tried, err := c.After.Run(cmd)
		if err != nil {
			return
		}
		at := func(r int) Cell { return tried.After.Cell(Place{sh.Name, r, col}) }
		for r := from; r <= to; r++ {
			got, want := at(r), at(by)
			if strings.HasPrefix(what, "=") && got.Formula != "="+formula.Unmarked(formula.Shift(what[1:], r-from, 0)) ||
				!strings.HasPrefix(what, "=") && (got.Kind != want.Kind || got.String() != want.String()) {
				return
			}
		}
		is, when := "is", "its row came"
		if to > from {
			is, when = "are", "their rows came"
		}
		out = append(out, Fix{What: fmt.Sprintf("%s %s empty: %s after those beside were filled", ref, is, when), Commands: []Command{cmd}})
	}
	for i := 0; i+1 < len(rows); i++ {
		a, b := rows[i], rows[i+1]
		if !alike(a, b) {
			continue
		}
		if i == 0 { // those right above the first
			from := a
			for came(from - 1) {
				from--
			}
			if from < a {
				fill(from, a-1, a)
			}
		}
		from := 0
		for r := a + 1; r <= b; r++ {
			switch {
			case r < b && came(r):
				if from == 0 {
					from = r
				}
			case from > 0:
				fill(from, r-1, a)
				from = 0
			}
		}
		if i+2 == len(rows) { // and right below the last
			to := b
			for came(to + 1) {
				to++
			}
			if to > b {
				fill(b+1, to, b)
			}
		}
	}
	return out
}

// jotted lists the columns of a row that hold something.
func jotted(sh *grid.Sheet, r int) (cols []int) {
	for col := 1; col <= sh.RowLen(r); col++ {
		if x := sh.At(r, col); x != nil && !x.IsEmpty() {
			cols = append(cols, col)
		}
	}
	return cols
}

// input is what gives a cell the same, typed.
func (c Cell) input() string {
	if c.Kind == Number {
		return strconv.FormatFloat(c.Number, 'g', -1, 64)
	}
	return c.String()
}
