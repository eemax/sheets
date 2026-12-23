package xlsx

import (
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// A rule that goes by the row or column alone (=MOD(ROW()-2,2)=1, or
// =ISEVEN(ROW()), however it is spelled) shades a table's stripes. It says the
// same every few lines, whatever the cells hold, so it is worked out for those
// few and costs nothing on whole columns.

// lineTest is such a rule: the rest of rows*row + cols*col + plus divided by
// mod, compared with want.
type lineTest struct {
	rows, cols, plus, mod int
	op                    string
	want                  int
}

func (t *lineTest) holds(row, col int) bool {
	v := ((t.rows*row+t.cols*col+t.plus)%t.mod + t.mod) % t.mod
	switch t.op {
	case "=":
		return v == t.want
	case "<>":
		return v != t.want
	case "<":
		return v < t.want
	case "<=":
		return v <= t.want
	case ">":
		return v > t.want
	}
	return v >= t.want
}

// period is after how many rows, and columns, it says the same again.
func (t *lineTest) period() (rows, cols int) {
	rows, cols = 1, 1
	if t.rows%t.mod != 0 {
		rows = t.mod
	}
	if t.cols%t.mod != 0 {
		cols = t.mod
	}
	return rows, cols
}

// lineTestOf reads a formula written for cell (row, col); nil where it is not
// one of these.
func lineTestOf(f string, row, col int) *lineTest {
	p := &lineReader{s: strings.ToUpper(strings.TrimPrefix(strings.TrimSpace(f), "=")), row: row, col: col}
	t := p.test()
	if p.space(); p.bad || p.i != len(p.s) || t == nil || t.mod < 1 || t.mod > 1000 {
		return nil
	}
	return t
}

// linear is rows*row + cols*col + plus.
type linear struct{ rows, cols, plus int }

type lineReader struct {
	s        string
	i        int
	row, col int
	bad      bool
}

func (p *lineReader) space() {
	for p.i < len(p.s) && strings.IndexByte(" \t\r\n", p.s[p.i]) >= 0 {
		p.i++
	}
}

func (p *lineReader) take(word string) bool {
	p.space()
	if strings.HasPrefix(p.s[p.i:], word) {
		p.i += len(word)
		return true
	}
	return false
}

func (p *lineReader) need(word string) {
	if !p.take(word) {
		p.bad = true
	}
}

// test reads MOD(...)=0, 0=MOD(...), MOD(...) alone, ISODD(...) or
// ISEVEN(...), in brackets or not.
func (p *lineReader) test() *lineTest {
	at := p.i
	if p.take("(") {
		t := p.test()
		if p.take(")") && !p.bad && t != nil {
			if p.space(); p.i == len(p.s) || p.s[p.i] == ')' {
				return t
			}
		}
		p.i, p.bad = at, false // a bracket around one side
	}
	for word, want := range map[string]int{"ISODD(": 1, "ISEVEN(": 0} {
		if p.take(word) {
			e := p.sum()
			p.need(")")
			return &lineTest{e.rows, e.cols, e.plus, 2, "=", want}
		}
	}
	a, an, ok := p.side()
	if !ok {
		return nil
	}
	op := ""
	for _, o := range []string{"<=", ">=", "<>", "=", "<", ">"} {
		if p.take(o) {
			op = o
			break
		}
	}
	if op == "" {
		if a == nil {
			return nil
		}
		a.op, a.want = "<>", 0
		return a
	}
	b, bn, ok := p.side()
	switch {
	case !ok || (a == nil) == (b == nil):
		return nil
	case a != nil:
		a.op, a.want = op, bn
		return a
	}
	turned := map[string]string{"<": ">", ">": "<", "<=": ">=", ">=": "<="}
	if o, ok := turned[op]; ok {
		op = o
	}
	b.op, b.want = op, an
	return b
}

// side is one side of the comparison: a MOD, or a number.
func (p *lineReader) side() (t *lineTest, n int, ok bool) {
	at := p.i
	if p.take("(") {
		if t, n, ok = p.side(); ok && p.take(")") {
			return t, n, true
		}
		p.i = at
	}
	if p.take("MOD(") {
		e := p.sum()
		p.need(",")
		m := p.sum()
		p.need(")")
		if m.rows != 0 || m.cols != 0 || m.plus < 1 {
			p.bad = true
		}
		return &lineTest{rows: e.rows, cols: e.cols, plus: e.plus, mod: max(m.plus, 1)}, 0, !p.bad
	}
	e := p.sum()
	return nil, e.plus, !p.bad && e.rows == 0 && e.cols == 0
}

func (p *lineReader) sum() linear {
	e := p.part()
	for !p.bad {
		sign := 1
		if p.take("-") {
			sign = -1
		} else if !p.take("+") {
			break
		}
		x := p.part()
		e = linear{e.rows + sign*x.rows, e.cols + sign*x.cols, e.plus + sign*x.plus}
	}
	return e
}

func (p *lineReader) part() linear {
	switch {
	case p.take("("):
		e := p.sum()
		p.need(")")
		return e
	case p.take("-"):
		e := p.part()
		return linear{-e.rows, -e.cols, -e.plus}
	case p.take("ROW("):
		row, _, fixed, _, here := p.cell()
		switch {
		case here:
			return linear{rows: 1}
		case fixed:
			return linear{plus: row}
		}
		return linear{rows: 1, plus: row - p.row}
	case p.take("COLUMN("):
		_, col, _, fixed, here := p.cell()
		switch {
		case here:
			return linear{cols: 1}
		case fixed:
			return linear{plus: col}
		}
		return linear{cols: 1, plus: col - p.col}
	}
	p.space()
	at := p.i
	for p.i < len(p.s) && p.s[p.i] >= '0' && p.s[p.i] <= '9' {
		p.i++
	}
	n, err := strconv.Atoi(p.s[at:p.i])
	if err != nil || n > grid.MaxRows {
		p.bad = true
	}
	return linear{plus: n}
}

// cell reads what ROW and COLUMN are given, to the closing bracket: a cell,
// or nothing (here).
func (p *lineReader) cell() (row, col int, rowFixed, colFixed, here bool) {
	end := strings.IndexByte(p.s[p.i:], ')')
	if end < 0 {
		p.bad = true
		return
	}
	ref := strings.TrimSpace(p.s[p.i : p.i+end])
	p.i += end + 1
	if ref == "" {
		return 0, 0, false, false, true
	}
	colFixed = strings.HasPrefix(ref, "$")
	rowFixed = strings.Contains(ref[1:], "$")
	row, col, ok := grid.ParseCell(strings.ReplaceAll(ref, "$", ""))
	if !ok {
		p.bad = true
	}
	return row, col, rowFixed, colFixed, false
}
