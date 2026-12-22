package xlsx

import (
	"fmt"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// What reads a list up to its last line and not the new ones after it: the
// formulas of every sheet, names, the lists of dropdowns, filters, charts.

// reader is a formula that reads a block to its last line, or from its first,
// and not the new ones.
type reader struct {
	sheet    string
	row, col int
	now      string // as it should be
	key      string
	head     bool   // it reads from the line after the new ones
	block    string // the cells of an array formula over several
}

// formulas finds the formulas, on any sheet, that read the lines a block had
// before the new ones and stop there: totals under it, look-ups and sums
// elsewhere.
func (f *finisher) formulas(blocks []addedBlock) {
	type grown struct {
		b     *addedBlock
		on    *sheetLines
		last  int  // the last new line that is one of the block's
		tail  bool // the block goes on after the line before the new ones
		under bool // or before the first
		found []reader
	}
	var gs []*grown
	rows, cols := map[int]bool{}, map[int]bool{} // where what reads them ends
	for i := range blocks {
		b := &blocks[i]
		now := f.now.sheet(b.sheet)
		if now == nil || b.from < 3 {
			continue
		}
		g := &grown{b: b, on: now, last: b.from - 1}
		for l := b.from; l <= b.to && !blankLine(now, b.cols, l, b.lo, b.hi) && !ends(now, b.cols, l, b.lo, b.hi); l++ {
			g.last = l
		}
		if g.last < b.from {
			continue
		}
		g.tail = !ends(now, b.cols, b.from-1, b.lo, b.hi)
		// Under a header, the lines there were come after the new ones.
		g.under = g.last == b.to && textAlone(now, b.cols, b.from-1, b.lo, b.hi) && !blankLine(now, b.cols, b.to+1, b.lo, b.hi)
		at := rows
		if b.cols {
			at = cols
		}
		if g.tail {
			at[b.from-1] = true
		}
		if g.under {
			for l := b.to + 2; !blankLine(now, b.cols, l-1, b.lo, b.hi); l++ {
				at[l-1] = true
			}
		}
		gs = append(gs, g)
	}
	if len(gs) == 0 {
		return
	}
	at := func(line int, across bool) bool {
		if across {
			return cols[line]
		}
		return rows[line]
	}
	for _, name := range f.now.names() {
		s := f.now.sheet(name)
		if s == nil {
			continue
		}
		s.eachFormula(at, func(row, col int, was, block string) {
			for _, g := range gs {
				if now, head, ok := f.regrown(g.b, g.on, s, row, col, was, g.last, g.tail, g.under); ok {
					key, _ := formula.Pattern(now, row, col)
					g.found = append(g.found, reader{s.name, row, col, formula.FromFile(now), key, head, block})
					return
				}
			}
		})
	}
	for _, g := range gs {
		f.sayReaders(g.b, g.last, g.found)
	}
}

// regrown is a formula with its ranges over a block's lines taken on to the
// new ones, where they are to be.
func (f *finisher) regrown(b *addedBlock, on, s *sheetLines, row, col int, was string, last int, tail, under bool) (now string, head, ok bool) {
	home := strings.EqualFold(s.name, b.sheet)
	own := row
	if b.cols {
		own = col
	}
	after := home && own > b.to && own <= b.to+2 // a total right under them
	moving, read := false, false
	now = formula.MapRanges(was, s.name, func(r formula.CellRange) grid.Range {
		from, to, p1, p2 := b.span(r.Range)
		if !strings.EqualFold(r.Sheet, b.sheet) || from >= to {
			return r.Range
		}
		atEnd := tail && to == b.from-1 && (after || f.firstOf(on, b, from))
		atHead := under && from == b.to+1 && !(home && own >= from && own <= to) &&
			(home && own > to || blankLine(on, b.cols, to+1, b.lo, b.hi) || ends(on, b.cols, to+1, b.lo, b.hi))
		if !atEnd && !atHead {
			return r.Range
		}
		head = head || atHead
		if p1 <= b.hi && p2 >= b.lo {
			for l := b.from; l <= last && !read; l++ {
				read = !blankLine(on, b.cols, l, max(p1, b.lo), min(p2, b.hi))
			}
		}
		if fixed := !b.cols && r.FixedRow || b.cols && r.FixedCol; !fixed {
			moving = true
		}
		out := r.Range
		switch {
		case atEnd && b.cols:
			out.C2 = last
		case atEnd:
			out.R2 = last
		case b.cols:
			out.C1 = b.from
		default:
			out.R1 = b.from
		}
		return out
	})
	if !read || now == was {
		return "", false, false
	}
	for _, r := range formula.Refs(now) {
		if (r.Sheet == "" && home || strings.EqualFold(r.Sheet, b.sheet) && home) && r.Range.Contains(row, col) {
			return "", false, false // it is one of the lines itself
		}
	}
	if moving && !after {
		// One of a run whose ends go along with it (a running total) reads as
		// far as it is to.
		key, _ := formula.Pattern(was, row, col)
		for _, step := range []int{-1, 1} {
			r, c := row+step, col
			if b.cols {
				r, c = row, col+step
			}
			if r < 1 || c < 1 {
				continue
			}
			if next := s.formulaAt(r, c); next != "" {
				if k, _ := formula.Pattern(next, r, c); k == key {
					return "", false, false
				}
			}
		}
	}
	return now, head, true
}

// firstOf tells whether a line is the first of a block's, or its header, not
// one amid them: what reads from there reads the list, not a part of it.
func (f *finisher) firstOf(s *sheetLines, b *addedBlock, line int) bool {
	return line <= 2 || blankLine(s, b.cols, line-1, b.lo, b.hi) || blankLine(s, b.cols, line-2, b.lo, b.hi) || textAlone(s, b.cols, line-1, b.lo, b.hi)
}

// formulasListed is how many formulas, filled along where they are one, a
// command writes.
const formulasListed = 60

func (f *finisher) sayReaders(b *addedBlock, last int, found []reader) {
	under := slices.ContainsFunc(found, func(r reader) bool { return r.head })
	cells := b.ref(b.from, last)
	reads := "up to " + b.name(b.from-1)
	if under {
		reads = "from " + b.name(b.to+1)
	}
	sort.SliceStable(found, func(i, j int) bool {
		x, y := found[i], found[j]
		return x.sheet < y.sheet || x.sheet == y.sheet && (x.row < y.row || x.row == y.row && x.col < y.col)
	})
	type run struct {
		grid.Range
		first reader
	}
	var runs []run
	n, near := 0, true
	for _, r := range found {
		if r.block != "" {
			f.Check = append(f.Check, fmt.Sprintf("%s is outside the array formula of %s (%s): enter it anew over them", cells, grid.QuoteSheet(r.sheet)+"!"+r.block, reads))
			continue
		}
		n++
		own := r.row
		if b.cols {
			own = r.col
		}
		near = near && strings.EqualFold(r.sheet, b.sheet) && own > b.to && (under || own <= b.to+2)
		if k := len(runs) - 1; k >= 0 && runs[k].first.sheet == r.sheet && runs[k].first.key == r.key && runs[k].R2 == r.row && runs[k].C2 == r.col-1 {
			runs[k].C2 = r.col
			continue
		}
		runs = append(runs, run{grid.Range{R1: r.row, C1: r.col, R2: r.row, C2: r.col}, r})
	}
	// Rows of the same cells under each other are one.
	var joined []run
	for _, r := range runs {
		k := slices.IndexFunc(joined, func(o run) bool {
			return o.first.sheet == r.first.sheet && o.first.key == r.first.key && o.C1 == r.C1 && o.C2 == r.C2 && o.R2 == r.R1-1
		})
		if k >= 0 {
			joined[k].R2 = r.R2
			continue
		}
		joined = append(joined, r)
	}
	if n == 0 {
		return
	}
	cmd := []string{"set", ""}
	var where []string
	for i, r := range joined {
		ref := grid.FormatRef(r.first.sheet, r.Range)
		if i < 3 {
			where = append(where, ref)
		}
		if i < formulasListed {
			cmd = append(cmd, ref, "="+r.first.now)
		}
	}
	what := ""
	switch {
	case near && n == 1:
		what = fmt.Sprintf("%s is outside the total after it (%s)", cells, reads)
	case near:
		what = fmt.Sprintf("%s is outside the totals after it (%s)", cells, reads)
	default:
		if len(joined) > 3 {
			where = append(where[:2], fmt.Sprintf("%d more", len(joined)-2))
		}
		it := "formula"
		if n > 1 {
			it = strconv.Itoa(n) + " formulas"
		}
		what = fmt.Sprintf("%s is outside the %s of %s (%s)", cells, it, strings.Join(where, ", "), reads)
	}
	if len(joined) > formulasListed {
		what += fmt.Sprintf("; the first %d", formulasListed)
	}
	f.Left = append(f.Left, Unfinished{What: what, Commands: [][]string{cmd}})
}

// reads finds what reads a list or a table up to its last line and not the
// new ones after it: names, the lists of dropdowns, charts.
func (f *finisher) reads(blocks []addedBlock) {
	type short struct {
		b    *addedBlock
		last int
		head bool // the new lines are before the first
	}
	meets := func(sheet string, r grid.Range) (short, bool) {
		for i := range blocks {
			b := &blocks[i]
			if !strings.EqualFold(b.sheet, sheet) {
				continue
			}
			now := f.now.sheet(b.sheet)
			lo, hi, c1, c2 := r.R1, r.R2, r.C1, r.C2
			if b.cols {
				lo, hi, c1, c2 = r.C1, r.C2, r.R1, r.R2
			}
			if c1 > b.hi || c2 < b.lo || hi-lo < 1 {
				continue
			}
			last := b.from - 1
			for l := b.from; l <= b.to && !blankLine(now, b.cols, l, c1, c2) && !ends(now, b.cols, l, b.lo, b.hi); l++ {
				last = l
			}
			if last < b.from {
				continue
			}
			if hi == b.from-1 && !ends(now, b.cols, hi, b.lo, b.hi) {
				return short{b: b, last: last}, true
			}
			if lo == b.to+1 && last == b.to && textAlone(now, b.cols, b.from-1, c1, c2) {
				return short{b: b, last: b.from, head: true}, true
			}
		}
		return short{}, false
	}
	grown := func(r grid.Range, s short) grid.Range {
		switch {
		case s.head && s.b.cols:
			r.C1 = s.last
		case s.head:
			r.R1 = s.last
		case s.b.cols:
			r.C2 = s.last
		default:
			r.R2 = s.last
		}
		return r
	}
	cells := func(s short) string {
		if s.head {
			return s.b.ref(s.b.from, s.b.to)
		}
		return s.b.ref(s.b.from, s.last)
	}
	read := map[string]bool{}
	for _, fe := range f.fs {
		if fe.Kind != FeatureName {
			continue
		}
		sheet, r, ok := chartArea(fe.What)
		if !ok {
			continue
		}
		s, ok := meets(sheet, r)
		if !ok {
			continue
		}
		cmd := []string{"name", "", grid.FormatRef(sheet, grown(r, s)), fe.Where}
		if fe.Sheet != "" {
			cmd = append(cmd, "--sheet", fe.Sheet)
		}
		f.Left = append(f.Left, Unfinished{What: fmt.Sprintf("%s is outside the name %s (%s)", cells(s), fe.Where, r), Commands: [][]string{cmd}})
	}
	for _, name := range f.now.names() {
		sl := f.now.sheet(name)
		if sl == nil {
			continue
		}
		for _, v := range validationsIn(string(sl.tail)) {
			if v.typ != "list" {
				continue
			}
			ref := v.formulas[0]
			if !strings.Contains(ref, "!") {
				ref = grid.QuoteSheet(name) + "!" + ref
			}
			sheet, r, ok := chartArea(ref)
			if !ok {
				continue
			}
			s, ok := meets(sheet, r)
			if !ok || v.x14 && read[v.where] {
				continue
			}
			read[v.where] = true
			u := Unfinished{What: fmt.Sprintf("%s is outside the list the dropdown of %s reads (%s)", cells(s), grid.QuoteSheet(name)+"!"+strings.ReplaceAll(v.where, " ", ","), grid.FormatRef(sheet, r))}
			for _, on := range sqrefRanges(v.where) {
				u.Commands = append(u.Commands, append([]string{"validate", "", grid.FormatRef(name, on), "list", "=" + ChartRef(sheet, grown(r, s))}, v.flags()...))
			}
			if len(u.Commands) <= 4 {
				f.Left = append(f.Left, u)
			}
		}
	}
	for _, fe := range f.fs {
		if fe.Kind != FeatureFilter {
			continue
		}
		r, err := grid.ParseRange(strings.ReplaceAll(fe.Where, "$", ""))
		if err != nil {
			continue
		}
		s, ok := meets(fe.Sheet, r)
		if !ok || s.b.cols || s.head {
			continue
		}
		what := fmt.Sprintf("%s is outside the filter (%s)", cells(s), r)
		if fe.What != "filter buttons" {
			// Another range would lose what it is filtered by.
			f.Check = append(f.Check, what+", which hides rows: filter again in Excel")
			continue
		}
		f.Left = append(f.Left, Unfinished{What: what, Commands: [][]string{{"view", "", fe.Sheet, "--filter", grown(r, s).String()}}})
	}
	for _, fe := range f.fs {
		if fe.Kind != FeatureChart {
			continue
		}
		for _, v := range fe.Series {
			sheet, r, ok := chartArea(v)
			if !ok {
				continue
			}
			s, ok := meets(sheet, r)
			if !ok {
				continue
			}
			at, chart := grid.QuoteSheet(fe.Sheet), "the chart on "+grid.QuoteSheet(fe.Sheet)
			if !fe.Chartsheet && fe.Where != "" {
				at += "!" + fe.Where
				chart = "the chart at " + at
			}
			to := strconv.Itoa(s.last)
			if s.b.cols {
				to = grid.ColName(s.last)
			}
			flag := "--through"
			if s.head {
				flag = "--from"
			}
			f.Left = append(f.Left, Unfinished{What: fmt.Sprintf("%s is outside %s (it reads %s)", cells(s), chart, grid.FormatRef(sheet, r)),
				Commands: [][]string{{"chart", "set", "", at, flag, to}}})
			break
		}
	}
}
