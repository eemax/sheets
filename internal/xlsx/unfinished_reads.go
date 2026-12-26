package xlsx

import (
	"fmt"
	"regexp"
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
	misses   []miss // the new lines it does not read, by block
	block    string // the cells of an array formula over several
}

// miss is a block's new lines, from its first to last, that something that
// reads the block does not take in. With head they are before its first line.
type miss struct {
	b    *addedBlock
	last int
	head bool
}

func (m miss) cells() string { return m.b.ref(m.b.from, m.last) }

// reads tells how far what misses them reads.
func (m miss) reads() string {
	if m.head {
		return "from " + m.b.name(m.b.to+1)
	}
	return "up to " + m.b.name(m.b.from-1)
}

// missed names the lines of several blocks, each once.
func missed(ms []miss) string {
	var out []string
	for _, m := range ms {
		if c := m.cells(); !slices.Contains(out, c) {
			out = append(out, c)
		}
	}
	return strings.Join(out, " and ")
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
	// Which blocks something that ends, or begins, at a line may miss: a sort can leave
	// thousands of them, and a formula in every row.
	type edge struct {
		sheet      string
		cols, head bool
		line       int
	}
	edges := map[edge][]int{}
	for i, g := range gs {
		k := strings.ToLower(g.b.sheet)
		if g.tail {
			edges[edge{k, g.b.cols, false, g.b.from - 1}] = append(edges[edge{k, g.b.cols, false, g.b.from - 1}], i)
		}
		if g.under {
			edges[edge{k, g.b.cols, true, g.b.to + 1}] = append(edges[edge{k, g.b.cols, true, g.b.to + 1}], i)
		}
	}
	// next is the first block after the i-th that a formula, as it is by now, may miss, by
	// what regrown asks of a range: that is asked of few, for a running total stands in every
	// row and reads the rows of all blocks before it.
	next := func(i int, refs []formula.CellRange, s *sheetLines, row, col int, runs func(cols bool) bool) int {
		out := len(gs)
		for _, r := range refs {
			k := strings.ToLower(r.Sheet)
			for _, e := range [...]edge{{k, false, false, r.R2}, {k, false, true, r.R1}, {k, true, false, r.C2}, {k, true, true, r.C1}} {
				list := edges[e]
				at, _ := slices.BinarySearch(list, i+1)
				for ; at < len(list) && list[at] < out; at++ {
					b := gs[list[at]].b
					from, to, p1, p2 := b.span(r.Range)
					if from < to && p1 <= b.hi && p2 >= b.lo && (b.fixes(r) || b.totals(s, row, col) || !runs(b.cols)) {
						out = list[at]
						break
					}
				}
			}
		}
		return out
	}
	var found [][]reader // those that miss the same lines together
	groups := map[string]int{}
	for _, name := range f.now.names() {
		s := f.now.sheet(name)
		if s == nil {
			continue
		}
		s.eachFormula(at, func(row, col int, was, block string, array bool) {
			// One may read several blocks that grew, or one that grew both ways.
			r, group := reader{sheet: s.name, row: row, col: col, now: was, block: block}, ""
			refs := formula.RangesIn(was, s.name)
			var run [2]*bool // whether it runs along the rows, or the columns, once asked
			runs := func(cols bool) bool {
				at := &run[0]
				if cols {
					at = &run[1]
				}
				if *at == nil {
					is := s.runs(was, row, col, cols)
					*at = &is
				}
				return **at
			}
			for i := next(-1, refs, s, row, col, runs); i < len(gs); i = next(i, refs, s, row, col, runs) {
				g := gs[i]
				if now, head, ok := f.regrown(g.b, g.on, s, row, col, was, r.now, g.last, g.tail, g.under); ok {
					r.now, refs = now, formula.RangesIn(now, s.name)
					r.misses = append(r.misses, miss{g.b, g.last, head})
					group += fmt.Sprint(i, head, ";")
				}
			}
			if group == "" {
				return
			}
			r.key, _ = formula.Pattern(r.now, row, col)
			r.now = formula.ToEnter(formula.FromFile(r.now))
			if !array {
				r.now = f.typedPlain(s, r.now)
			}
			k, ok := groups[group]
			if !ok {
				k = len(found)
				groups[group] = k
				found = append(found, nil)
			}
			found[k] = append(found[k], r)
		})
	}
	for _, rs := range found {
		f.sayReaders(rs)
	}
}

// regrown is a formula with its ranges over a block's lines taken on to the
// new ones, where they are to be. was is it as the file has it, so far with
// what other blocks added.
func (f *finisher) regrown(b *addedBlock, on, s *sheetLines, row, col int, was, soFar string, last int, tail, under bool) (now string, head, ok bool) {
	home := strings.EqualFold(s.name, b.sheet)
	own := row
	if b.cols {
		own = col
	}
	after := b.totals(s, row, col)
	moving, read := false, false
	now = formula.MapRanges(soFar, s.name, func(r formula.CellRange) grid.Range {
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
		if !b.fixes(r) {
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
	if !read || now == soFar {
		return "", false, false
	}
	for _, r := range formula.Refs(now) {
		if (r.Sheet == "" && home || strings.EqualFold(r.Sheet, b.sheet) && home) && r.Range.Contains(row, col) {
			return "", false, false // it is one of the lines itself
		}
	}
	if moving && !after && s.runs(was, row, col, b.cols) {
		return "", false, false // it reads as far as it is to
	}
	return now, head, true
}

// fixes tells whether a range ends, across a block's lines, where its $ holds it.
func (b *addedBlock) fixes(r formula.CellRange) bool {
	return !b.cols && r.FixedRow || b.cols && r.FixedCol
}

// totals tells whether a cell stands right under a block's new lines, as its total does.
func (b *addedBlock) totals(s *sheetLines, row, col int) bool {
	own := row
	if b.cols {
		own = col
	}
	return own > b.to && own <= b.to+2 && strings.EqualFold(s.name, b.sheet)
}

// runs tells whether a formula is one of a run whose ends go along with it (a running total),
// down its column or, with cols, along its row.
func (s *sheetLines) runs(was string, row, col int, cols bool) bool {
	key, _ := formula.Pattern(was, row, col)
	for _, step := range []int{-1, 1} {
		r, c := row+step, col
		if cols {
			r, c = row, col+step
		}
		if r < 1 || c < 1 {
			continue
		}
		if next := s.formulaAt(r, c); next != "" {
			if k, _ := formula.Pattern(next, r, c); k == key {
				return true
			}
		}
	}
	return false
}

// firstOf tells whether a line is the first of a block's, or its header, not
// one amid them: what reads from there reads the list, not a part of it.
func (f *finisher) firstOf(s *sheetLines, b *addedBlock, line int) bool {
	return line <= 2 || blankLine(s, b.cols, line-1, b.lo, b.hi) || blankLine(s, b.cols, line-2, b.lo, b.hi) || textAlone(s, b.cols, line-1, b.lo, b.hi)
}

// fixedRef tells whether a reference is written with $ throughout, and so
// reads the same cells from wherever it is used.
func fixedRef(ref string) bool { return fixedCells.MatchString(ref[strings.LastIndex(ref, "!")+1:]) }

var fixedCells = regexp.MustCompile(`(?i)^\$[A-Z]+\$\d+(?::\$[A-Z]+\$\d+)?$`)

// formulasListed is how many formulas, filled along where they are one, a
// command writes.
const formulasListed = 60

// sayReaders names formulas that miss the same lines, with one command.
func (f *finisher) sayReaders(found []reader) {
	misses := found[0].misses
	b, under := misses[0].b, misses[0].head
	cells, reads := missed(misses), misses[0].reads()
	for _, m := range misses[1:] {
		if r := m.reads(); !strings.Contains(reads, r) {
			reads += " and " + r
		}
	}
	are := "is"
	if len(misses) > 1 {
		are = "are"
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
	n, near := 0, len(misses) == 1
	var alone []reader // not an array's
	for _, r := range found {
		if r.block != "" {
			f.Check = append(f.Check, fmt.Sprintf("%s %s outside the array formula of %s (%s): enter it anew over them", cells, are, grid.QuoteSheet(r.sheet)+"!"+r.block, reads))
			continue
		}
		alone = append(alone, r)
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
		what = fmt.Sprintf("%s %s outside the %s of %s (%s)", cells, are, it, strings.Join(where, ", "), reads)
	}
	if len(joined) > formulasListed {
		what += fmt.Sprintf("; the first %d", formulasListed)
	}
	// Where one does harm the others of another form may not.
	var forms []string
	for _, r := range alone {
		if !slices.Contains(forms, r.key) {
			forms = append(forms, r.key)
		}
	}
	u := Unfinished{What: what, Commands: [][]string{cmd}}
	if len(forms) == 1 || len(forms) > formsTried {
		f.give(u)
		return
	}
	if f.harm(u.Commands) == "" {
		f.Left = append(f.Left, u)
		return
	}
	var good, bad []reader
	for _, form := range forms {
		cmd := []string{"set", ""}
		for i, r := range joined {
			if r.first.key == form && i < formulasListed {
				cmd = append(cmd, grid.FormatRef(r.first.sheet, r.Range), "="+r.first.now)
			}
		}
		harms := f.harm([][]string{cmd}) != ""
		for _, r := range alone {
			switch {
			case r.key == form && harms:
				bad = append(bad, r)
			case r.key == form:
				good = append(good, r)
			}
		}
	}
	for _, rs := range [][]reader{good, bad} {
		switch {
		case len(rs) == 0:
		case len(rs) < len(alone):
			f.sayReaders(rs)
		default: // each does harm, or only all of them do
			f.give(u)
		}
	}
}

// formsTried is how many forms of formula one line's are tried apart by.
const formsTried = 6

// reads finds what reads a list or a table up to its last line and not the
// new ones after it: names, the lists of dropdowns, charts.
func (f *finisher) reads(blocks []addedBlock) {
	// meets gives a range with the new lines of every block it reads and stops
	// before; with rows, only new last rows.
	meets := func(sheet string, r grid.Range, rows bool) (grid.Range, []miss) {
		var out []miss
		for i := range blocks {
			b := &blocks[i]
			if !strings.EqualFold(b.sheet, sheet) || rows && b.cols {
				continue
			}
			now := f.now.sheet(b.sheet)
			lo, hi, c1, c2 := b.span(r)
			if c1 > b.hi || c2 < b.lo || hi-lo < 1 {
				continue
			}
			last := b.from - 1
			for l := b.from; l <= b.to && !blankLine(now, b.cols, l, c1, c2) && !ends(now, b.cols, l, b.lo, b.hi); l++ {
				last = l
			}
			switch {
			case last < b.from:
			case hi == b.from-1 && !ends(now, b.cols, hi, b.lo, b.hi):
				if b.cols {
					r.C2 = last
				} else {
					r.R2 = last
				}
				out = append(out, miss{b, last, false})
			case !rows && lo == b.to+1 && last == b.to && textAlone(now, b.cols, b.from-1, c1, c2):
				if b.cols {
					r.C1 = b.from
				} else {
					r.R1 = b.from
				}
				out = append(out, miss{b, last, true})
			}
		}
		return r, out
	}
	outside := func(ms []miss) string {
		if len(ms) > 1 {
			return missed(ms) + " are outside"
		}
		return missed(ms) + " is outside"
	}
	read := map[string]bool{}
	var grown []Unfinished
	for _, fe := range f.fs {
		if fe.Kind != FeatureName {
			continue
		}
		sheet, r, ok := chartArea(fe.What)
		if !ok {
			continue
		}
		now, ms := meets(sheet, r, false)
		if len(ms) == 0 {
			continue
		}
		cmd := []string{"name", "", grid.FormatRef(sheet, now), fe.Where}
		if fe.Sheet != "" {
			cmd = append(cmd, "--sheet", fe.Sheet)
		}
		what := fmt.Sprintf("%s the name %s (%s)", outside(ms), fe.Where, r)
		if !fixedRef(fe.What) {
			f.Check = append(f.Check, what+", which is written without $: what it reads hangs on the cell that uses it")
			continue
		}
		grown = append(grown, Unfinished{What: what, Commands: [][]string{cmd}})
	}
	f.giveNames(grown)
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
			now, ms := meets(sheet, r, false)
			if len(ms) == 0 || v.x14 && read[v.where] {
				continue
			}
			read[v.where] = true
			u := Unfinished{What: fmt.Sprintf("%s the list the dropdown of %s reads (%s)", outside(ms), grid.QuoteSheet(name)+"!"+strings.ReplaceAll(v.where, " ", ","), grid.FormatRef(sheet, r))}
			if !fixedRef(ref) {
				f.Check = append(f.Check, u.What+", which is written without $: each of its cells reads another")
				continue
			}
			if on := sqrefRanges(v.where); len(on) > 0 {
				u.Commands = [][]string{{"validate", "", grid.FormatRef(name, on[0]), "--source", "=" + ChartRef(sheet, now)}}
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
		now, ms := meets(fe.Sheet, r, true)
		if len(ms) == 0 {
			continue
		}
		what := fmt.Sprintf("%s the filter (%s)", outside(ms), r)
		if fe.What != "filter buttons" {
			// Applied again it takes in what stands right below it, as in Excel.
			f.Left = append(f.Left, Unfinished{What: what, Commands: [][]string{{"filter", "", bareSheet(fe.Sheet), "--reapply"}}})
			continue
		}
		f.Left = append(f.Left, Unfinished{What: what, Commands: [][]string{{"view", "", bareSheet(fe.Sheet), "--filter", now.String()}}})
	}
	for _, fe := range f.fs {
		if fe.Kind != FeatureChart {
			continue
		}
		var ms []miss // of all series, each block once
		var values, was []string
		rowsEven, colsEven, plain := true, true, true // all begin and end on the same lines of one sheet
		first, on := grid.Range{}, ""
		for _, v := range fe.Series {
			sheet, r, ok := chartArea(v)
			if !ok {
				plain = false
				continue
			}
			now, more := meets(sheet, r, false)
			if ref := grid.FormatRef(sheet, now); strings.ContainsAny(ref, `,"`) {
				values = append(values, `"`+strings.ReplaceAll(ref, `"`, `""`)+`"`) // the flag takes several, by commas
			} else {
				values = append(values, ref)
			}
			if on == "" {
				first, on = r, sheet
			}
			rowsEven = rowsEven && strings.EqualFold(sheet, on) && r.R1 == first.R1 && r.R2 == first.R2
			colsEven = colsEven && strings.EqualFold(sheet, on) && r.C1 == first.C1 && r.C2 == first.C2
			if len(more) > 0 {
				was = append(was, grid.FormatRef(sheet, r))
			}
			for _, m := range more {
				if !slices.Contains(ms, m) {
					ms = append(ms, m)
				}
			}
		}
		if len(ms) == 0 {
			continue
		}
		at, chart := grid.QuoteSheet(fe.Sheet), "the chart on "+grid.QuoteSheet(fe.Sheet)
		if !fe.Chartsheet && fe.Where != "" {
			at += "!" + fe.Where
			chart = "the chart at " + at
		}
		what := fmt.Sprintf("%s %s (it reads %s)", outside(ms), chart, strings.Join(was, ", "))
		if fe.Grouped || slices.ContainsFunc(f.fs, func(o Feature) bool {
			return o.Kind == FeatureChart && o.Sheet == fe.Sheet && o.Where == fe.Where && !slices.Equal(o.Series, fe.Series)
		}) {
			f.Check = append(f.Check, what+", which is one of several drawings there: give it its data in Excel")
			continue
		}
		if len(ms) == 1 && len(was) == len(values) && (ms[0].b.cols && colsEven || !ms[0].b.cols && rowsEven) {
			m := ms[0]
			flag, line := "--through", m.last
			if m.head {
				flag, line = "--from", m.b.from
			}
			to := strconv.Itoa(line)
			if m.b.cols {
				to = grid.ColName(line)
			}
			f.Left = append(f.Left, Unfinished{What: fmt.Sprintf("%s %s (it reads %s)", outside(ms), chart, was[0]),
				Commands: [][]string{{"chart", "set", "", at, flag, to}}})
			continue
		}
		// Its series end on different lines: each is given its own.
		if !plain {
			f.Check = append(f.Check, what+", which has series that are no plain range too: give it its data in Excel")
			continue
		}
		cmd := []string{"chart", "set", "", at}
		for _, v := range values {
			cmd = append(cmd, "--y", v)
		}
		f.Left = append(f.Left, Unfinished{What: what, Commands: [][]string{cmd}})
	}
}

// bareSheet is a sheet's name as a word of its own: quoted where it would be
// taken for a flag.
func bareSheet(name string) string {
	if strings.HasPrefix(name, "-") {
		return grid.QuoteSheet(name)
	}
	return name
}
