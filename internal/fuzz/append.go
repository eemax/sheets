package fuzz

import (
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// The model of `write Sheet --append`: which rows of the sheet it adds to, and
// what comes of it. The rows go below the bottom-most table of the sheet: an
// Excel table, or a block of cells that touch, with a header over data. Above
// its total row, and where anything stands lower on the sheet, rows are
// inserted for them. The formulas that read a whole column of the table take
// them in, and a column of formulas filled down is filled into them where the
// input leaves it empty.
//
// What is a header, a total and a block is worked out here, from what the
// agent guide and docs say, not with sheets' analysis of the sheet; where it
// takes a guess (a header with gaps, a title, a year for a label), the model
// gives up, and the edit is judged by the invariants that need no model.

// block is a table of a sheet: its cells with the header row, and whether its
// last row is a total.
type block struct {
	rg    grid.Range
	total bool
	excel *table
}

// body is a block's rows of data.
func (b block) body() grid.Range {
	rg := b.rg
	rg.R1++
	rg.R2 -= btoi(b.total)
	return rg
}

type verdict int

const (
	isNone verdict = iota
	isTable
	isUnclear
)

// tablesOn are the blocks of a sheet that are tables, by where they start, and
// those the model cannot tell of.
func (rc *reach) tablesOn(k string) (found []block, unclear []grid.Range) {
	var tables []*table
	for _, t := range rc.tables {
		if t.sheet == k {
			tables = append(tables, t)
		}
	}
	free := map[[2]int]bool{}
	for p := range rc.now[k] {
		free[p] = !slices.ContainsFunc(tables, func(t *table) bool { return t.rg.Contains(p[0], p[1]) })
	}
	var boxes []grid.Range
	for p, on := range free {
		if !on {
			continue
		}
		// The cells that touch it, at a corner too.
		box := grid.Range{R1: p[0], C1: p[1], R2: p[0], C2: p[1]}
		free[p] = false
		for todo := [][2]int{p}; len(todo) > 0; {
			q := todo[len(todo)-1]
			todo = todo[:len(todo)-1]
			box = grid.Range{R1: min(box.R1, q[0]), C1: min(box.C1, q[1]), R2: max(box.R2, q[0]), C2: max(box.C2, q[1])}
			for d := range 9 {
				if n := [2]int{q[0] + d/3 - 1, q[1] + d%3 - 1}; free[n] {
					free[n] = false
					todo = append(todo, n)
				}
			}
		}
		boxes = append(boxes, box)
	}
	// Those that overlap are one.
	for i := 0; i < len(boxes); i++ {
		for j := i + 1; j < len(boxes); j++ {
			if a, b := boxes[i], boxes[j]; !a.Intersect(b).Empty() {
				boxes[i] = grid.Range{R1: min(a.R1, b.R1), C1: min(a.C1, b.C1), R2: max(a.R2, b.R2), C2: max(a.C2, b.C2)}
				boxes = slices.Delete(boxes, j, j+1)
				i = -1
				break
			}
		}
	}
	add := func(rg grid.Range, t *table) {
		switch v, total := rc.headed(k, rg); {
		case v == isUnclear:
			unclear = append(unclear, rg)
		case v == isTable:
			found = append(found, block{rg, total || t != nil && t.totals > 0, t})
		}
	}
	for _, b := range boxes {
		add(b, nil)
	}
	for _, t := range tables {
		add(t.rg, t)
	}
	sort.Slice(found, func(i, j int) bool {
		a, b := found[i].rg, found[j].rg
		return a.R1 < b.R1 || a.R1 == b.R1 && a.C1 < b.C1
	})
	return found, unclear
}

// headed tells whether a block has a header over data, and a total row last.
func (rc *reach) headed(k string, rg grid.Range) (v verdict, total bool) {
	at := func(r, c int) content { return rc.now[k][[2]int{r, c}] }
	row := func(r int) (n int) {
		for c := rg.C1; c <= rg.C2; c++ {
			n += btoi(!at(r, c).empty())
		}
		return n
	}
	number := func(c content) bool { return c.kind == grid.Number || c.kind == grid.Bool }
	if rg.R1 == rg.R2 {
		return isNone, false
	}
	// Its first row is labels, over half of its columns or more.
	labels, named := map[string]bool{}, 0
	for c := rg.C1; c <= rg.C2; c++ {
		h := at(rg.R1, c)
		switch {
		case h.empty():
			continue
		case h.formula != "" || h.kind == grid.Bool:
			return isNone, false
		case h.kind != grid.Text || strings.TrimSpace(h.text) == "":
			return isUnclear, false // a year, say
		}
		named++
		labels[strings.ToLower(strings.TrimSpace(h.text))] = true
	}
	switch {
	case named == 1 && rg.Cols() > 1:
		return isUnclear, false // a title
	case named*2 < rg.Cols():
		return isNone, false
	}
	// Two rows of labels, or a header over data.
	under := false
	for c := rg.C1; c <= rg.C2; c++ {
		h := at(rg.R1+1, c)
		under = under || h.formula != "" || h.kind == grid.Bool
	}
	strong, again := false, false
	for r := rg.R1 + 1; r <= min(rg.R2, rg.R1+50); r++ {
		for c := rg.C1; c <= rg.C2; c++ {
			if at(rg.R1, c).empty() {
				continue
			}
			h := at(r, c)
			strong = strong || number(h)
			again = again || h.kind == grid.Text && strings.EqualFold(strings.TrimSpace(h.text), strings.TrimSpace(at(rg.R1, c).text))
		}
	}
	switch {
	case !under && rg.Cols() > 1 && len(labels) < row(rg.R1+1):
		return isUnclear, false
	case strong:
	case len(labels) < rg.Cols() || again || rg.R2-rg.R1 < 2:
		return isUnclear, false
	}
	// A section's heading over the data.
	if rg.R2-rg.R1 >= 2 && rg.Cols() > 1 && row(rg.R1+1) == 1 {
		return isUnclear, false
	}
	if rg.R2-rg.R1 < 2 {
		return isTable, false
	}
	sums, others := 0, 0
	first := true
	for c := rg.C1; c <= rg.C2; c++ {
		h := at(rg.R2, c)
		if h.empty() {
			continue
		}
		if first && h.formula == "" && h.kind == grid.Text && totalWord(h.text) {
			return isTable, true
		}
		first = false
		up := strings.ToUpper(h.formula)
		if strings.HasPrefix(up, "SUM(") || strings.HasPrefix(up, "SUBTOTAL(") {
			sums++
		} else if h.kind == grid.Number {
			others++
		}
	}
	return isTable, sums > 0 && others == 0
}

// totalWord tells whether a label begins as a total row's does.
func totalWord(s string) bool {
	words := strings.FieldsFunc(strings.ToLower(s), func(r rune) bool { return r != '-' && (r < 'a' || r > 'z') })
	if len(words) > 1 && words[0] == "grand" {
		words = words[1:]
	}
	return len(words) > 0 && slices.Contains([]string{"total", "totals", "sum", "subtotal", "sub-total"}, words[0]) &&
		!strings.ContainsAny(strings.TrimSpace(s)[:1], "0123456789(")
}

// appendsTo is the table rows added to a sheet go to, nil when it has none:
// the Excel table named, the one a cell given is in, the only one, or the only
// one that has all the names the rows begin with. known is false when the model
// cannot tell, which is where sheets may refuse too.
func (rc *reach) appendsTo(k string, named *table, at grid.Range, names []string) (b *block, known bool) {
	for p, c := range rc.now[k] {
		if c.unsure || rc.holds(k, p).unsure {
			return nil, false
		}
	}
	found, unclear := rc.tablesOn(k)
	cell := at.R1 > 0 && at.R1 == at.R2 && at.C1 == at.C2 // not a sheet alone, whose range is empty
	for i, f := range found {
		if named != nil && f.excel == named || named == nil && cell && f.rg.Contains(at.R1, at.C1) {
			return &found[i], true
		}
	}
	switch {
	case named != nil || cell || len(unclear) > 0:
		return nil, false
	case len(found) == 0:
		return nil, true
	case len(found) == 1:
		return &found[0], true
	}
	for i, f := range found {
		has := map[string]bool{}
		for c := f.rg.C1; c <= f.rg.C2; c++ {
			has[strings.ToLower(strings.TrimSpace(rc.now[k][[2]int{f.rg.R1, c}].text))] = true
		}
		if len(names) == 0 || slices.ContainsFunc(names, func(n string) bool { return n == "" || !has[n] }) {
			continue
		}
		if b != nil {
			return nil, false
		}
		b = &found[i]
	}
	return b, b != nil
}

// room is how rows from at on make room in a block: in its columns alone where
// what stands beside it would be parted; known is false where that hangs on
// what lies below, or sheets may refuse.
func (rc *reach) room(k string, b *block, at int) (alone, known bool) {
	var above, near, beside, below, own bool
	for p := range rc.now[k] {
		if blank, _ := rc.blank(k, p); blank {
			continue
		}
		if p[1] >= b.rg.C1 && p[1] <= b.rg.C2 {
			own = own || p[0] > b.rg.R2
			continue
		}
		above = above || p[0] >= b.rg.R1 && p[0] < at
		near = near || p[0] == at-1
		beside = beside || p[0] >= at && p[0] <= b.rg.R2
		below = below || p[0] >= at
	}
	for _, t := range rc.tables {
		if t.sheet == k && t != b.excel && t.rg.R2 >= at && (t.rg.C1 < b.rg.C1 || t.rg.C2 > b.rg.C2) {
			return false, false
		}
	}
	switch {
	case !below || !above && !beside:
		return false, true
	case own || !beside:
		return false, false
	}
	return true, true
}

// appendRows models `write Sheet --append` of the lines of a TSV.
func (m *model) appendRows(k string, named *table, at grid.Range, lines []string) {
	rc := m.r
	if rc == nil {
		m.why = "write --append, without the model of the reach"
		return
	}
	var rows [][]input.Value
	for _, line := range lines {
		var row []input.Value
		for _, text := range strings.Split(line, "\t") {
			row = append(row, input.Parse(text, false))
		}
		rows = append(rows, row)
	}
	var names []string
	for _, v := range rows[0] {
		names = append(names, strings.ToLower(strings.TrimSpace(v.Text)))
	}
	if slices.ContainsFunc(rows[0], func(v input.Value) bool { return v.Kind != grid.Text || v.Formula != "" }) {
		names = nil
	}
	b, known := rc.appendsTo(k, named, at, names)
	if !known {
		m.why = "write --append: which table the rows go to is a guess"
		return
	}
	used := rc.extent(k)
	first, left := 1, 1
	if used.R2 > 0 {
		first, left = used.R2+1, used.C1
	}
	end := used.R2 // the last row in use, in the table's columns
	var cols []int
	if b != nil {
		left, end = b.rg.C1, 0
		for p := range rc.now[k] {
			if blank, _ := rc.blank(k, p); !blank && p[1] >= b.rg.C1 && p[1] <= b.rg.C2 {
				end = max(end, p[0])
			}
		}
		first = end + 1
		// A first row of the table's labels says which columns the values are.
		named := map[string]int{}
		for c := b.rg.C1; c <= b.rg.C2; c++ {
			name := strings.ToLower(strings.TrimSpace(rc.now[k][[2]int{b.rg.R1, c}].text))
			if name == "" {
				continue
			}
			if named[name] != 0 {
				m.why = "write --append: two columns of one name"
				return
			}
			named[name] = c
		}
		text := !slices.ContainsFunc(rows[0], func(v input.Value) bool { return v.Kind != grid.Text || v.Formula != "" })
		for _, v := range rows[0] {
			if c := named[strings.ToLower(strings.TrimSpace(v.Text))]; text && c > 0 {
				cols = append(cols, c)
			}
		}
		switch {
		case len(cols) == 0:
		case len(cols) < len(rows[0]) || len(rows) == 1:
			m.why = "write --append: sheets is to refuse the header"
			return
		default:
			rows = rows[1:]
		}
	}
	if len(cols) == 0 {
		for _, row := range rows {
			for len(cols) < len(row) {
				cols = append(cols, left+len(cols))
			}
		}
	}
	for _, row := range rows {
		if len(row) > len(cols) {
			m.why = "write --append: sheets is to refuse more values than columns"
			return
		}
	}
	n := len(rows)
	if b != nil {
		body, inserted := b.body(), 0
		if b.total || b.rg.R2 < end {
			inserted = body.R2 + 1
			if b.total {
				for c := b.rg.C1; c <= used.C2; c++ {
					for _, r := range refsOf(rc.now[k][[2]int{b.rg.R2, c}].formula) {
						if g := r.span(); r.rng && g.R2 == body.R2 && (g.R1 != body.R1 || g.C1 < b.rg.C1 || g.C2 > b.rg.C2) {
							m.why = "write --append: a total of part of the column"
							return
						}
					}
				}
			}
			alone, known := rc.room(k, b, inserted)
			switch {
			case !known:
				m.why = "write --append: what moves is a guess"
				return
			case alone:
				for range n {
					m.band(k, b.rg.C1, b.rg.C2, inserted, 1)
				}
				if b.excel != nil && b.total {
					b.excel.rg.R2 += n
				}
			default:
				m.insertRows(k, inserted, n)
			}
			first = inserted
		} else if b.excel != nil {
			if over := first + n - 1 - body.R2; over > 0 {
				m.looks.grow(k, b.rg, over, func(r, c int) bool { return false })
			}
			m.looks.make(k, first, n)
		}
		// A chart's and a rule's ranges, and formulas over a whole column.
		grow := func(at, n int) {
			rc.xforms = append(rc.xforms, xform{kind: 'g', sheet: k, r1: body.R1, at: at, n: n, c1: b.rg.C1, c2: b.rg.C2})
		}
		over := n
		if first <= body.R2 { // it ends in empty rows, which these fill first
			if over = max(0, first+n-1-body.R2); over > 0 {
				grow(body.R2, over)
			}
			if first > body.R1 {
				grow(first-1, n)
			}
		} else {
			grow(body.R2, n)
		}
		if b.excel != nil && !b.total {
			b.excel.rg.R2 += over
		}
		if m.looks != nil {
			m.looks.below[k] = grid.Range{R1: first, C1: b.rg.C1, R2: first + n - 1, C2: b.rg.C2}
		}
	}
	given := map[[2]int]bool{}
	for i, row := range rows {
		for j, v := range row {
			p := [2]int{first + i, cols[j]}
			m.typeIn(k, p, v)
			given[p] = !v.IsEmpty()
		}
	}
	if b != nil {
		m.fillDown(k, *b, first, n, given)
		if m.looks != nil { // rows the table had, empty: what look they took from it is not modelled
			for r := first; r <= min(first+n-1, b.body().R2); r++ {
				for c := b.rg.C1; c <= b.rg.C2; c++ {
					m.looks.sheet(k).put(r, c, lookOf{unsure: true})
				}
			}
		}
	}
}

// insertRows is `rows insert`.
func (m *model) insertRows(k string, at, n int) {
	m.shift(k, false, at, 0, n)
	m.looks.insert(k, false, at, n)
	m.r.shift(k, false, at, 0, n)
	m.fillCalc(k, at, n)
}

// typeIn is a value typed in a cell.
func (m *model) typeIn(k string, p [2]int, v input.Value) {
	m.r.touch(k, grid.Range{R1: p[0], C1: p[1], R2: p[0], C2: p[1]})
	m.looks.set(m.r, k, p[0], p[1], v)
	m.r.wrote(k, p[0], p[1], v)
	m.put(k, p[0], p[1], v.Formula != "", marker(v.Formula))
}

// fillDown fills the columns of formulas of a block into the rows appended to
// it: an Excel table's calculated columns, and those whose last rows hold one
// formula filled down (three of the last five, or both of two).
func (m *model) fillDown(k string, b block, first, n int, given map[[2]int]bool) {
	body := b.body()
	plain := false
	for c := b.rg.C1; c <= b.rg.C2; c++ {
		f := m.r.was[k][[2]int{body.R2, c}].formula
		if b.excel != nil && b.excel.cols[c-b.rg.C1].calc != "" {
			f = b.excel.cols[c-b.rg.C1].calc
		} else {
			same := 0
			for r := body.R2; f != "" && r >= max(body.R1, body.R2-4); r-- {
				if g := m.r.was[k][[2]int{r, c}].formula; g != "" && relative(g, r, c) == relative(f, body.R2, c) {
					same++
				}
			}
			if same < 3 && !(same == 2 && body.Rows() == 2) {
				continue
			}
			if marker(f) != Plain {
				m.why = "write --append: an array formula filled down"
				return
			}
			plain = plain || b.excel == nil
		}
		for r := first; r < first+n; r++ {
			if p := [2]int{r, c}; !given[p] {
				m.typeIn(k, p, input.Value{Formula: f})
				put(m.r.filled, k, p, true)
			}
		}
	}
	if plain {
		m.r.blocks[k] = append(m.r.blocks[k], body)
	}
}

// Generated edits.

// appendEdit adds rows to a table of a sheet, plain or Excel's.
func (g *gen) appendEdit(e *Edit) {
	s, _ := g.pickTable()
	if s == nil || g.chance(0.5) {
		s = g.sheet()
	}
	k := strings.ToLower(s.Name)
	rc := newReach(g.wb)
	target := s.Name
	found, _ := rc.tablesOn(k)
	var b *block
	if len(found) > 0 {
		// Of several, one is named, as whoever adds rows is to.
		b = &found[g.rng.IntN(len(found))]
		switch {
		case b.excel != nil && g.wb.Sheet(b.excel.name) == nil && g.chance(0.7):
			target = b.excel.name
		case len(found) > 1:
			target = cell(s, b.rg.R1, b.rg.C1)
		}
	}
	width, last := used(s).Cols(), used(s).R2
	if b != nil {
		width, last = b.rg.Cols(), b.body().R2
	}
	width = min(width, 12)
	order := make([]int, width)
	for i := range order {
		order[i] = i
	}
	// A column of formulas is left out, most often, to be filled.
	fills := func(i int) bool { return b != nil && s.Get(last, b.rg.C1+i).Formula != "" }
	var lines []string
	if b != nil && g.chance(0.3) {
		// By the names of some of its columns, in any order.
		name := func(i int) string { return s.Get(b.rg.R1, b.rg.C1+i).Text }
		g.rng.Shuffle(width, func(i, j int) { order[i], order[j] = order[j], order[i] })
		order = slices.DeleteFunc(order, func(i int) bool { return name(i) == "" })
		order = order[:1+g.rng.IntN(len(order))]
		if some := slices.DeleteFunc(slices.Clone(order), fills); len(some) > 0 && g.chance(0.7) {
			order = some
		}
		var names []string
		for _, i := range order {
			names = append(names, name(i))
		}
		lines = append(lines, strings.Join(names, "\t"))
	} else if i := slices.IndexFunc(order, fills); i > 0 && g.chance(0.7) {
		order = order[:i]
	}
	for i := range 1 + g.rng.IntN(3) {
		var row []string
		for _, j := range order {
			v := g.rowValue(last + 1 + i)
			if fills(j) && g.chance(0.5) || !fills(j) && g.chance(0.05) {
				v = ""
			}
			row = append(row, v)
		}
		if line := strings.Join(row, "\t"); line != "" { // blank lines at the end are no rows
			lines = append(lines, line)
		} else {
			lines = append(lines, "5")
		}
	}
	e.Args, e.Stdin = []string{"write", FileArg, target, "--append", "--from", "tsv"}, strings.Join(lines, "\n")+"\n"
}

// belowEdit types rows right below a plain range with a header, as a person
// goes on with a list; false when the sheet has none.
func (g *gen) belowEdit(e *Edit) bool {
	rc := newReach(g.wb)
	type at struct {
		s *grid.Sheet
		b block
	}
	var all []at
	for _, s := range g.wb.Sheets {
		if g.wb.Sheet(s.Name) != s {
			continue
		}
		found, _ := rc.tablesOn(strings.ToLower(s.Name))
		for _, b := range found {
			if b.excel == nil && !b.total {
				all = append(all, at{s, b})
			}
		}
	}
	if len(all) == 0 {
		return false
	}
	a := pick(g, all)
	first, one := a.b.rg.R2+1, g.batch || g.chance(0.4)
	e.Args = []string{"set", FileArg}
	var b strings.Builder
	for r := first; r <= first+g.rng.IntN(3); r++ {
		var row []string
		for c := a.b.rg.C1; c <= min(a.b.rg.C2, a.b.rg.C1+11); c++ {
			v := g.rowValue(r)
			if g.chance(0.1) {
				v = ""
			} else if len(e.Args) < 12 {
				e.Args = append(e.Args, cell(a.s, r, c), v)
			}
			row = append(row, v)
		}
		if line := strings.Join(row, "\t"); line != "" { // blank lines at the end are no rows
			b.WriteString(line + "\n")
		}
	}
	if len(e.Args) == 2 {
		b.WriteString("5\n")
		one = false
	}
	if !one {
		e.Args, e.Stdin = []string{"write", FileArg, cell(a.s, first, a.b.rg.C1), "--from", "tsv"}, b.String()
	}
	return true
}
