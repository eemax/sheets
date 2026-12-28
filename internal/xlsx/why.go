package xlsx

import (
	"cmp"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// WhyUnknown says why a formula's result cannot be known, in the words of
// CheckResult.Unknown, and which cell that comes from: the formula itself, or one it
// reads, however far. why is "" where the result is known, or there is no formula. A
// formula Excel does not allow has a reason, though the calculator gets a value for it.
//
// Of a workbook whose results were worked out already it is looked up. Else only the
// formulas this one stands on are gone through; where they are many, up to the first
// that is unknown, if the workbook is known to have no circular reference (acyclic, which works
// that out where told to; nil: it cannot be asked). wb is not changed; one caller at a time where its results are
// being worked out.
func WhyUnknown(wb *grid.Workbook, sheet string, row, col int, acyclic func(work bool) bool) (why string, from CellAt) {
	s := wb.Sheet(sheet)
	if s == nil {
		return "", CellAt{}
	}
	if _, ok := s.WhatIfAt(row, col); ok && s.Get(row, col).Pending {
		return whatIfNote, CellAt{s.Name, row, col}
	}
	cell := s.At(row, col)
	if cell != nil && cell.Pending && cell.Formula == "" {
		if a, ok := s.ArrayAt(row, col); ok && (a.R1 != row || a.C1 != col) {
			return WhyUnknown(wb, sheet, a.R1, a.C1, acyclic)
		}
	}
	if cell == nil || cell.Formula == "" || !cell.Pending {
		return "", CellAt{}
	}
	c, _ := wb.Resolver.(*calc)
	if c == nil {
		c = &calc{wb: wb}
	}
	defer func(own *calc) {
		if f := fault.Of(recover()); f != nil {
			if !fault.Ended(f) {
				own.afresh()
			}
			panic(f)
		}
	}(c)
	fault.At("why a result is unknown")
	at := keyOf(sheet, row, col)
	if !c.known.Load() {
		var few *calc
		first := func(work bool) bool {
			if acyclic == nil || !acyclic(work) {
				return false
			}
			if c, k := firstUnknown(wb, s.Name, row, col); c != nil {
				few, at = c, k
			}
			return true
		}
		if !first(false) {
			if few = standsOn(wb, s.Name, row, col); few == nil {
				first(true)
			}
		}
		if few != nil {
			c = few
		} else {
			c.once.Do(c.analyse)
		}
	}
	return c.why(wb, s, at)
}

// why is WhyUnknown over the formulas c knows.
func (c *calc) why(wb *grid.Workbook, s *grid.Sheet, at cellKey) (why string, from CellAt) {
	f := c.at[at]
	if f == nil {
		return "", CellAt{}
	}
	ok, why := c.ask(f)
	if ok {
		if why = notStored(wb, s, f, c.j); why == "" {
			return "", CellAt{}
		}
		return why, CellAt{f.sheet, f.row, f.col}
	}
	if why == engine.OutOfTime { // it was not looked at: what it reads may be known
		return why, CellAt{f.sheet, f.row, f.col}
	}
	src := c.j.origin(f)
	why, deeper := RootReason(why)
	if i := strings.LastIndex(deeper, "!"); i >= 0 { // read where no edge tells (INDIRECT)
		if r, err := grid.ParseRange(deeper[i+1:]); err == nil {
			name := deeper[:i]
			if len(name) > 1 && name[0] == '\'' {
				name = strings.ReplaceAll(name[1:len(name)-1], "''", "'")
			}
			src = CellAt{Sheet: name, Row: r.R1, Col: r.C1}
		}
	}
	return why, src
}

// notStored says why check does not store a result the calculator has, as Excel
// may have another; "" where it does.
func notStored(wb *grid.Workbook, s *grid.Sheet, f *formulaAt, j *judge) string {
	if j.result(f).v.Kind == grid.Empty {
		return noValue
	}
	if a, in := s.ArrayAt(f.row, f.col); in {
		switch rg, legacy := legacyArray(s, a.R1, a.C1); {
		case !legacy || !rg.Contains(f.row, f.col) || rg.Rows()*rg.Cols() < 2:
		case rg.R1 != f.row || rg.C1 != f.col:
			return withinArray
		default:
			for r := rg.R1; r <= min(rg.R2, s.Rows()); r++ {
				for c := rg.C1; c <= rg.C2; c++ {
					if x := s.At(r, c); x != nil && x.Formula != "" && (r != f.row || c != f.col) {
						return holdsFormula(grid.CellName(r, c))
					}
				}
			}
		}
	}
	return ""
}

// Why check stores no result for a formula whose inputs are all known.
const (
	noValue     = "the sheets calculator gets no value for it"
	unreadable  = "its references cannot be read off it"
	withinArray = "it lies inside another cell's array formula (entered with Ctrl+Shift+Enter), which Excel does not allow"
)

func holdsFormula(cell string) string {
	return "an array formula over several cells, one of which (" + cell + ") holds a formula of its own, which Excel does not allow"
}

// origin is the formula that has f's result unknown: f itself, or one it reads.
func (j *judge) origin(f *formulaAt) CellAt {
	i, _ := j.g.idOf(f)
	v := j.cause[i]
	if g := j.g.fs[v]; j.cycle[g] && !slices.Contains(j.members, g) {
		// It reads a circular reference: the first formula in one.
		in := make(map[*formulaAt]bool, len(j.members))
		for _, m := range j.members {
			in[m] = true
		}
		seen := map[int32]bool{v: true}
		for next := []int32{v}; len(next) > 0; next = next[1:] {
			if int(next[0]) < j.g.n && in[j.g.fs[next[0]]] {
				v = next[0]
				break
			}
			for _, w := range j.g.next(next[0]) {
				if !seen[w] {
					seen[w] = true
					next = append(next, w)
				}
			}
		}
	}
	g := j.g.fs[v]
	return CellAt{Sheet: g.sheet, Row: g.row, Col: g.col}
}

// RootReason is why a result is unknown at its source: "it reads X, whose result
// is unknown here (why)" gives why, and X. from is "" for a reason of its own.
func RootReason(why string) (root, from string) {
	const reads, mark = "it reads ", ", whose result is unknown here ("
	for strings.HasPrefix(why, reads) {
		i := strings.Index(why, mark)
		if i < 0 {
			break
		}
		// The parenthesis that closes the one the mark opens.
		inner, depth, end := why[i+len(mark):], 1, -1
		for k, r := range inner {
			switch r {
			case '(':
				depth++
			case ')':
				depth--
			}
			if depth == 0 {
				end = k
				break
			}
		}
		if end < 0 {
			break
		}
		why, from = inner[:end], why[len(reads):i]
	}
	return why, from
}

// A formula that stands on no more than so many others, and so many cells, is
// judged with those alone.
const (
	fewFormulas = 3000
	fewRead     = 60000
)

// standsOn is the calculator over one formula and all it stands on; nil where
// they are many, or only computing tells which they are.
func standsOn(wb *grid.Workbook, sheet string, row, col int) *calc {
	rs := wbResolver(wb)
	var list []*formulaAt
	seen := map[cellKey]bool{}
	add := func(s *grid.Sheet, r, c int) {
		if cell := s.At(r, c); cell != nil && cell.Formula != "" {
			if k := keyOf(s.Name, r, c); !seen[k] {
				seen[k] = true
				list = append(list, formulaCell(s.Name, r, c, cell))
			}
		}
	}
	add(wb.Sheet(sheet), row, col)
	cells, used := 0, map[*grid.Sheet]grid.Range{}
	for i := 0; i < len(list); i++ {
		if i > fewFormulas {
			return nil
		}
		f := list[i]
		f.calc = rs.calcText(f)
		reads := rs.read(f, f.calc, formula.DepsOf(f.calc))
		if !reads.whole {
			return nil
		}
		for _, ref := range reads.values {
			s := wb.Sheet(ref.Sheet)
			if s == nil {
				continue
			}
			for _, a := range s.Arrays { // whose results stand there
				if !a.Intersect(ref.Range).Empty() {
					add(s, a.R1, a.C1)
				}
			}
			if ref.Range.R1 == ref.Range.R2 && ref.Range.C1 == ref.Range.C2 {
				add(s, ref.Range.R1, ref.Range.C1)
				continue
			}
			end, ok := used[s]
			if !ok {
				end = s.Used() // it goes through the rows
				used[s] = end
			}
			at := ref.Range.Intersect(end)
			if at.Empty() {
				continue
			}
			if cells += at.Rows() * at.Cols(); cells > fewRead {
				return nil
			}
			for r := at.R1; r <= at.R2; r++ {
				for c := at.C1; c <= at.C2; c++ {
					add(s, r, c)
				}
			}
		}
	}
	return overFew(wb, list, rs)
}

// overFew is the calculator over some formulas, and nothing they read left out.
func overFew(wb *grid.Workbook, list []*formulaAt, rs *resolver) *calc {
	order := map[string]int{}
	for i, s := range wb.Sheets {
		order[s.Name] = i
	}
	slices.SortFunc(list, func(a, b *formulaAt) int {
		return cmp.Or(order[a.sheet]-order[b.sheet], a.row-b.row, a.col-b.col)
	})
	c := &calc{wb: wb}
	c.over(list, rs)
	if own, _ := wb.Resolver.(*calc); own != nil {
		c.clock = own.clockOf() // the workbook's questions share their time
	}
	return c
}

// firstUnknown finds the formula that has a result unknown as the judge does (see
// judge.node), without going through all that result stands on: what a formula reads
// before itself, in the same order, up to the first that is unknown. c is the calculator
// over the formulas gone through, and at the cell to ask it of; nil where none was found
// within what may be gone through. Of formulas in a circle the judge says so before
// anything else: there must be none in the workbook.
func firstUnknown(wb *grid.Workbook, sheet string, row, col int) (c *calc, at cellKey) {
	rs := wbResolver(wb)
	if len(rs.tablesOf) > 0 || rs.precision {
		return nil, cellKey{}
	}
	type frame struct {
		f    *formulaAt
		refs []formula.Ref
		next grid.Range // the cells of refs[0] still to look at: C1 at R1, then the columns after
		top  int        // where each column begins; 0: refs[0] is not begun
	}
	var stack []*frame
	var done []*formulaAt // in the order the judge is done with them
	const working, finished = 1, 2
	state := map[cellKey]int8{}
	used := map[*grid.Sheet]grid.Range{}
	cells := 0

	// enter begins with a formula; stop when no more may be gone through, or it is
	// unknown whatever it reads, which found then is.
	var found *formulaAt
	enter := func(s *grid.Sheet, r, c int) (stop bool) {
		k := keyOf(s.Name, r, c)
		switch state[k] {
		case working:
			return true // a circle after all
		case finished:
			return false
		}
		if len(state) > fewFormulas {
			return true
		}
		f := formulaCell(s.Name, r, c, s.At(r, c))
		f.calc = rs.calcText(f)
		ok, _ := computable(f.calc, rs, f.sheet)
		if !ok && !f.pending && freezable(f.stored) { // it is taken at what Excel stored
			state[k] = finished
			done = append(done, f)
			return false
		}
		if !ok || f.unprefixed {
			found = f
			return true
		}
		reads := rs.read(f, f.calc, formula.DepsOf(f.calc))
		if !reads.whole {
			return true
		}
		state[k] = working
		stack = append(stack, &frame{f: f, refs: reads.values})
		return false
	}
	// shows is the formula whose result a cell shows: its own, or an array's.
	shows := func(s *grid.Sheet, r, c int) (row, col int, ok bool) {
		if x := s.At(r, c); x != nil && x.Formula != "" {
			return r, c, true
		}
		if a, in := s.ArrayAt(r, c); in && a.Rows()*a.Cols() > 1 {
			if x := s.At(a.R1, a.C1); x != nil && x.Formula != "" {
				return a.R1, a.C1, true
			}
		}
		return 0, 0, false
	}
	stop := enter(wb.Sheet(sheet), row, col)
	for !stop && len(stack) > 0 {
		fr := stack[len(stack)-1]
		if len(fr.refs) == 0 {
			state[keyOf(fr.f.sheet, fr.f.row, fr.f.col)] = finished
			done = append(done, fr.f)
			stack = stack[:len(stack)-1]
			continue
		}
		s := wb.Sheet(fr.refs[0].Sheet)
		if s == nil {
			fr.refs = fr.refs[1:]
			continue
		}
		if fr.top == 0 {
			end, ok := used[s]
			if !ok {
				end = grid.Range{R1: 1, C1: 1, R2: max(1, s.Rows()), C2: grid.MaxCols}
				for _, a := range s.Arrays {
					end = end.Union(a)
				}
				used[s] = end
			}
			if at := fr.refs[0].Range; at.C2-at.C1 > 100 && end.C2 == grid.MaxCols { // it goes through the rows
				end.C2 = max(1, s.Used().C2)
				for _, a := range s.Arrays {
					end = end.Union(a)
				}
				used[s] = end
			}
			if fr.next = fr.refs[0].Range.Intersect(end); fr.next.Empty() {
				fr.refs = fr.refs[1:]
				continue
			}
			fr.top = fr.next.R1
		}
		n := &fr.next
		if n.R1 > n.R2 {
			n.R1, n.C1 = fr.top, n.C1+1
		}
		if n.C1 > n.C2 {
			fr.refs, fr.top = fr.refs[1:], 0
			continue
		}
		if cells++; cells > fewRead {
			break
		}
		r, c, ok := shows(s, n.R1, n.C1)
		n.R1++
		if ok {
			stop = enter(s, r, c)
		}
	}
	// Those gone through read nothing else: the judge can tell of them, and the first it
	// does not hold for is the one. The one found comes after them.
	list := slices.Clone(done)
	if found != nil {
		list = append(list, found)
	}
	if len(list) == 0 {
		return nil, cellKey{}
	}
	c = overFew(wb, slices.Clone(list), rs)
	for _, f := range list {
		if ok, _ := c.ask(f); !ok {
			return c, keyOf(f.sheet, f.row, f.col)
		}
	}
	if len(stack) == 0 && !stop {
		return c, keyOf(sheet, row, col) // all of them are known
	}
	return nil, cellKey{}
}

// Acyclic tells whether the workbook's formulas are known to have no circular
// reference, and to read no other workbook. work: it is worked out where nothing knows
// it yet, which the next typed cell needs too.
func (st *State) Acyclic(work bool) bool {
	r := st.told()
	if r == nil && !work {
		return false
	}
	if r == nil {
		var err error
		if r, err = st.readsNow(); err != nil {
			return false
		}
	}
	return r.acyclic && !r.linked && !r.outside
}
