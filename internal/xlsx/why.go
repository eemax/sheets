package xlsx

import (
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// WhyUnknown says why a formula's result cannot be known, in the words of
// CheckResult.Unknown, and which cell that comes from: the formula itself, or one it
// reads, however far. why is "" where the result is known, or there is no formula. A
// formula Excel does not allow has a reason, though the calculator gets a value for it.
//
// Of a workbook whose results were worked out already it is looked up. Else only the
// formulas this one stands on are gone through, unless they are many. wb is not
// changed; one caller at a time where its results are being worked out.
func WhyUnknown(wb *grid.Workbook, sheet string, row, col int) (why string, from CellAt) {
	s := wb.Sheet(sheet)
	if s == nil {
		return "", CellAt{}
	}
	cell := s.At(row, col)
	if cell == nil || cell.Formula == "" || !cell.Pending {
		return "", CellAt{}
	}
	c, _ := wb.Resolver.(*calc)
	if c == nil {
		c = &calc{wb: wb}
	}
	if !c.known.Load() {
		if few := standsOn(wb, s.Name, row, col); few != nil {
			c = few
		} else {
			c.once.Do(c.analyse)
		}
	}
	f := c.at[keyOf(sheet, row, col)]
	if f == nil {
		return "", CellAt{}
	}
	ok, why := c.j.holds(f)
	if ok {
		if why = notStored(wb, s, f, c.j); why == "" {
			return "", CellAt{}
		}
		return why, CellAt{f.sheet, f.row, f.col}
	}
	at := c.j.origin(f)
	why, deeper := RootReason(why)
	if i := strings.LastIndex(deeper, "!"); i >= 0 { // read where no edge tells (INDIRECT)
		if r, err := grid.ParseRange(deeper[i+1:]); err == nil {
			name := deeper[:i]
			if len(name) > 1 && name[0] == '\'' {
				name = strings.ReplaceAll(name[1:len(name)-1], "''", "'")
			}
			at = CellAt{Sheet: name, Row: r.R1, Col: r.C1}
		}
	}
	return why, at
}

// notStored says why check does not store a result the calculator has, as Excel
// may have another; "" where it does.
func notStored(wb *grid.Workbook, s *grid.Sheet, f *formulaAt, j *judge) string {
	if j.result(f).v.Kind == grid.Empty {
		return noValue
	}
	if formula.DepsOf(calcOf(f)).Between && StreamFrom() >= 0 && !needsFull(wb) {
		return unreadable
	}
	for _, a := range s.Arrays {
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
	v := j.cause[j.g.id[f]]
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
			for _, w := range j.g.edges[next[0]] {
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
	order := map[string]int{}
	for i, s := range wb.Sheets {
		order[s.Name] = i
	}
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
	slices.SortFunc(list, func(a, b *formulaAt) int {
		if a.sheet != b.sheet {
			return order[a.sheet] - order[b.sheet]
		}
		if a.row != b.row {
			return a.row - b.row
		}
		return a.col - b.col
	})
	c := &calc{wb: wb}
	c.over(list, rs)
	return c
}
