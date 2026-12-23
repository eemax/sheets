package sheets

import (
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// What stands beside rows that were sorted or added, in a column that held
// something there. A Way says where cells went, and there those that held
// something stayed. The empty ones between them went nowhere either, but what a
// command puts in one later may be of the row, as in a column that was all empty.
// So a command may be led by either of two ways: the one the cells went, and the
// broad one, on which all of those rows went whole. Which, the rule for all words
// of commands says (internal/cli/beside.go).

func (s step) held() [][3]int {
	switch {
	case s.Sorted != nil:
		return s.Sorted.Held
	case s.Put != nil:
		return s.Put.Held
	}
	return nil
}

// rows are those a step sorted or added, with the area that went along.
func (s step) rows() (area, of Area, ok bool) {
	switch {
	case s.Sorted != nil:
		return s.Sorted.Area, s.Sorted.of(), true
	case s.Put != nil && s.Put.Holds == "":
		return s.Put.Area, s.Put.Of, true
	}
	return Area{}, Area{}, false
}

// broad is the way on which rows sorted or added went whole.
func (w Way) broad() Way {
	out := Way{steps: make([]step, 0, len(w.steps))}
	each := func(some [][]step) (to [][]step) {
		for _, x := range some {
			to = append(to, Way{steps: x}.broad().steps)
		}
		return to
	}
	for _, s := range w.steps {
		area, of, ok := s.rows()
		area.Col1, area.Col2 = 1, MaxCols
		switch {
		case s.Both != nil:
			s = step{Both: &bothStep{s.Both.Way.broad(), each(s.Both.Was), each(s.Both.Now)}}
		case ok && s.Sorted != nil:
			s = step{Sorted: &sortStep{Area: area, To: s.Sorted.To, Of: &of}}
		case ok:
			s = step{Put: &putStep{Area: area, Of: of, Out: s.Put.Out}}
		}
		out.steps = append(out.steps, s)
	}
	return out
}

// narrow tells whether any step has rows beside which something stood.
func narrow(steps []step) bool {
	return slices.ContainsFunc(flat(steps), func(s step) bool {
		area, _, ok := s.rows()
		return ok && (area.Col1 > 1 || area.Col2 < MaxCols)
	})
}

// besideOf tells what a place is that stands beside rows that were sorted or
// added, but not in the cells that went along.
func besideOf(legs []leg, p Place) (is cli.Beside) {
	for _, l := range legs {
		if area, _, ok := l.rows(); ok && strings.EqualFold(area.Sheet, p.Sheet) &&
			area.Row1 <= p.Row && p.Row <= area.Row2 && (p.Col < area.Col1 || p.Col > area.Col2) {
			at, held := slices.BinarySearchFunc(l.held(), p, func(h [3]int, p Place) int {
				return slices.Compare(h[:2], []int{p.Col, p.Row})
			})
			if !held && at > 0 {
				h := l.held()[at-1]
				held = h[0] == p.Col && p.Row <= h[2]
			}
			if held {
				is |= cli.BesideHeld
			} else {
				is |= cli.BesideEmpty
			}
		}
		if l.Both != nil {
			is |= besideOf(l.within, p)
		}
		to, ok := l.to(p)
		if !ok {
			return is
		}
		p = to
	}
	return is
}

func (l *lead) Beside(p xlsx.CellAt) cli.Beside {
	if l.legs == nil {
		l.legs = l.Way.legs()
	}
	return besideOf(l.legs, Place(p))
}

// Broad is the lead by the broad way.
func (l *lead) Broad() cli.Lead {
	if l.wide == nil {
		l.wide = &lead{Way: l.Way.broad()}
		l.wide.fills = newFiller(l.wide.Way)
		l.wide.fills.narrow = l
	}
	return l.wide
}

func (l *lead) Torn(sheet string, r grid.Range) bool {
	if !l.narrow || r.R1 == 1 && r.R2 == MaxRows || r.C1 == 1 && r.C2 == MaxCols || r.R1 == 0 || r.C1 == 0 {
		return false
	}
	key := area{strings.ToLower(sheet), r}
	if torn, ok := l.torn[key]; ok {
		return torn
	}
	torn := l.tears(sheet, r)
	if l.torn == nil {
		l.torn = map[area]bool{}
	}
	l.torn[key] = torn
	return torn
}

type area struct {
	sheet string
	grid.Range
}

func (l *lead) tears(sheet string, r grid.Range) bool {
	// All rows there are: the place is the same, whatever order they are in.
	lo, hi := MaxRows, 0
	more := 0
	for _, s := range l.fills.flat {
		if a, _, ok := s.rows(); ok {
			lo, hi = min(lo, a.Row1), max(hi, a.Row2)
		} else if s.Lines != nil && !s.Lines.Cols {
			more += max(s.Lines.N, -s.Lines.N)
		}
	}
	lo, hi = lo-more, hi+more
	if r.R2 < lo || r.R1 > hi || r.R1 <= lo && r.R2 >= hi {
		return false
	}
	if min(r.R2, hi)-max(r.R1, lo) > 50_000/r.Cols() {
		return true
	}
	wide := l.Broad()
	var went, stay []Place
	torn := false
	for row := max(r.R1, lo, 1); row <= min(r.R2, hi); row++ {
		for col := r.C1; col <= r.C2; col++ {
			p := xlsx.CellAt{Sheet: sheet, Row: row, Col: col}
			a, ok := l.Place(p)
			b, there := wide.Place(p)
			if l.Beside(p) == cli.BesideHeld {
				b, there = a, ok
			}
			torn = torn || ok != there || a != b
			if ok {
				stay = append(stay, Place(a))
			}
			if there {
				went = append(went, Place(b))
			}
		}
	}
	return torn && !samePlaces(went, stay)
}

func samePlaces(a, b []Place) bool {
	for _, x := range [][]Place{a, b} {
		slices.SortFunc(x, func(a, b Place) int {
			return slices.Compare([]int{a.Row, a.Col}, []int{b.Row, b.Col})
		})
	}
	return slices.Equal(a, b)
}

// byPlace leads a reference of a formula in rows that went whole, where it reads
// only what stood beside them and stayed: a rate.
func (c *copied) byPlace(sheet string, from, till formula.End) (Place, Place, bool) {
	l, home := c.narrow, c.at[0]
	if l == nil || from.Row == 0 || from.Col == 0 || till.Row == 0 || till.Col == 0 || c.lines {
		return Place{}, Place{}, false
	}
	if fixed := from.RowFixed && till.RowFixed; !fixed && (c.down || from.Row == home.Row || till.Row == home.Row) && home.Row > 0 {
		return Place{}, Place{}, false
	}
	if sheet == "" {
		sheet = home.Sheet
	}
	r := grid.Range{R1: min(from.Row, till.Row), C1: min(from.Col, till.Col), R2: max(from.Row, till.Row), C2: max(from.Col, till.Col)}
	if r.Rows() > 1000 || r.Cols() > 1000 {
		return Place{}, Place{}, false
	}
	some := false
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			switch p := (xlsx.CellAt{Sheet: sheet, Row: row, Col: col}); l.Beside(p) {
			case cli.BesideHeld:
				some = true
			case 0:
				to, ok := l.Place(p)
				if stays, here := l.Stays(p); !ok || !here || to != stays {
					return Place{}, Place{}, false // of the rows
				}
			default:
				return Place{}, Place{}, false
			}
		}
	}
	if !some {
		return Place{}, Place{}, false
	}
	n := &copied{filler: l.fills, of: c.of, down: c.down, across: c.across, at: []Place{home}}
	p := home
	for _, s := range l.steps {
		if home.Row > 0 {
			var ok bool
			if p, ok = s.to(p); !ok {
				return Place{}, Place{}, false
			}
		} else if to, ok := s.to(p); ok {
			p = to
		}
		n.at = append(n.at, p)
	}
	a, b, err := n.ref(sheet, from, till)
	return a, b, err == nil
}

// tears tells whether a reference to other rows than the cell's own reads some of
// those that were sorted, in cells of which it cannot be told whether they went.
func (c *copied) tears(sheet string, from, till formula.End) bool {
	home := c.at[0]
	if c.lead == nil || !c.lead.narrow || c.lines {
		return false
	}
	if sheet == "" || strings.EqualFold(sheet, home.Sheet) {
		if from.Row == home.Row && till.Row == home.Row && !from.RowFixed && !till.RowFixed {
			return false
		}
		sheet = home.Sheet
	}
	return c.lead.Torn(sheet, grid.Range{R1: min(from.Row, till.Row), C1: min(from.Col, till.Col), R2: max(from.Row, till.Row), C2: max(from.Col, till.Col)})
}
