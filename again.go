package sheets

import (
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/xlsx"
)

// Again makes the change once more on another version of the workbook, on, to
// which way leads from the one it was made on (Before). It is about the same
// cells, wherever they stand there: a column filled before a sort is filled in
// the rows' new order, a rate that moved is read where it is now. So a change is
// taken out of the middle of a history by making those after it again on the
// version before it, each led by the way from where it was.
//
// It is refused, with an *Err, where a cell it is about or that its formulas
// read is there no more, and where its words do not tell which cells those are
// (script, do), unless nothing moved. What the change says and does is new:
// whether that is still what was meant is for the program to judge, from
// Change.Cells and Change.Reads.
func (c *Change) Again(on *Workbook, way Way) (*Change, error) {
	steps := stepsOf(c.Commands)
	if !way.Moves() {
		r, err := cli.RunHeld(on.name, on.state, steps)
		return on.changed(r, c.Commands, err)
	}
	way = c.widened(way)
	r, err := c.run.RunLed(on.state, steps, func(i int, went []xlsx.Went, upto []int) cli.Lead {
		l := lead{way: way}
		for k := range i {
			l.was = append(l.was, stepsBetween(c.run.Went, c.run.Upto, k))
			l.now = append(l.now, stepsBetween(went, upto, k))
		}
		return l
	})
	return on.changed(r, c.Commands, err)
}

// widened is a way whose sorts take along what the change wrote right beside the
// rows sorted: a column filled next to a table belongs to its rows, though the
// sort, made without it, did not reach so far.
func (c *Change) widened(way Way) Way {
	var at []Place
	back := c.Way.Back()
	for _, x := range c.Cells() {
		if p, ok := back.To(x.Place); ok && x.Written {
			at = append(at, p)
		}
	}
	out := Way{steps: slices.Clone(way.steps)}
	for i, s := range out.steps {
		if s.Sorted != nil {
			sorted := *s.Sorted
			for wider := true; wider; {
				wider = false
				for _, p := range at {
					a := &sorted.Area
					if !strings.EqualFold(p.Sheet, a.Sheet) || p.Row < a.Row1 || p.Row > a.Row2 {
						continue
					}
					switch p.Col {
					case a.Col1 - 1:
						a.Col1, wider = p.Col, true
					case a.Col2 + 1:
						a.Col2, wider = p.Col, true
					}
				}
			}
			s.Sorted = &sorted
			out.steps[i] = s
		}
		var next []Place
		for _, p := range at {
			if q, ok := s.to(p); ok {
				next = append(next, q)
			}
		}
		at = next
	}
	return out
}

func stepsBetween(went []xlsx.Went, upto []int, k int) []step {
	from := 0
	if k > 0 {
		from = upto[k-1]
	}
	return wayOf(went[from:upto[k]]).steps
}

// lead leads from the workbook in the midst of a change to the one in the midst
// of that change made again. was are the steps of its commands so far, as they
// went then, and now as they go here.
type lead struct {
	way      Way
	was, now [][]step
}

func (l lead) Place(p xlsx.CellAt) (xlsx.CellAt, bool) {
	to, ok := l.place(Place(p), false)
	return xlsx.CellAt(to), ok
}

// place leads one place. frame: as a formula reads it that is not of its row; a
// sort moves rows, not the block they stand in.
func (l lead) place(p Place, frame bool) (Place, bool) {
	for k := len(l.was) - 1; k >= 0; k-- {
		for j := len(l.was[k]) - 1; j >= 0; j-- {
			s := l.was[k][j]
			if frame && s.Sorted != nil {
				continue
			}
			q, ok := s.back().to(p)
			if ok {
				p = q
				continue
			}
			// This step brought it: it is what the same step brings here.
			if len(l.now[k]) != len(l.was[k]) {
				return p, false
			}
			before := lead{l.way, append(l.was[:k:k], l.was[k][:j]), append(l.now[:k:k], l.now[k][:j])}
			if p, ok = before.brought(p, s, l.now[k][j]); !ok {
				return p, false
			}
			return onward(p, append([][]step{l.now[k][j+1:]}, l.now[k+1:]...), frame)
		}
	}
	p, ok := onward(p, [][]step{l.way.steps}, frame)
	if !ok {
		return p, false
	}
	return onward(p, l.now, frame)
}

func onward(p Place, steps [][]step, frame bool) (Place, bool) {
	for _, some := range steps {
		for _, s := range some {
			if frame && s.Sorted != nil {
				continue
			}
			var ok bool
			if p, ok = s.to(p); !ok {
				return p, false
			}
		}
	}
	return p, true
}

// brought leads a place that step was put in to what now, the same step made
// here, puts in.
func (l lead) brought(p Place, was, now step) (Place, bool) {
	switch {
	case was.Sheet != nil && now.Sheet != nil && now.Sheet.Was == "":
		p.Sheet = now.Sheet.Now
		return p, true
	case was.Lines != nil && now.Lines != nil && was.Lines.Cols == now.Lines.Cols && was.Lines.N == now.Lines.N:
		// Which of the lines put in is plain; along them, it goes as what is beside.
		to := Place{Sheet: now.Lines.Sheet}
		if was.Lines.Cols {
			to.Col = p.Col - was.Lines.At + now.Lines.At
			if p.Row > 0 {
				for _, beside := range []int{was.Lines.At - 1, was.Lines.At, 0} {
					if q, ok := l.place(Place{p.Sheet, p.Row, beside}, false); ok && (beside > 0 || was.Lines.At == 1) {
						to.Row = q.Row
						return to, true
					}
				}
				return p, false
			}
			return to, true
		}
		to.Row = p.Row - was.Lines.At + now.Lines.At
		if p.Col > 0 {
			q, ok := l.place(Place{Sheet: p.Sheet, Col: p.Col}, false)
			if !ok {
				return p, false
			}
			to.Col = q.Col
		}
		return to, true
	}
	return p, false
}

func (l lead) Formula(f string, home xlsx.CellAt) (string, bool) {
	moved := 0
	for k := range l.was {
		moved += len(l.was[k]) + len(l.now[k])
	}
	if moved == 0 {
		return l.way.Formula(f, Place(home)), true
	}
	at, _ := l.place(Place(home), false)
	renamed := map[string]string{}
	out, ok := formula.Lead(f, func(sheet string, a, b formula.Spot) (formula.Spot, formula.Spot, bool) {
		on := sheet
		if on == "" {
			on = home.Sheet
		}
		frame := home.Row == 0 || !strings.EqualFold(on, home.Sheet) || a.Row != home.Row || b.Row != home.Row
		// The end of a range that is gone is what is left nearest to it.
		first, okA := l.nearest(on, a, b, frame)
		last, okB := l.nearest(on, b, a, frame)
		if !okA || !okB || !strings.EqualFold(first.Sheet, last.Sheet) {
			return a, b, false
		}
		if sheet == "" {
			if !strings.EqualFold(first.Sheet, at.Sheet) {
				return a, b, false
			}
		} else {
			renamed[sheet] = first.Sheet
		}
		x, y := formula.Spot{Row: first.Row, Col: first.Col}, formula.Spot{Row: last.Row, Col: last.Col}
		return x, y, (a.Row <= b.Row) == (x.Row <= y.Row) && (a.Col <= b.Col) == (x.Col <= y.Col)
	})
	for from, to := range renamed {
		if from != to {
			out = formula.RenameSheet(out, from, to)
		}
	}
	return out, ok
}

func (l lead) nearest(sheet string, p, other formula.Spot, frame bool) (Place, bool) {
	toward := func(a, b int) int { return min(1, max(-1, b-a)) }
	for range 2000 {
		if to, ok := l.place(Place{sheet, p.Row, p.Col}, frame); ok {
			return to, true
		}
		dr, dc := toward(p.Row, other.Row), toward(p.Col, other.Col)
		switch {
		case dr == 0 && dc == 0:
			return Place{}, false
		case dr != 0 && dc != 0: // which of them is gone
			if _, ok := l.place(Place{Sheet: sheet, Row: p.Row}, frame); ok {
				dr = 0
			}
		}
		if dr != 0 {
			p.Row += dr
		} else {
			p.Col += dc
		}
	}
	return Place{}, false
}
