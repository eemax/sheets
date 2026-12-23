package sheets

import (
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// Again makes the change once more on another version of the workbook, on, to
// which way leads from the one it was made on (Before). It is about the same
// cells, wherever they stand there: a column filled before a sort is filled in
// the rows' new order, a rate that moved is read where it is now. A History does
// this to every change after one that is taken out.
//
// Every cell then has what the same command would have given it there, had
// what lies between never been made (or been made before it). A formula filled
// down goes cell by cell: in its own row it reads its own row, at a fixed place
// ($B$2) the place, and a running total goes on over a row that is gone. Where
// that cannot be told it is refused, with an *Err that says why: where a cell it
// is about or reads is there no more; where one cell alone, which a sort moved,
// reads another of the rows sorted; where a rule judges cells together (top 10)
// that came apart; and where the words do not tell which cells those are
// (script, do), unless nothing moved.
func (c *Change) Again(on *Workbook, way Way) (*Change, error) {
	steps := stepsOf(c.Commands)
	if !way.Moves() {
		r, err := cli.RunHeld(on.name, on.state, steps)
		return on.changed(r, c.Commands, err)
	}
	var at []Place
	back := c.Way.Back()
	for _, x := range c.Cells() {
		if p, ok := back.To(x.Place); ok && x.Written {
			at = append(at, p)
		}
	}
	way, _ = way.widened(at)
	r, err := c.run.RunLed(on.state, steps, func(i int, went []xlsx.Went, upto []int) cli.Lead {
		l := way
		for k := range i {
			l = l.Along(part(c.run.Went, c.run.Upto, k), part(went, upto, k))
		}
		return &lead{l, newFiller(l)}
	})
	return on.changed(r, c.Commands, err)
}

// part is the way of the k-th of some commands.
func part(went []xlsx.Went, upto []int, k int) Way {
	from := 0
	if k > 0 {
		from = upto[k-1]
	}
	return wayOf(went[from:upto[k]])
}

// widened is a way whose sorts take along what a change wrote right beside the
// rows sorted: a column filled next to a table belongs to its rows, though the
// sort, made without it, did not reach so far. at are the cells written, as they
// are before it and, given back, after.
func (w Way) widened(at []Place) (Way, []Place) {
	out := Way{steps: slices.Clone(w.steps)}
	for i := range out.steps {
		s := &out.steps[i]
		if s.Both != nil {
			b := *s.Both
			var before []Place
			for _, p := range at {
				if q, ok := b.before(p); ok {
					before = append(before, q)
				}
			}
			b.Way, _ = b.Way.widened(before)
			s.Both = &b
		}
		if s.Sorted != nil {
			sorted := *s.Sorted
			a := &sorted.Area
			for wider := true; wider; {
				wider = false
				for _, p := range at {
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
		}
		var next []Place
		for _, p := range at {
			if q, ok := s.to(p); ok {
				next = append(next, q)
			}
		}
		at = next
	}
	return out, at
}

// lead is a way as the commands ask for it.
type lead struct {
	Way
	fills *filler
}

func (l *lead) Place(p xlsx.CellAt) (xlsx.CellAt, bool) {
	to, ok := l.To(Place(p))
	return xlsx.CellAt(to), ok
}

func (l *lead) Formula(f string, home xlsx.CellAt, of grid.Range) (string, error) {
	return l.fills.cell(f, Place(home), of)
}

// bothStep: a way, and changes made at both its ends since: Was are the steps of
// each in the workbook it is from, Now in the one it leads to. Where one brought
// a line or a sheet, that is the one it brought there.
type bothStep struct {
	Way Way      `json:"way"`
	Was [][]step `json:"was"`
	Now [][]step `json:"now"`
}

// before is where a place stood before those changes; false when one brought it.
func (b *bothStep) before(p Place) (Place, bool) {
	return Way{steps: slices.Concat(b.Was...)}.From(p)
}

// place leads one place. frame: as a formula reads it that is not of its row; a
// sort moves rows, not the block they stand in.
func (b *bothStep) place(p Place, frame bool) (Place, bool) {
	for k := len(b.Was) - 1; k >= 0; k-- {
		for j := len(b.Was[k]) - 1; j >= 0; j-- {
			s := b.Was[k][j]
			if q, ok := s.back().through(p, frame); ok {
				p = q
				continue
			}
			// This step brought it: it is what the same step brings there.
			if len(b.Now[k]) != len(b.Was[k]) {
				return p, false
			}
			until := bothStep{b.Way, append(b.Was[:k:k], b.Was[k][:j]), append(b.Now[:k:k], b.Now[k][:j])}
			q, ok := until.brought(p, s, b.Now[k][j])
			if !ok {
				return p, false
			}
			return onward(q, append([][]step{b.Now[k][j+1:]}, b.Now[k+1:]...), frame)
		}
	}
	p, ok := onward(p, [][]step{b.Way.steps}, frame)
	if !ok {
		return p, false
	}
	return onward(p, b.Now, frame)
}

func (s step) through(p Place, frame bool) (Place, bool) {
	switch {
	case s.Both != nil:
		return s.Both.place(p, frame)
	case frame && s.Sorted != nil:
		return p, true
	}
	return s.to(p)
}

func onward(p Place, steps [][]step, frame bool) (Place, bool) {
	for _, some := range steps {
		for _, s := range some {
			var ok bool
			if p, ok = s.through(p, frame); !ok {
				return p, false
			}
		}
	}
	return p, true
}

// brought leads a place that step was put in to what now, the same step made
// there, puts in.
func (b *bothStep) brought(p Place, was, now step) (Place, bool) {
	switch {
	case was.Sheet != nil && now.Sheet != nil && now.Sheet.Was == "":
		p.Sheet = now.Sheet.Now
		return p, true
	case was.Lines != nil && now.Lines != nil && was.Lines.Cols == now.Lines.Cols && was.Lines.N == now.Lines.N:
		// Which of the lines put in is plain; along them, it goes as what is beside.
		to := Place{Sheet: now.Lines.Sheet}
		if was.Lines.Cols {
			to.Col = p.Col - was.Lines.At + now.Lines.At
			if p.Row == 0 {
				return to, true
			}
			for _, beside := range []int{was.Lines.At - 1, was.Lines.At} {
				if beside == 0 {
					continue
				}
				if q, ok := b.place(Place{p.Sheet, p.Row, beside}, false); ok {
					to.Row = q.Row
					return to, true
				}
			}
			return p, false
		}
		to.Row = p.Row - was.Lines.At + now.Lines.At
		if p.Col > 0 {
			q, ok := b.place(Place{Sheet: p.Sheet, Col: p.Col}, false)
			if !ok {
				return p, false
			}
			to.Col = q.Col
		}
		return to, true
	}
	return p, false
}

func (b *bothStep) formula(f string, home Place) string {
	at, _ := b.place(home, false)
	renamed := map[string]string{}
	out := formula.Lead(f, func(sheet string, from, till formula.Spot) (formula.Spot, formula.Spot, bool) {
		on := sheet
		if on == "" {
			on = home.Sheet
		}
		frame := home.Row == 0 || !strings.EqualFold(on, home.Sheet) || from.Row != home.Row || till.Row != home.Row
		// The end of a range that is gone is what is left nearest to it.
		first, okA := b.nearest(on, from, till, frame)
		last, okB := b.nearest(on, till, from, frame)
		if !okA || !okB || !strings.EqualFold(first.Sheet, last.Sheet) {
			return from, till, false
		}
		if sheet != "" {
			renamed[sheet] = first.Sheet
		} else if !strings.EqualFold(first.Sheet, at.Sheet) {
			return from, till, false
		}
		x, y := formula.Spot{Row: first.Row, Col: first.Col}, formula.Spot{Row: last.Row, Col: last.Col}
		return x, y, (from.Row <= till.Row) == (x.Row <= y.Row) && (from.Col <= till.Col) == (x.Col <= y.Col)
	})
	for from, to := range renamed {
		if from != to {
			out = formula.RenameSheet(out, from, to)
		}
	}
	return out
}

func (b *bothStep) nearest(sheet string, p, other formula.Spot, frame bool) (Place, bool) {
	toward := func(a, b int) int { return min(1, max(-1, b-a)) }
	for range 2000 {
		if to, ok := b.place(Place{sheet, p.Row, p.Col}, frame); ok {
			return to, true
		}
		dr, dc := toward(p.Row, other.Row), toward(p.Col, other.Col)
		switch {
		case dr == 0 && dc == 0:
			return Place{}, false
		case dr != 0 && dc != 0: // which of them is gone
			if _, ok := b.place(Place{Sheet: sheet, Row: p.Row}, frame); ok {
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

// areas leads an area cell by cell, or line by line where it is whole lines.
func (b *bothStep) areas(a Area) (out []Area) {
	rows, cols := a.Row1 == 1 && a.Row2 == MaxRows, a.Col1 == 1 && a.Col2 == MaxCols
	r1, r2, c1, c2 := a.Row1, a.Row2, a.Col1, a.Col2
	if rows {
		r1, r2 = 0, 0
	}
	if cols {
		c1, c2 = 0, 0
	}
	for r := r1; r <= r2; r++ {
		first := len(out)
		for c := c1; c <= c2; c++ {
			p, ok := b.place(Place{a.Sheet, r, c}, false)
			if !ok {
				continue
			}
			at := p.area()
			if n := len(out); n > first && out[n-1].Sheet == at.Sheet && out[n-1].Row1 == at.Row1 && out[n-1].Row2 == at.Row2 && out[n-1].Col2+1 == at.Col1 {
				out[n-1].Col2 = at.Col2
				continue
			}
			out = append(out, at)
		}
	}
	return out
}
