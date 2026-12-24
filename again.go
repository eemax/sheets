package sheets

import (
	"errors"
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
// what lies between never been made (or been made before it), or the change is
// refused with an *Err that says why. A formula filled down goes cell by cell: in
// its own row it reads its own row, and a running total goes on over a row that is
// gone. Rows added below a table and results of a query go where the command finds
// their place then, and what was done to them after follows.
//
// A command that names no sheet is about the one it was made on, whichever stands
// first now.
//
// Once rows stand in another order, one rule says which of them a word of any
// command is about:
//
//   - none of them, or all of them together: it is led as if they had not moved;
//   - some, in the columns that were sorted or joined to them as Excel tells a
//     table: those rows, wherever they went. A command that needs them together (a
//     block to move, to name, to sort) is refused where they are apart;
//   - cells beside them with an empty column between: refused, for they may be of
//     the row or stand by themselves (a rate), unless both come to the same, or a
//     formula there reads its own row;
//   - some of them, read by a formula from elsewhere (=B2 below the table, =Costs!B2
//     on another sheet, $B$2 in a fill), or by a name one reads: refused, unless the
//     same rows stand there;
//   - functions that go by the order of rows (INDEX without MATCH, OFFSET,
//     HLOOKUP, a nearest VLOOKUP), and those sheets does not know: refused;
//   - a command or a flag of which this is not known, and those whose words do not
//     tell which cells they are about (script, do): refused.
//
// And whatever moved, it is refused where
//
//   - a cell it is about or reads is there no more, or all of a row it wrote;
//   - a line came right beside a range it reads (a total whose last row is back),
//     names, sorts, draws or makes a table of, or between a cell and the ones above
//     it that it reads;
//   - a rule judges cells together (top 10) that came apart;
//   - rows it adds would stand in other columns;
//   - a word that stood for a column (the key of a sort, D or price, or the column a
//     chart draws) would stand for another. A word is what the command took it for
//     when it ran, never judged again from the cells;
//   - a name, a table or a column of one that it reads is not there then.
//
// Rows of Before that were gone when a column was filled, and are back, stay
// empty in it: the command never gave them anything. Where they stand between those
// it filled, or right beside, Report says so and ToFinish has the command that fills
// them too. A number that counts columns in a formula (VLOOKUP(…,3,FALSE)), or a
// reference in a text (INDIRECT), stays as it was typed, as in Excel.
func (c *Change) Again(on *Workbook, way Way) (again *Change, err error) {
	defer on.caught(&err)
	if way.still() {
		if again, err, ok := c.asItWas(on, way); ok {
			return again, err
		}
	}
	steps := stepsOf(c.Commands)
	ways := make([]Way, len(steps)) // before each
	r, err := c.run.RunLed(on.state, steps, func(i int, went []xlsx.Went, upto []int) cli.Lead {
		l := way
		for k := range i {
			l = l.Along(part(c.run.Went, c.run.Upto, k), part(went, upto, k))
		}
		ways[i] = l
		return newLead(l)
	})
	if err == nil {
		if at, err := c.same(r, ways); err != nil {
			return nil, &Err{Index: at, Command: c.Commands[at], Err: err}
		}
	}
	again, err = on.changed(r, c.Commands, err)
	if again != nil && !way.still() {
		again.along = &way
	}
	return again, err
}

// asItWas makes the change again by the same words, where no cell went anywhere. ok
// is false where they would be about another sheet then, as those that name none
// are once sheets stand in another order: they have to be led all the same.
func (c *Change) asItWas(on *Workbook, way Way) (again *Change, err error, ok bool) {
	steps := stepsOf(c.Commands)
	if at, err := c.run.Named(on.state, steps); err != nil {
		return nil, &Err{Index: at, Command: c.Commands[at], Err: err}, true
	}
	r, err := cli.RunHeld(on.name, on.state, steps)
	if err != nil && !c.run.SameFirst(on.state) {
		return nil, nil, false // it may be wrong of that sheet alone
	}
	if err == nil {
		if !r.SameSheet(c.run) {
			return nil, nil, false
		}
		ways := []Way{way}
		for k := range len(steps) - 1 {
			ways = append(ways, ways[k].Along(part(c.run.Went, c.run.Upto, k), part(r.Went, r.Upto, k)))
		}
		if at, err := c.same(r, ways); err != nil {
			return nil, &Err{Index: at, Command: c.Commands[at], Err: err}, true
		}
	}
	again, err = on.changed(r, c.Commands, err)
	return again, err, true
}

// same tells whether the commands came to the same as they did: the same columns
// for the words that stand for one, and what they add in the same columns (see put).
// It gives the command of which it does not.
func (c *Change) same(r *cli.HeldRun, ways []Way) (int, error) {
	took, of := c.run.Took()
	now, _ := r.Took()
	for i, t := range took {
		to, ok := column(Place(t.At), ways[of[i]].To)
		if len(now) != len(took) || !ok || !strings.EqualFold(to.Sheet, now[i].At.Sheet) || to.Col != now[i].At.Col {
			return of[i], errColumn
		}
	}
	return c.put(r.Went, ways)
}

var errColumn = errors.New("a column it names is another one then")

// put tells whether what the change added, where the commands found the place,
// stands in the same columns now: went is what it did this time. It gives the
// command of which it does not.
func (c *Change) put(went []xlsx.Went, ways []Way) (int, error) {
	puts := slices.DeleteFunc(slices.Clone(went), func(g xlsx.Went) bool { return !g.Put })
	at := 0
	for i, was := range c.run.Went {
		for c.run.Upto[at] <= i {
			at++
		}
		if !was.Put {
			continue
		}
		if len(puts) == 0 {
			return at, errColumns
		}
		now := puts[0]
		puts = puts[1:]
		if len(now.Into) != len(was.Into) || was.Holds == "" && now.Src.Rows() != was.Src.Rows() {
			return at, errColumns
		}
		if was.Holds != "" && !together(was, now, ways[at]) {
			return at, errApart
		}
		for k, col := range was.Into {
			if to, ok := column(Place{was.Sheet, was.Src.R1, col}, ways[at].To); !ok || to.Col != now.Into[k] {
				return at, errColumns
			}
		}
	}
	return 0, nil
}

// together tells whether what stood where the result of a query was put stands
// below where it is put now, column for column: not where cells among them were
// moved there, or their rows sorted.
func together(was, now xlsx.Went, way Way) bool {
	last := 0
	for i := range was.Src.Rows() {
		row := 0
		for k, col := range was.Into {
			to, ok := way.To(Place{was.Sheet, was.Src.R1 + i, col})
			if !ok {
				continue
			}
			if !strings.EqualFold(to.Sheet, now.Sheet) || k >= len(now.Into) || to.Col != now.Into[k] || to.Row < now.Src.R1 || row > 0 && to.Row != row {
				return false
			}
			row = to.Row
		}
		if row > 0 && row <= last {
			return false
		}
		last = max(last, row)
	}
	return true
}

var errApart = errors.New("the cells it was put in do not stand together now")

var errColumns = errors.New("the rows it adds would not stand in the columns they were given to")

// part is the way of the k-th of some commands.
func part(went []xlsx.Went, upto []int, k int) Way {
	from := 0
	if k > 0 {
		from = upto[k-1]
	}
	return wayOf(went[from:upto[k]])
}

// lead is a way as the commands ask for it.
type lead struct {
	Way
	fills *filler
	legs  []leg // to look for sorts in, once asked for
	// narrow: something stood beside rows that were sorted or added (beside.go). wide
	// is the lead on which those went whole, and torn what is known of ranges.
	narrow bool
	wide   *lead
	torn   map[area]bool
}

func newLead(w Way) *lead {
	l := &lead{Way: w, fills: newFiller(w), narrow: narrow(w.steps)}
	l.fills.lead = l
	return l
}

func (l *lead) Place(p xlsx.CellAt) (xlsx.CellAt, bool) {
	to, ok := l.To(Place(p))
	return xlsx.CellAt(to), ok
}

func (l *lead) Formula(f string, home xlsx.CellAt, of grid.Range) (string, error) {
	return l.fills.cell(f, Place(home), of)
}

func (l *lead) Sorted(sheet string) bool {
	on, ok := l.To(Place{Sheet: sheet})
	return slices.ContainsFunc(l.fills.flat, func(s step) bool {
		for _, a := range s.sheets() {
			if (s.Sorted != nil || s.Put != nil) && (strings.EqualFold(a, sheet) || ok && strings.EqualFold(a, on.Sheet)) {
				return true
			}
		}
		return s.Sheet != nil && s.Sheet.Was != "" && s.Sheet.Now != "" && l.fills.sorts()
	})
}

func (l *lead) Aside(p xlsx.CellAt) int {
	if l.legs == nil {
		l.legs = l.Way.legs()
	}
	at, in := aside(l.legs, Place(p))
	if at != 0 && in {
		return -1
	}
	return at
}

func (l *lead) Reported(p xlsx.CellAt) bool {
	if len(l.steps) != 1 || l.steps[0].Both == nil {
		return false // what was made at both ends is the same
	}
	b, q := l.steps[0].Both, Place(p)
	for k, some := range slices.Backward(b.Was) {
		for j, s := range slices.Backward(some) {
			if x := s.Put; x != nil && x.Holds != "" && strings.EqualFold(x.Of.Sheet, q.Sheet) &&
				x.Of.Row1 <= q.Row && q.Row <= x.Of.Row2 && q.Col == x.Of.Col2+1 {
				i, ok := counterpart(some, b.Now[k], j)
				return !ok || b.Now[k][i].Put.Holds != x.Holds
			}
			var ok bool
			if q, ok = s.back().to(q); !ok {
				return false
			}
		}
	}
	return false
}

func (l *lead) Brought(p xlsx.CellAt) bool { return l.brings(Place(p)) }

func (l *lead) Stays(p xlsx.CellAt) (xlsx.CellAt, bool) {
	to, ok := onward(Place(p), [][]step{l.steps}, asFrame)
	return xlsx.CellAt(to), ok
}

func (l *lead) Spread(f string, home xlsx.CellAt) error { return l.fills.spread(f, Place(home)) }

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

// reading is what a place is asked for as: a cell of its row, which goes where the
// row went; a place, within which a sort goes on; or the first or the last row of
// a range that has all of a query's result, whatever that holds now.
type reading byte

const (
	asRow reading = iota
	asFrame
	asFirst
	asLast
)

// place leads one place. asFrame: as a formula reads it that is not of its row; a
// sort moves rows, not the block they stand in.
func (b *bothStep) place(p Place, as reading) (Place, bool) {
	for k := len(b.Was) - 1; k >= 0; k-- {
		for j := len(b.Was[k]) - 1; j >= 0; j-- {
			s := b.Was[k][j]
			if q, ok := s.back().through(p, as); ok {
				p = q
				continue
			}
			// This step brought it: it is what the same step brings there.
			i, ok := counterpart(b.Was[k], b.Now[k], j)
			if !ok {
				return p, false
			}
			until := bothStep{b.Way, append(b.Was[:k:k], b.Was[k][:j]), append(b.Now[:k:k], b.Now[k][:i])}
			q, ok := until.brought(p, s, b.Now[k][i], as)
			if !ok {
				return p, false
			}
			return onward(q, append([][]step{b.Now[k][i+1:]}, b.Now[k+1:]...), as)
		}
	}
	p, ok := onward(p, [][]step{b.Way.steps}, as)
	if !ok {
		return p, false
	}
	return onward(p, b.Now, as)
}

// counterpart is the step of now that is the j-th of was, made at the other end:
// the same one of as many, or of as many that added rows, for which one may have
// had to make room and the other not.
func counterpart(was, now []step, j int) (int, bool) {
	if len(was) == len(now) {
		return j, true
	}
	if was[j].Put == nil {
		return 0, false
	}
	puts := func(some []step) (n int) {
		for _, s := range some {
			if s.Put != nil {
				n++
			}
		}
		return n
	}
	if puts(was) != puts(now) {
		return 0, false
	}
	nth := puts(was[:j])
	for i, s := range now {
		if s.Put != nil {
			if nth == 0 {
				return i, true
			}
			nth--
		}
	}
	return 0, false
}

func (s step) through(p Place, as reading) (Place, bool) {
	switch {
	case s.Both != nil:
		return s.Both.place(p, as)
	case as == asFrame && (s.Sorted != nil || s.Put != nil && !s.Put.Of.Has(p)):
		return p, true
	}
	return s.to(p)
}

func onward(p Place, steps [][]step, as reading) (Place, bool) {
	for _, some := range steps {
		for _, s := range some {
			var ok bool
			if p, ok = s.through(p, as); !ok {
				return p, false
			}
		}
	}
	return p, true
}

// brought leads a place that step was put in to what now, the same step made
// there, puts in.
func (b *bothStep) brought(p Place, was, now step, as reading) (Place, bool) {
	switch {
	case was.Sheet != nil && now.Sheet != nil && now.Sheet.Was == "":
		if was.Sheet.Of != "" && now.Sheet.Of != "" && p.Row+p.Col > 0 { // a copy: as in the sheet it is of
			q, ok := b.place(Place{was.Sheet.Of, p.Row, p.Col}, asRow)
			if !ok || !strings.EqualFold(q.Sheet, now.Sheet.Of) {
				return p, false
			}
			p = q
		}
		p.Sheet = now.Sheet.Now
		return p, true
	case was.Put != nil && now.Put != nil:
		x, y := was.Put, now.Put
		last := x.Of.Row2 - x.Of.Row1
		alike := last == y.Of.Row2-y.Of.Row1 && (x.Holds == y.Holds || p.Row == x.Of.Row1)
		to := Place{Sheet: y.Of.Sheet, Row: p.Row - x.Of.Row1 + y.Of.Row1}
		if !alike {
			switch { // a result of other rows: only all of it, below its header
			case x.Holds == "" || last == 0 || y.Of.Row2 == y.Of.Row1:
				return p, false
			case as == asFirst && p.Row == x.Of.Row1+1:
			case as == asLast && p.Row == x.Of.Row2:
				to.Row = y.Of.Row2
			default:
				return p, false
			}
		}
		if p.Col > 0 {
			// What the command was given is the same there, whatever stands above it:
			// cells that were moved over it here stand elsewhere there.
			if k := slices.Index(x.Into, p.Col); k >= 0 && len(x.Into) == len(y.Into) {
				to.Col = y.Into[k]
				return to, true
			}
			q, ok := b.column(Place{Sheet: p.Sheet, Row: x.Of.Row1, Col: p.Col})
			if !ok || slices.Contains(y.Into, q.Col) {
				return p, false
			}
			to.Col = q.Col
		}
		return to, true
	case was.Moved != nil && now.Moved != nil: // it left the place empty: the one it was
		q, ok := b.place(p, as)
		return q, ok && now.Moved.From.Has(q)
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
				if q, ok := b.place(Place{p.Sheet, p.Row, beside}, asRow); ok {
					to.Row = q.Row
					return to, true
				}
			}
			return p, false
		}
		to.Row = p.Row - was.Lines.At + now.Lines.At
		if p.Col > 0 {
			q, ok := b.place(Place{Sheet: p.Sheet, Col: p.Col}, asRow)
			if !ok {
				return p, false
			}
			to.Col = q.Col
		}
		return to, true
	}
	return p, false
}

// column is the column of a cell in rows that were added, there: that of the cell
// above it, for a table may have got a column that the rest of the sheet has not.
func (b *bothStep) column(p Place) (Place, bool) {
	return column(p, func(p Place) (Place, bool) { return b.place(p, asRow) })
}

func column(p Place, to func(Place) (Place, bool)) (Place, bool) {
	if p.Row > 1 {
		if q, ok := to(Place{p.Sheet, p.Row - 1, p.Col}); ok {
			return q, true
		}
	}
	return to(Place{Sheet: p.Sheet, Col: p.Col})
}

func (b *bothStep) formula(f string, home Place) string {
	at, _ := b.place(home, asRow)
	renamed := map[string]string{}
	out := formula.Lead(f, func(sheet string, from, till formula.Spot) (formula.Spot, formula.Spot, bool) {
		on := sheet
		if on == "" {
			on = home.Sheet
		}
		as := asRow
		if home.Row == 0 || !strings.EqualFold(on, home.Sheet) || from.Row != home.Row || till.Row != home.Row {
			as = asFrame
		}
		// The end of a range that is gone is what is left nearest to it.
		first, okA := b.nearest(on, from, till, as)
		last, okB := b.nearest(on, till, from, as)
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

func (b *bothStep) nearest(sheet string, p, other formula.Spot, as reading) (Place, bool) {
	toward := func(a, b int) int { return min(1, max(-1, b-a)) }
	for range 2000 {
		if to, ok := b.place(Place{sheet, p.Row, p.Col}, as); ok {
			return to, true
		}
		dr, dc := toward(p.Row, other.Row), toward(p.Col, other.Col)
		switch {
		case dr == 0 && dc == 0:
			return Place{}, false
		case dr != 0 && dc != 0: // which of them is gone
			if _, ok := b.place(Place{Sheet: sheet, Row: p.Row}, as); ok {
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
			p, ok := b.place(Place{a.Sheet, r, c}, asRow)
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
