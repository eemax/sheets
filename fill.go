package sheets

import (
	"errors"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// What a formula reads once a change is made Again, cell by cell. A command
// gives a range one formula, that of its first cell, and each cell its own copy
// of it. Led along a way, each has to read what the same command would have had it
// read there:
//
//   - in its own row, the same column, wherever the row went;
//   - so many rows away, what stands so far from it now where a sort moved it, and
//     what it read where lines came or went, as Excel's own editing has it;
//   - at a fixed row or column, the place: it goes as lines come and go, and a sort
//     goes on within it.
//
// Where those do not say one thing, the change is refused.

// filler leads the formulas of one command.
type filler struct {
	way   Way
	hulls map[hullAt]*hull
	fills map[fillAt]map[int]bool
	gone  map[fillAt][]int // rows of those the step takes out
	flat  []step           // all the steps, those within others too
}

type hullAt struct {
	step  int
	sheet string
	col   int
}

// fillAt: one of the ranges a command fills, in a column.
type fillAt struct {
	hullAt
	of grid.Range
}

func newFiller(w Way) *filler {
	return &filler{way: w, hulls: map[hullAt]*hull{}, fills: map[fillAt]map[int]bool{}, gone: map[fillAt][]int{}, flat: flat(w.steps)}
}

func flat(steps []step) (out []step) {
	for _, s := range steps {
		if s.Both == nil {
			out = append(out, s)
			continue
		}
		out = append(out, flat(s.Both.Way.steps)...)
		for k := range s.Both.Was {
			out = append(out, flat(s.Both.Was[k])...)
		}
		for k := range s.Both.Now {
			out = append(out, flat(s.Both.Now[k])...)
		}
	}
	return out
}

// A hull is what a step does to the rows of a column where it changes their
// order: the blocks within which it does. Outside of them rows only came and
// went, and a place is what stands there.
type hull struct {
	of     []int // the block of each row, from 1; 0: none
	lo, hi int   // the rows sorted, whether they stand elsewhere now or not
	blocks []block
}

type block struct {
	first, last int // rows before
	min, max    int // and where those that are left stand after
	col         int // the column they stand in after
	// whole: as many rows after as before, and the same ones. So the place of
	// each is plain. closed: no row was put in right above or below them, of
	// which it could not be told whether it is of the block.
	whole, closed bool
	mixed         bool // cells were cut and pasted there too
}

func (h *hull) at(row int) *block {
	if h == nil || row < 1 || row >= len(h.of) || h.of[row] == 0 {
		return nil
	}
	return &h.blocks[h.of[row]-1]
}

// hull is that of a column at the k-th step; nil where the step sorts nothing.
func (f *filler) hull(k int, sheet string, col int) *hull {
	s := f.way.steps[k]
	if s.Sorted == nil && s.Both == nil || col == 0 {
		return nil
	}
	key := hullAt{k, strings.ToLower(sheet), col}
	if h, ok := f.hulls[key]; ok {
		return h
	}
	var h *hull
	first, last, more, mixed := MaxRows, 0, 0, false
	for _, x := range flat([]step{s}) {
		switch {
		case x.Sorted != nil:
			first, last = min(first, x.Sorted.Area.Row1), max(last, x.Sorted.Area.Row2)
		case x.Lines != nil && !x.Lines.Cols:
			more += max(x.Lines.N, -x.Lines.N)
		case x.Moved != nil:
			mixed = mixed || strings.EqualFold(x.Moved.From.Sheet, sheet) || strings.EqualFold(x.Moved.Sheet, sheet)
		}
	}
	if last > 0 {
		h = hullOf(s, sheet, col, min(last+more, MaxRows), mixed)
		h.lo, h.hi = first, last+more
	}
	f.hulls[key] = h
	return h
}

func hullOf(s step, sheet string, col, n int, mixed bool) *hull {
	to := make([]Place, n+2) // Row 0: gone
	low := make([]int, n+2)  // the first row that those from here on stand in
	low[n+1] = MaxRows + 1
	for r := 1; r <= n; r++ {
		if p, ok := s.to(Place{sheet, r, col}); ok {
			to[r] = p
		}
	}
	for r := n; r > 0; r-- {
		low[r] = low[r+1]
		if to[r].Row > 0 {
			low[r] = min(low[r], to[r].Row)
		}
	}
	h := &hull{of: make([]int, n+1)}
	new := func(p Place) bool { // it was not there before
		return p.Row > 0 && p.Row <= MaxRows && (Way{steps: []step{s}}).brings(p)
	}
	for r := 1; r <= n; {
		if to[r].Row == 0 {
			r++
			continue
		}
		b := block{first: r, last: r, min: to[r].Row, max: to[r].Row, col: to[r].Col, mixed: mixed}
		left := 1
		for i := r + 1; b.max > low[i]; i++ {
			if to[i].Row == 0 {
				continue
			}
			b.last, b.min, b.max = i, min(b.min, to[i].Row), max(b.max, to[i].Row)
			left++
			b.mixed = b.mixed || to[i].Col != b.col || to[i].Sheet != to[r].Sheet
		}
		next := b.last + 1
		if b.last > b.first {
			b.whole = left == b.last-b.first+1 && left == b.max-b.min+1
			b.closed = !new(Place{to[r].Sheet, b.min - 1, b.col}) && !new(Place{to[r].Sheet, b.max + 1, b.col})
			h.blocks = append(h.blocks, b)
			for i := b.first; i <= b.last; i++ {
				h.of[i] = len(h.blocks)
			}
		}
		r = next
	}
	return h
}

var (
	errGone   = errors.New("reads what is not there any more")
	errSorted = errors.New("reads other rows of those that were sorted: whether the place is meant or what stood there cannot be told")
	errAmong  = errors.New("reads other rows among which some came or went: which are meant now cannot be told")
	errParted = errors.New("reads cells of which some were moved or pasted over, and others not")
	errEdge   = errors.New("reads cells next to which others came: whether those are meant too cannot be told")
	errSpill  = errors.New("gives several values, below or beside its cell, and a sort moved the cell: where they are to stand cannot be told")
	errMixed  = errors.New("reads cells that were both sorted and moved: where they are now cannot be told")
)

// column is where a column stands after the k-th step, for a row of it.
func (f *filler) column(k int, x Place) (Place, bool) {
	s := f.way.steps[k]
	if p, ok := s.to(x); ok && x.Row > 0 {
		return p, true
	}
	return s.to(Place{Sheet: x.Sheet, Col: x.Col})
}

// place is where a place of the sheet stands after the k-th step: a sort goes on
// within it.
func (f *filler) place(k int, x Place) (Place, error) {
	s := f.way.steps[k]
	if x.Row > 0 && x.Col == 0 && s.Sorted != nil {
		return x, nil
	}
	b := f.hull(k, x.Sheet, x.Col).at(x.Row)
	switch {
	case b == nil:
		p, ok := s.to(x)
		if !ok {
			p, ok = s.through(x, asResult)
		}
		if !ok {
			return p, errGone
		}
		return p, nil
	case b.mixed:
		return x, errMixed
	case !b.whole:
		return x, errAmong
	}
	p, _ := f.column(k, x)
	p.Row, p.Col = b.min+x.Row-b.first, b.col
	return p, nil
}

// A copied formula: the cell it is in, along the way, and the cells that were
// given it together.
type copied struct {
	*filler
	at     []Place // at[k]: before the k-th step; Row 0: a formula of no cell
	of     grid.Range
	down   bool // they are several rows
	across bool // or columns
	lines  bool // whole columns (or rows): at is their first cell
	stays  bool // it is of no row beside it, and a sort of those leaves it
}

// cell leads the formula of a cell at p, one of those of. Row 0: of a sheet.
func (f *filler) cell(text string, p Place, of grid.Range, stays bool) (string, error) {
	c := &copied{filler: f, of: of, stays: stays, down: of.R2 > of.R1, across: of.C2 > of.C1}
	c.lines = p.Row > 0 && (of.R1 == 1 && of.R2 == MaxRows || of.C1 == 1 && of.C2 == MaxCols)
	c.at = []Place{p}
	for _, s := range f.way.steps {
		if c.lines {
			line := Place{Sheet: p.Sheet, Col: p.Col}
			if of.R2 < MaxRows {
				line = Place{Sheet: p.Sheet, Row: p.Row}
			}
			to, ok := s.to(line)
			if !ok {
				return "", errGone
			}
			p = Place{to.Sheet, max(to.Row, 1), max(to.Col, 1)}
		} else {
			var ok bool
			if p, ok = c.home(s, p); !ok {
				return "", errGone
			}
		}
		c.at = append(c.at, p)
	}
	if strings.Contains(text, ":") && formula.DepsOf(text).Multi {
		if f.way.Formula(text, c.at[0]) != text || len(f.flat) > 0 {
			return "", errors.New("reads the same cells of several sheets: whether they are the ones still cannot be told")
		}
	}
	var failed error
	out := formula.LeadEnds(text, func(sheet string, from, till formula.End) (string, formula.Spot, formula.Spot, bool) {
		a, b, err := c.ref(sheet, from, till)
		if err != nil && failed == nil {
			failed = fmt.Errorf("%w (%s)", err, written(sheet, from, till))
		}
		on := sheet
		if sheet == "" && !strings.EqualFold(a.Sheet, p.Sheet) || sheet != "" && !strings.EqualFold(a.Sheet, sheet) {
			on = a.Sheet
		}
		return on, formula.Spot{Row: a.Row, Col: a.Col}, formula.Spot{Row: b.Row, Col: b.Col}, err == nil
	})
	if failed != nil {
		return "", failed
	}
	// Names that say which sheet they are of: Costs!Rate.
	for _, s := range f.flat {
		if s.Sheet == nil {
			continue
		}
		for _, name := range []string{s.Sheet.Was, s.Sheet.Now} {
			if name == "" || !strings.Contains(strings.ToLower(text), strings.ToLower(name)) {
				continue
			}
			to, ok := f.way.To(Place{Sheet: name})
			switch {
			case !ok && formula.DropSheet(text, name) != text:
				return "", errGone
			case ok && to.Sheet != name:
				out = formula.RenameSheet(out, name, to.Sheet)
			}
		}
	}
	return out, nil
}

// home leads the cell itself over a step.
func (c *copied) home(s step, p Place) (Place, bool) {
	if c.stays {
		return s.through(p, asApart)
	}
	return s.to(p)
}

// spread says what is wrong with a formula of the cell p that fills others too,
// where a sort took that cell along.
func (f *filler) spread(text string, p Place) error {
	for k, s := range f.way.steps {
		if f.hull(k, p.Sheet, p.Col).at(p.Row) != nil && spillsDown(text) {
			return errSpill
		}
		var ok bool
		if p, ok = s.to(p); !ok {
			return nil
		}
	}
	return nil
}

// spillsDown tells whether a formula gives several values, but for one that takes
// apart what is in one row.
func spillsDown(text string) bool {
	if !strings.ContainsAny(text, ":(#") || !engine.Spills(formula.TableShapes(formula.ToFile(text))) {
		return false
	}
	d := formula.DepsOf(text)
	return len(d.Refs) == 0 || slices.ContainsFunc(d.Refs, func(r formula.Ref) bool { return r.Range.Rows() > 1 })
}

func written(sheet string, from, till formula.End) string {
	name := func(e formula.End) string {
		out := ""
		if e.Col > 0 {
			if e.ColFixed {
				out = "$"
			}
			out += grid.ColName(e.Col)
		}
		if e.Row > 0 {
			if e.RowFixed {
				out += "$"
			}
			out += fmt.Sprint(e.Row)
		}
		return out
	}
	out := name(from)
	if from != till || from.Row == 0 || from.Col == 0 {
		out += ":" + name(till)
	}
	if sheet != "" {
		out = grid.QuoteSheet(sheet) + "!" + out
	}
	return out
}

// An end of a reference on its way.
type end struct {
	Place
	was      Place // at the start
	rowFixed bool  // or of no cell
	colFixed bool
	own      bool // on the formula's own sheet
	dr, dc   int  // how far from the cell it was, at the start
}

// ref leads a reference from step to step.
func (c *copied) ref(sheet string, from, till formula.End) (Place, Place, error) {
	home := c.at[0]
	on := sheet
	if on == "" {
		on = home.Sheet
	}
	make := func(e formula.End) end {
		p := Place{on, e.Row, e.Col}
		none := home.Row == 0
		return end{Place: p, was: p, rowFixed: e.RowFixed || none, colFixed: e.ColFixed || none,
			own: !none && strings.EqualFold(on, home.Sheet), dr: e.Row - home.Row, dc: e.Col - home.Col}
	}
	a, b := make(from), make(till)
	one := from == till && from.Row > 0 && from.Col > 0
	for k := range c.way.steps {
		if one {
			p, err := c.step(k, a, a, true)
			if err != nil {
				return p, p, err
			}
			a.Place = p
			continue
		}
		if c.parted(k, a.Place, b.Place) {
			return a.Place, b.Place, errParted
		}
		p, err := c.step(k, a, b, false)
		if err != nil {
			return p, p, err
		}
		q, err := c.step(k, b, a, false)
		if err != nil {
			return q, q, err
		}
		// A sum from a fixed row to the cell's own may turn over in a sort.
		turned := (p.Row-q.Row)*(a.Row-b.Row) < 0 && (!c.down || a.rowFixed == b.rowFixed)
		if !strings.EqualFold(p.Sheet, q.Sheet) || turned || (p.Col-q.Col)*(a.Col-b.Col) < 0 {
			return p, q, errMixed
		}
		a.Place, b.Place = p, q
	}
	if one {
		return a.Place, a.Place, nil
	}
	return a.Place, b.Place, nil
}

// parted tells whether the k-th step cuts or pastes over some cells of a range
// and not the others.
func (f *filler) parted(k int, a, b Place) bool {
	s := f.way.steps[k]
	if a.Row == 0 || a.Col == 0 {
		return false // whole columns or rows are the same ones, whatever is cut from them
	}
	r := Area{a.Sheet, min(a.Row, b.Row), min(a.Col, b.Col), max(a.Row, b.Row), max(a.Col, b.Col)}
	for _, x := range flat([]step{s}) {
		if x.Moved == nil || !strings.EqualFold(x.Moved.From.Sheet, a.Sheet) && !strings.EqualFold(x.Moved.Sheet, a.Sheet) {
			continue
		}
		if s.Moved != nil {
			in, some := shared(r, s.Moved.From)
			_, over := shared(r, s.Moved.to())
			return (some || over) && in != r
		}
		return s.Both.parted(r) // made at both ends of a way: the cells tell
	}
	return false
}

// parted tells whether the cells of an area are in other columns than those
// above them now, or some are gone though their lines are not.
func (b *bothStep) parted(a Area) bool {
	if (a.Row2-a.Row1+1)*(a.Col2-a.Col1+1) > 50_000 {
		return true
	}
	for col := a.Col1; col <= a.Col2; col++ {
		var at Place
		for row := a.Row1; row <= a.Row2; row++ {
			p, ok := b.place(Place{a.Sheet, row, col}, asRow)
			if !ok {
				_, r := b.place(Place{Sheet: a.Sheet, Row: row}, asRow)
				_, c := b.place(Place{Sheet: a.Sheet, Col: col}, asRow)
				if r && c {
					return true
				}
				continue
			}
			if at.Col > 0 && (p.Col != at.Col || p.Sheet != at.Sheet) {
				return true
			}
			at = p
		}
	}
	return false
}

// step leads one end of a reference, whose other end is other, over the k-th
// step.
func (c *copied) step(k int, x, other end, one bool) (Place, error) {
	s := c.way.steps[k]
	home, now := c.at[k], c.at[k+1]
	if c.lines {
		return c.line(k, x, other, one)
	}
	var moved *block // the cell's own rows were sorted
	if home.Row > 0 && !c.stays {
		moved = c.hull(k, home.Sheet, home.Col).at(home.Row)
	}
	if c.stays && home.Row > 0 && x.Row > 0 && !x.rowFixed {
		if at, ok := s.through(home, asFrame); !ok || at != now { // sorted itself, once
			return x.Place, errSorted
		}
	}
	if moved == nil || x.Row == 0 {
		return c.still(k, x, other, one)
	}
	if moved.mixed {
		return x.Place, errMixed
	}
	ownRow := x.own && x.dr == 0 && x.Row == home.Row
	lo, hi := min(x.Row, other.Row), max(x.Row, other.Row)
	// A block that a range takes in whole is the same one, sorted.
	kept := func() (Place, bool) {
		if one {
			if h := c.hull(k, x.Sheet, x.Col); h == nil || len(h.blocks) == 0 || x.Row < h.lo || x.Row > h.hi {
				p, err := c.place(k, x.Place)
				return p, err == nil
			}
			return Place{}, false
		}
		for _, r := range []int{lo, hi} {
			if b := c.hull(k, x.Sheet, x.Col).at(r); b != nil && (lo > b.first || hi < b.last) {
				return Place{}, false
			}
		}
		p, err := c.nearest(k, x, other)
		return p, err == nil
	}
	if !c.down {
		switch {
		case ownRow && (one || other.Row == x.Row) && !x.rowFixed:
			p, ok := c.column(k, x.Place)
			if !ok {
				return c.nearestColumn(k, x, other, now)
			}
			p.Row = now.Row
			return p, nil
		case x.own && !x.rowFixed:
			if p, ok := kept(); ok && (!other.rowFixed || one || c.sorted(k, x, lo, hi)) {
				return p, nil
			}
			return x.Place, errSorted
		}
		return c.nearest(k, x, other)
	}
	if x.rowFixed {
		return c.nearest(k, x, other)
	}
	// As far from the cell as it was.
	p, ok := c.column(k, x.Place)
	if !ok {
		if !ownRow {
			return x.Place, errGone
		}
		return c.nearestColumn(k, x, other, now)
	}
	if ownRow {
		p.Row = now.Row
		return p, nil
	}
	far := x.Row - home.Row
	for r, rows := moved.first, c.filled(k); r <= moved.last; r++ {
		if x.dr != 0 && !rows[r] { // the first of them has another formula, or none
			return x.Place, errSorted
		}
	}
	if moved.whole {
		at, err := c.place(k, x.Place)
		switch {
		case err == nil:
			if x.own && c.lost(k, x, home) {
				return x.Place, errAmong
			}
			p.Row = now.Row + at.Row - (moved.min + home.Row - moved.first)
		case x.own && (far == 1 || far == -1):
			p.Row = now.Row + far
		default:
			return x.Place, err
		}
	} else {
		if !x.own || far != 1 && far != -1 {
			return x.Place, errAmong
		}
		// The one beside it, unless that one was put in.
		p.Row = now.Row + far
		if _, ok := s.back().to(p); !ok {
			return x.Place, errAmong
		}
	}
	if p.Row < 1 || p.Row > MaxRows {
		return x.Place, errGone
	}
	return p, nil
}

// sorted tells whether a range has all rows that were sorted.
func (c *copied) sorted(k int, x end, lo, hi int) bool {
	h := c.hull(k, x.Sheet, x.Col)
	return h != nil && lo <= h.lo && hi >= h.hi
}

// still leads an end where the cell itself was not sorted: to what stood there,
// or in rows that were sorted to the place.
func (c *copied) still(k int, x, other end, one bool) (Place, error) {
	s, home := c.way.steps[k], c.at[k]
	relRow, relCol := x.own && !x.rowFixed && x.Row > 0, x.own && !x.colFixed && x.Col > 0
	p, err := c.place(k, x.Place)
	if h := c.hull(k, x.Sheet, x.Col); !one && h != nil {
		p, err = c.nearest(k, x, other) // the rows sorted within it are the same ones
		if err == errGone {
			_, err = c.place(k, x.Place)
		}
	}
	if err == nil {
		if c.down && relRow && c.lost(k, x, home) || c.across && relCol && c.lostAcross(k, x, home) || c.came(k, x, other, home, p) {
			return p, errAmong
		}
		if !one && home.Row > 0 && c.edge(k, x, other, p) {
			return p, errEdge
		}
		return p, nil
	}
	if err == errGone {
		// A running total reads the next one that is left.
		_, rowThere := s.to(Place{Sheet: x.Sheet, Row: x.Row})
		colThere := !c.columnGone(k, x)
		next := x.Place
		switch {
		case c.down && relRow && (x.dr == 1 || x.dr == -1) && !rowThere && x.Row != home.Row && c.filled(k)[x.Row]:
			for next.Row+x.dr > 0 && next.Row+x.dr <= MaxRows {
				next.Row += x.dr
				if p, ok := s.to(next); ok {
					return p, nil
				}
			}
		case c.across && relCol && (x.dc == 1 || x.dc == -1) && !colThere && x.Col != home.Col && c.filledAcross(k, x.Col):
			for range c.of.Cols() {
				next.Col += x.dc
				if next.Col < 1 || next.Col > MaxCols {
					break
				}
				if p, ok := s.to(next); ok {
					return p, nil
				}
			}
		}
		if c.down && relRow && x.dr != 0 && (!rowThere || colThere) || c.across && relCol && x.dc != 0 && (!colThere || rowThere) {
			return x.Place, errGone
		}
	}
	if one {
		return p, err
	}
	return c.nearest(k, x, other)
}

// came tells whether, for a formula filled over several cells, lines came between
// the cell and what it reads so many lines away. A running total, which reads what
// the same command gave the cell beside it, goes on from that; and what lies
// wholly before all the cells or after them is no part of a run they go along.
func (c *copied) came(k int, x, other end, home, p Place) bool {
	now := c.at[k+1]
	if home.Row == 0 || !x.own || p.Sheet != now.Sheet {
		return false
	}
	way := Way{steps: c.way.steps[k : k+1]}
	between := func(from, to int, at func(int) Place) bool {
		for i := min(from, to) + 1; i < max(from, to); i++ {
			if way.brings(at(i)) {
				return true
			}
		}
		return false
	}
	inCols := c.of.C1 <= x.was.Col && x.was.Col <= c.of.C2
	inRows := c.of.R1 <= x.was.Row && x.was.Row <= c.of.R2
	return c.down && !x.rowFixed && x.Row > 0 && x.dr != 0 && min(x.dr, other.dr) < c.of.Rows() && max(x.dr, other.dr) > -c.of.Rows() && abs(p.Row-now.Row) != abs(x.Row-home.Row) &&
		!(abs(x.dr) == 1 && inCols && c.filled(k)[x.Row]) &&
		between(p.Row, now.Row, func(i int) Place { return Place{p.Sheet, i, p.Col} }) ||
		c.across && !x.colFixed && x.Col > 0 && x.dc != 0 && min(x.dc, other.dc) < c.of.Cols() && max(x.dc, other.dc) > -c.of.Cols() && abs(p.Col-now.Col) != abs(x.Col-home.Col) &&
			!(abs(x.dc) == 1 && inRows && c.filledAcross(k, x.Col)) &&
			between(p.Col, now.Col, func(i int) Place { return Place{p.Sheet, p.Row, i} })
}

func abs(n int) int { return max(n, -n) }

// edge tells whether a line came right beside a range, at its end x: a last row
// put back below those a total adds up.
func (c *copied) edge(k int, x, other end, p Place) bool {
	way, home := Way{steps: c.way.steps[k : k+1]}, c.at[k]
	if p.Row == 0 || p.Col == 0 {
		return false
	}
	if x.Row != other.Row && (x.rowFixed || !x.own || x.Row != home.Row) {
		q := p
		if q.Row--; x.Row > other.Row {
			q.Row += 2
		}
		if q.Row > 0 && q.Row <= MaxRows && way.brings(q) {
			return true
		}
	}
	if x.Col != other.Col && (x.colFixed || !x.own || x.Col != home.Col) {
		q := p
		if q.Col--; x.Col > other.Col {
			q.Col += 2
		}
		return q.Col > 0 && q.Col <= MaxCols && way.brings(q)
	}
	return false
}

func (c *copied) columnGone(k int, x end) bool {
	_, ok := c.way.steps[k].to(Place{Sheet: x.Sheet, Col: x.Col})
	return !ok
}

// line leads an end in the formula of whole columns, given for their first
// cell: it says the same for every row of them, or cannot be led.
func (c *copied) line(k int, x, other end, one bool) (Place, error) {
	s, now := c.way.steps[k], c.at[k+1]
	down := c.of.R2 == MaxRows
	rel, far := x.Row > 0 && !x.rowFixed, x.dr != 0
	if !down {
		rel, far = x.Col > 0 && !x.colFixed, x.dc != 0
	}
	if !rel {
		return c.nearest(k, x, other)
	}
	for _, y := range flat([]step{s}) {
		if y.Moved != nil || y.Lines != nil && (y.Lines.To > 0 || y.Lines.Cols != down && (far || !x.own)) {
			return x.Place, errAmong
		}
	}
	if down {
		p, ok := s.to(Place{Sheet: x.Sheet, Col: x.Col})
		if !ok {
			return c.nearestColumn(k, x, other, now)
		}
		p.Row = x.Row
		return p, nil
	}
	p, ok := s.to(Place{Sheet: x.Sheet, Row: x.Row})
	if !ok {
		return x.Place, errGone
	}
	p.Col = x.Col
	return p, nil
}

// filled are the rows, before the k-th step, of the cells given the formula, in
// the cell's own column.
func (c *copied) filled(k int) map[int]bool {
	key := fillAt{hullAt{k, strings.ToLower(c.at[0].Sheet), c.at[0].Col}, c.of}
	if out, ok := c.fills[key]; ok {
		return out
	}
	out := map[int]bool{}
	for r := c.of.R1; r <= c.of.R2; r++ {
		p, ok := Place{c.at[0].Sheet, r, c.at[0].Col}, true
		for j := 0; j < k && ok; j++ {
			p, ok = c.home(c.way.steps[j], p)
		}
		if ok {
			out[p.Row] = true
		}
	}
	c.fills[key] = out
	return out
}

// lost tells whether rows of those filled are taken out between the cell and
// what it reads two or more rows away.
func (c *copied) lost(k int, x end, home Place) bool {
	if x.dr >= -1 && x.dr <= 1 {
		return false
	}
	key := fillAt{hullAt{k, strings.ToLower(c.at[0].Sheet), c.at[0].Col}, c.of}
	gone, ok := c.gone[key]
	if !ok {
		for r := range c.filled(k) {
			if _, ok := c.home(c.way.steps[k], Place{home.Sheet, r, home.Col}); !ok {
				gone = append(gone, r)
			}
		}
		slices.Sort(gone)
		c.gone[key] = gone
	}
	i, _ := slices.BinarySearch(gone, min(x.Row, home.Row)+1)
	return i < len(gone) && gone[i] < max(x.Row, home.Row)
}

// filledAcross tells whether a column, before the k-th step, is one of those of
// the cells given the formula.
func (c *copied) filledAcross(k, col int) bool {
	upto := Way{steps: c.way.steps[:k]}
	home := c.at[0]
	p, ok := upto.From(Place{Sheet: c.at[k].Sheet, Col: col})
	return ok && strings.EqualFold(p.Sheet, home.Sheet) && c.of.C1 <= p.Col && p.Col <= c.of.C2
}

func (c *copied) lostAcross(k int, x end, home Place) bool {
	if x.dc >= -1 && x.dc <= 1 {
		return false
	}
	for col := min(x.Col, home.Col) + 1; col < max(x.Col, home.Col); col++ {
		if c.filledAcross(k, col) {
			if _, ok := c.way.steps[k].to(Place{Sheet: home.Sheet, Col: col}); !ok {
				return true
			}
		}
	}
	return false
}

// nearest is where an end of a range stands, or what is left of it nearest to
// that end. A block of sorted rows that begins or ends there still does.
func (c *filler) nearest(k int, x, other end) (Place, error) {
	s := c.way.steps[k]
	toward := func(a, b int) int { return min(1, max(-1, b-a)) }
	p := x.Place
	for {
		b := c.hull(k, p.Sheet, p.Col).at(p.Row)
		if b == nil {
			to, err := c.place(k, p)
			if err == nil && c.beside(k, x, other, to) {
				return to, errAmong
			}
			if err == nil || err != errGone {
				return to, err
			}
		} else if !b.mixed {
			lo, hi := min(x.Row, other.Row), max(x.Row, other.Row)
			top, end := x.Row < other.Row && lo <= b.first, x.Row > other.Row && hi >= b.last
			if top || end {
				if !b.closed {
					return p, errAmong
				}
				to, _ := c.column(k, p)
				if to.Row, to.Col = b.min, b.col; end {
					to.Row = b.max
				}
				return to, nil
			}
			return c.place(k, p)
		} else {
			return p, errMixed
		}
		dr, dc := toward(p.Row, other.Row), toward(p.Col, other.Col)
		switch {
		case dr == 0 && dc == 0:
			return p, errGone
		case dr != 0 && dc != 0: // which of them is gone
			if _, ok := s.to(Place{Sheet: p.Sheet, Row: p.Row}); ok {
				dr = 0
			}
		}
		if dr != 0 {
			p.Row += dr
		} else {
			p.Col += dc
		}
	}
}

// beside tells whether a row that was put in stands right above or below a
// range, where rows were sorted too: it may have been put in within it.
func (c *filler) beside(k int, x, other end, to Place) bool {
	s := c.way.steps[k]
	h := c.hull(k, x.Sheet, x.Col)
	if h == nil || s.Both == nil || x.Row == other.Row || x.Row < h.lo || x.Row > h.hi {
		return false
	}
	if to.Row--; x.Row > other.Row {
		to.Row += 2
	}
	if to.Row < 1 || to.Row > MaxRows {
		return false
	}
	return (Way{steps: []step{s}}).brings(to)
}

// nearestColumn is for an end in a row that is known, whose column is gone.
func (c *filler) nearestColumn(k int, x, other end, now Place) (Place, error) {
	for col := x.Col; col != other.Col; {
		if col < other.Col {
			col++
		} else {
			col--
		}
		if p, ok := c.way.steps[k].to(Place{Sheet: x.Sheet, Col: col}); ok {
			p.Row = now.Row
			return p, nil
		}
	}
	return x.Place, errGone
}
