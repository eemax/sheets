package sheets

import (
	"errors"
	"fmt"
	"iter"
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
//   - where no rows were sorted, what it read, as Excel's own editing has it;
//   - rows that were sorted as what they are together: a range over all of them, or a
//     formula filled over all of them that reads so many rows up or down.
//
// One that singles out some of the rows sorted ($B$2, B3 from another row, B2:B4)
// reads a place now and read a row then, or the other way round: unless the two
// are the same, the change is refused. leader.told (internal/cli/rows.go) has the
// same rule for the words of a command.

// filler leads the formulas of one command.
type filler struct {
	way   Way
	hulls map[hullAt]*hull
	fills map[fillAt]map[int]bool
	gone  map[fillAt][]int // rows of those the step takes out
	flat  []step           // all the steps, those within others too
	// The lead it is of; and for one on which rows went whole, that by which the
	// cells went (beside.go).
	lead, narrow *lead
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
	errSorted = errors.New("reads some of the rows that were sorted, and not all: whether the place is meant or what stood there cannot be told")
	errOrder  = errors.New("goes by the order of the rows, which is another now")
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

// place is where a place stands after the k-th step. One among rows that were
// sorted is told only where the row that stood there still does.
func (f *filler) place(k int, x Place) (Place, error) {
	s := f.way.steps[k]
	p, err := f.spot(k, x)
	if err != nil {
		return p, err
	}
	if x.Row > 0 && x.Col == 0 {
		return p, f.lined(k, x, x)
	}
	if f.hull(k, x.Sheet, x.Col).at(x.Row) != nil {
		if to, ok := s.to(x); !ok || to != p {
			return p, errSorted
		}
	}
	return p, nil
}

// lined tells what is wrong with whole rows, from x to other, of which some were
// sorted and others not, or elsewhere now.
func (f *filler) lined(k int, x, other Place) error {
	lo, hi := min(x.Row, other.Row), max(x.Row, other.Row)
	for _, y := range flat(f.way.steps[k : k+1]) {
		if y.Sorted == nil {
			continue
		}
		of := y.Sorted.of()
		for _, col := range []int{of.Col1, of.Col2} {
			h := f.hull(k, x.Sheet, col)
			for r := lo; h != nil && r <= min(hi, h.hi); r++ {
				b := h.at(r)
				if b == nil || lo <= b.first && b.last <= hi {
					continue
				}
				if to, ok := f.way.steps[k].to(Place{x.Sheet, r, col}); !ok || b.mixed || !b.whole || to.Row != b.min+r-b.first {
					return errSorted
				}
			}
		}
	}
	return nil
}

// spot is where a place of the sheet stands after the k-th step, with a sort going
// on within it, whatever row stands there.
func (f *filler) spot(k int, x Place) (Place, error) {
	s := f.way.steps[k]
	if x.Row > 0 && x.Col == 0 && s.Sorted != nil {
		return x, nil
	}
	b := f.hull(k, x.Sheet, x.Col).at(x.Row)
	switch {
	case b == nil:
		p, ok := s.to(x)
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
	sorted bool // it stands in rows that were sorted, or reads some
}

// cell leads the formula of a cell at p, one of those of. Row 0: of a sheet.
func (f *filler) cell(text string, p Place, of grid.Range) (string, error) {
	c := &copied{filler: f, of: of, down: of.R2 > of.R1, across: of.C2 > of.C1}
	c.lines = p.Row > 0 && (of.R1 == 1 && of.R2 == MaxRows || of.C1 == 1 && of.C2 == MaxCols)
	c.at = []Place{p}
	for _, s := range f.way.steps {
		if c.lines {
			line := Place{Sheet: p.Sheet, Col: p.Col}
			if of.R2 < MaxRows {
				line = Place{Sheet: p.Sheet, Row: p.Row}
				if s.sorts(p.Sheet) {
					return "", errSorted
				}
			}
			to, ok := s.to(line)
			if !ok {
				return "", errGone
			}
			p = Place{to.Sheet, max(to.Row, 1), max(to.Col, 1)}
		} else {
			var ok bool
			if p, ok = s.to(p); !ok {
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
		a, b, stays := c.byPlace(sheet, from, till)
		var err error
		if !stays {
			a, b, err = c.ref(sheet, from, till)
		}
		if err == nil && c.tears(sheet, from, till) {
			err = errSorted
		}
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
	if by := byOrder(text); by != nothing && f.sorts() && (c.sorted || by == anywhere) && !(by == numbered && c.all()) {
		return "", errOrder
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
	if home.Row > 0 {
		moved = c.hull(k, home.Sheet, home.Col).at(home.Row)
	}
	c.sorted = c.sorted || moved != nil || c.among(k, x, other)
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
			p, err := c.place(k, x.Place) // where the cell's row and that one are where they were
			return p, err == nil && now == home && p == x.Place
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
			return c.ownRow(k, x, other, now)
		case x.own && !x.rowFixed:
			if p, ok := kept(); ok && (!other.rowFixed || one || c.takesAll(k, x, lo, hi)) {
				return p, nil
			}
			return x.Place, errSorted
		}
		return c.nearest(k, x, other)
	}
	if x.rowFixed {
		if !one && x.own && !other.rowFixed && !c.over(k, moved) { // a running total of some of them
			return x.Place, errSorted
		}
		if one || !x.own || !c.over(k, moved) || !c.edgeOf(k, x) {
			return c.nearest(k, x, other)
		}
		if !moved.closed { // from the first of the rows down to each, or up from the last
			return x.Place, errAmong
		}
		p, err := c.spot(k, x.Place)
		if b := c.hull(k, x.Sheet, x.Col).at(x.Row); b != nil && !b.whole && !b.mixed {
			p, _ = c.column(k, x.Place)
			if p.Row, err = b.min, nil; x.Row == b.last {
				p.Row = b.max
			}
		}
		return p, err
	}
	if ownRow {
		return c.ownRow(k, x, other, now)
	}
	// As far from the cell as it was.
	p, ok := c.column(k, x.Place)
	if !ok {
		return x.Place, errGone
	}
	if !x.own { // rows of another sheet: whether they go with those sorted
		return c.unmoved(k, x)
	}
	far := x.Row - home.Row
	if x.dr != 0 && !c.over(k, moved) { // the first of them has another formula, or none
		return x.Place, errSorted
	}
	if moved.whole {
		at, err := c.spot(k, x.Place)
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

// ownRow leads an end in the cell's own row, which was sorted: with it, where what
// it reads went along too.
func (c *copied) ownRow(k int, x, other end, now Place) (Place, error) {
	p, ok := c.column(k, x.Place)
	if !ok {
		return c.nearestColumn(k, x, other, now)
	}
	if q, ok := c.way.steps[k].to(x.Place); ok && q.Row != now.Row {
		return x.Place, errSorted
	}
	p.Row = now.Row
	return p, nil
}

// unmoved leads what a formula given to rows that were sorted reads row by row on
// another sheet: where each still stands beside the same one.
func (c *copied) unmoved(k int, x end) (Place, error) {
	p, err := c.place(k, x.Place)
	if home, now := c.at[k], c.at[k+1]; err == nil && p.Row-now.Row != x.Row-home.Row {
		return p, errSorted
	}
	return p, err
}

// over tells whether the formula was given to all the rows of a block.
func (c *copied) over(k int, b *block) bool {
	rows := c.filled(k)
	for r := b.first; r <= b.last; r++ {
		if !rows[r] {
			return false
		}
	}
	return true
}

// all is over for every block that was sorted.
func (c *copied) all() bool {
	for k := range c.way.steps {
		if b := c.hull(k, c.at[k].Sheet, c.at[k].Col).at(c.at[k].Row); b != nil && !c.over(k, b) {
			return false
		}
	}
	return true
}

// edgeOf tells whether a row is the first or the last of a block, or in none.
func (c *copied) edgeOf(k int, x end) bool {
	b := c.hull(k, x.Sheet, x.Col).at(x.Row)
	return b == nil || x.Row == b.first || x.Row == b.last
}

// among tells whether a range has any row that was sorted.
func (c *copied) among(k int, x, other end) bool {
	if x.Row == 0 {
		return c.way.steps[k].sorts(x.Sheet)
	}
	for _, col := range []int{x.Col, other.Col} {
		if h := c.hull(k, x.Sheet, col); h != nil && min(x.Row, other.Row) <= h.hi && max(x.Row, other.Row) >= h.lo {
			return true
		}
	}
	return false
}

// sorts tells whether a step sorts rows of a sheet, or a filler's way any.
func (s step) sorts(sheet string) bool {
	return slices.ContainsFunc(flat([]step{s}), func(x step) bool {
		return x.Sorted != nil && strings.EqualFold(x.Sorted.Area.Sheet, sheet)
	})
}

func (f *filler) sorts() bool {
	return slices.ContainsFunc(f.flat, func(x step) bool { return x.Sorted != nil })
}

// takesAll tells whether a range has all rows that were sorted.
func (c *copied) takesAll(k int, x end, lo, hi int) bool {
	h := c.hull(k, x.Sheet, x.Col)
	return h != nil && lo <= h.lo && hi >= h.hi
}

// still leads an end where the cell itself was not sorted: to what stood there,
// or in rows that were sorted to the place.
func (c *copied) still(k int, x, other end, one bool) (Place, error) {
	s, home := c.way.steps[k], c.at[k]
	relRow, relCol := x.own && !x.rowFixed && x.Row > 0, x.own && !x.colFixed && x.Col > 0
	p, err := c.place(k, x.Place)
	if err == errSorted && c.down && relRow {
		// The row it reads was sorted among those the formula was given to.
		if b := c.hull(k, x.Sheet, x.Col).at(x.Row); b != nil && b.whole && !b.mixed && c.over(k, b) {
			p, err = c.spot(k, x.Place)
		}
	}
	if err == errSorted && one {
		return p, err
	}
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

// landed tells whether what stands at p, beside where x is now, was cut elsewhere
// and pasted there, and not the range beside it.
func (f *filler) landed(k int, x, p Place) bool {
	s := f.way.steps[k]
	if !slices.ContainsFunc(flat([]step{s}), func(y step) bool { return y.Moved != nil }) {
		return false
	}
	was, ok := s.back().to(p)
	to, there := s.to(x)
	return ok && there && was != p && (!strings.EqualFold(was.Sheet, x.Sheet) || (was.Row < x.Row) != (p.Row < to.Row) || (was.Col < x.Col) != (p.Col < to.Col) ||
		(was.Row > x.Row) != (p.Row > to.Row) || (was.Col > x.Col) != (p.Col > to.Col))
}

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
		if q.Row > 0 && q.Row <= MaxRows && (way.brings(q) || c.landed(k, x.Place, q)) {
			return true
		}
	}
	if x.Col != other.Col && (x.colFixed || !x.own || x.Col != home.Col) {
		q := p
		if q.Col--; x.Col > other.Col {
			q.Col += 2
		}
		return q.Col > 0 && q.Col <= MaxCols && (way.brings(q) || c.landed(k, x.Place, q))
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
			p, ok = c.way.steps[j].to(p)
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
			if _, ok := c.way.steps[k].to(Place{home.Sheet, r, home.Col}); !ok {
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
	if p.Col == 0 {
		if err := c.lined(k, p, other.Place); err != nil {
			return p, err
		}
	}
	if x.Row != other.Row {
		first, last := x.Place, other.Place
		if first.Row > last.Row {
			first, last = last, first
		}
		_, there := s.to(first)
		if _, ok := s.to(last); !ok || !there { // all of a query's result that is another now
			a, ok1 := s.through(first, asFirst)
			b, ok2 := s.through(last, asLast)
			if ok1 && ok2 {
				if x.Row == first.Row {
					return a, nil
				}
				return b, nil
			}
		}
	}
	for {
		b := c.hull(k, p.Sheet, p.Col).at(p.Row)
		if b == nil {
			to, err := c.spot(k, p)
			if err == nil && c.beside(k, x, other, to) {
				return to, errAmong
			}
			if err == nil || err != errGone {
				return to, err
			}
			_, row := s.to(Place{Sheet: p.Sheet, Row: p.Row})
			_, col := s.to(Place{Sheet: p.Sheet, Col: p.Col})
			if row && col && p.Row > 0 && p.Col > 0 { // the cell itself, not its row or column
				return p, errGone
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
			to, err := c.spot(k, p)
			if err == nil && !c.same(k, b, p, lo, hi) {
				err = errSorted
			}
			return to, err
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

// same tells whether the rows of a block from lo to hi are those that stand in
// their places now, in whatever order.
func (c *filler) same(k int, b *block, p Place, lo, hi int) bool {
	lo, hi = max(lo, b.first), min(hi, b.last)
	for r := lo; r <= hi; r++ {
		to, ok := c.way.steps[k].to(Place{p.Sheet, r, p.Col})
		if at := to.Row - b.min + b.first; !ok || !b.whole || at < lo || at > hi {
			return false
		}
	}
	return true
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

// How a formula goes by the order of rows, whatever it reads.
type order byte

const (
	nothing  order = iota
	numbered       // the row it stands in: ROW()
	within         // in a range: INDEX(A2:A9,3), a lookup in a sorted list
	anywhere       // by a number or a text: OFFSET, INDIRECT
)

func byOrder(text string) (by order) {
	if !strings.Contains(text, "(") {
		return nothing
	}
	for name, words := range calls(text) {
		word := func(i int) string {
			if i >= len(words) {
				return ""
			}
			return strings.ToUpper(strings.TrimSpace(words[i]))
		}
		exact := func(i int) bool { return slices.Contains([]string{"0", "FALSE", "FALSE()"}, word(i)) }
		is := nothing
		switch name {
		case "INDIRECT", "OFFSET", "ADDRESS":
			return anywhere
		case "CHOOSEROWS", "TAKE", "DROP", "CELL", "LOOKUP", "HLOOKUP", "GETPIVOTDATA",
			"NPV", "IRR", "MIRR", "SERIESSUM": // these take their values one after another
			is = within
		case "INDEX":
			// The row a value was found in, and no other.
			if found := word(1); found != "0" && !isMatch(found) {
				is = within
			}
		case "VLOOKUP":
			if !exact(3) {
				is = within
			}
		case "MATCH":
			if !exact(2) {
				is = within
			}
		case "XMATCH":
			if len(words) > 2 {
				is = within
			}
		case "XLOOKUP":
			if len(words) > 4 {
				is = within
			}
		case "ROW", "ROWS", "SEQUENCE":
			is = numbered
		default:
			if !formula.IsFunction(name) { // one that is not known, or a name for one
				is = within
			}
		}
		by = max(by, is)
	}
	return by
}

// isMatch tells whether a word is one MATCH( ) and nothing more.
func isMatch(word string) bool {
	for _, name := range []string{"MATCH(", "XMATCH("} {
		if in, ok := strings.CutPrefix(word, name); ok {
			return len(strings.Join(arguments(in), ","))+1 == len(in)
		}
	}
	return false
}

// calls gives each call of a formula, and what is in its brackets.
func calls(text string) iter.Seq2[string, []string] {
	return func(yield func(string, []string) bool) {
		names, from := formula.Calls(text), 0
		up := strings.ToUpper(text)
		for _, name := range names {
			at := strings.Index(up[from:], name+"(")
			if at < 0 { // written in another way: what it is given is not known
				if !yield(name, nil) {
					return
				}
				continue
			}
			from += at + len(name) + 1
			if !yield(name, arguments(up[from:])) {
				return
			}
		}
	}
}

// arguments are those of a call, up to its ).
func arguments(text string) (out []string) {
	depth, from, quote := 0, 0, byte(0)
	for i := 0; i < len(text); i++ {
		switch c := text[i]; {
		case quote != 0:
			if c == quote {
				quote = 0
			}
		case c == '"' || c == '\'':
			quote = c
		case c == '(' || c == '{':
			depth++
		case c == ')' && depth == 0:
			return append(out, text[from:i])
		case c == ')' || c == '}':
			depth--
		case c == ',' && depth == 0:
			out, from = append(out, text[from:i]), i+1
		}
	}
	return append(out, text[from:])
}
