package xlsx

import (
	"errors"
	"strings"
	"sync/atomic"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// calc computes formulas whose results a file does not hold, with the
// sheets calculator (internal/engine) over the workbook as read. As when storing results, an
// answer counts only when the judge says it holds (see judge.go).
type calc struct {
	wb   *grid.Workbook
	once fault.Once

	at    map[cellKey]*formulaAt
	j     *judge
	clock *clock
	// open: a question is at work, or was broken off by a panic. leaving: it leaves alone
	// what was left out before the workbook was given away; left tells that one did.
	open, leaving, left bool
	cut                 int    // how many answers there was no time for
	anew                func() // makes anew what is half made, if open
	// known is set once they are there.
	known atomic.Bool
}

// askedTime is how long what is asked of a workbook may calculate, all questions taken
// together that were given no time of their own: once it is up, what is not worked out is
// unknown at once.
const askedTime = time.Minute

// A clock is how much of askedTime is spent.
type clock struct{ spent time.Duration }

func (c *calc) clockOf() *clock {
	if c.clock == nil {
		c.clock = &clock{}
	}
	return c.clock
}

// ask is judge.holds within the time there is: what is left of the minute all share, or of
// what the program gave this question. Only what is sure is kept of an answer. What there was no
// time for is tried again by who comes with time, and what a program ended goes on
// from the results that were there.
func (c *calc) ask(f *formulaAt) (ok bool, why string) {
	w, t := work.Now(), c.clockOf()
	given := w != nil && w.Time > 0
	left := askedTime*patience - t.spent
	if given {
		left = w.Time - w.Used(t)
	}
	c.leaving = c.wb.Late && !(w != nil && w.More)
	if left > 0 && (c.open || c.j.late || c.left && !c.leaving) {
		c.j.resume()
		c.anew()
		c.open, c.left = false, false
	}
	if w != c.j.work {
		c.j.work = w
		w.Begin(len(c.j.fresh) - c.j.did)
	}
	if i, known := c.j.g.idOf(f); !known || c.j.state[i] == 1 || c.j.state[i] == 2 && !c.open {
		ok, why = c.j.holds(f)
	} else if left <= 0 {
		why = engine.OutOfTime
	} else {
		start := time.Now()
		c.j.deadline, c.open = start.Add(left), true
		ok, why = c.j.holds(f)
		c.open = false // not where a panic leaves
		if d := time.Since(start); given {
			w.Use(t, d)
		} else {
			t.spent += d
		}
	}
	if !ok && outOfTime(why) {
		c.cut++
	}
	return ok, why
}

// outOfTime tells whether a reason comes down to the time there was.
func outOfTime(why string) bool { return strings.Contains(why, engine.OutOfTime) }

func (c *calc) Resolve(sheet string, row, col int) (grid.Cell, error) {
	c.once.Do(c.analyse)
	f := c.at[keyOf(sheet, row, col)]
	if f == nil {
		return grid.Cell{}, errUnsupported
	}
	if ok, why := c.ask(f); !ok {
		if outOfTime(why) {
			return grid.Cell{}, grid.ErrLater
		}
		return grid.Cell{}, errUnsupported
	}
	return c.j.result(f).v, nil
}

// cuts is how many answers of a workbook's calculator there was no time for so far: what
// is made of its cells is to be kept only where there were none.
func cuts(wb *grid.Workbook) int {
	if c, _ := wb.Resolver.(*calc); c != nil {
		return c.cut
	}
	return 0
}

// analyse prepares the engine and the judge over the workbook's formulas.
func (c *calc) analyse() {
	var list []*formulaAt
	if c.wb == nil {
		c.wb = &grid.Workbook{}
	}
	for _, s := range c.wb.Sheets {
		s.Each(s.Used(), func(r, col int, cell *grid.Cell) {
			if cell.Formula == "" {
				return
			}
			list = append(list, formulaCell(s.Name, r, col, cell))
		})
	}
	rs := wbResolver(c.wb)
	setCalc(list, rs)
	c.over(list, rs)
}

// formulaCell is a formula cell as the calculator takes it.
func formulaCell(sheet string, row, col int, cell *grid.Cell) *formulaAt {
	return &formulaAt{sheet: sheet, row: row, col: col, text: cell.Formula, pending: cell.Pending, stored: valueOf(*cell), staleRes: staleOf(*cell), unprefixed: cell.Unprefixed}
}

// over prepares them over some formulas, whose calc is set: all, or those that
// one of them stands on.
func (c *calc) over(list []*formulaAt, rs *resolver) {
	c.at = map[cellKey]*formulaAt{}
	pending := map[*formulaAt]bool{}
	for _, f := range list {
		c.at[keyOf(f.sheet, f.row, f.col)] = f
		if f.pending {
			pending[f] = true
		}
	}
	plan := newPlan(list, rs, pending)
	book := &gridBook{wb: c.wb, text: func(sheet string, row, col int, text string) string {
		if f := c.at[keyOf(sheet, row, col)]; f != nil {
			return calcOf(f)
		}
		if sheet == "" { // a name's
			return rs.calcText(&formulaAt{text: text})
		}
		return text
	}}
	g := newCycleGraph(list, readFor(list, rs, false).values, book.arraysIn)
	used := func(sheet string) grid.Range {
		if s := c.wb.Sheet(sheet); s != nil {
			return s.Used()
		}
		return grid.Range{R1: 1, C1: 1}
	}
	native := func() func(j *judge, f *formulaAt) (grid.Cell, bool) {
		return nativeAggregates(func(n string) bool { return c.wb.Sheet(n) != nil }, used, func(j *judge, sheet string, r, col int) (grid.Cell, bool) {
			if f := c.at[keyOf(sheet, r, col)]; f != nil {
				res := j.result(f)
				return res.v, res.err == nil
			}
			if s := c.wb.Sheet(sheet); s != nil {
				return s.Get(r, col), true
			}
			return grid.Cell{}, true
		})
	}
	plan.native = native()
	plan.keepLinked(list, rs, nil)
	eng := engine.New(book)
	eng.Date1904 = c.wb.Date1904
	c.j = newJudge(eng, g, rs, pending, plan, func(f *formulaAt) (grid.Cell, bool) {
		return f.stored, f.stored.Kind != grid.Empty && !f.pending
	}, time.Time{})
	if c.wb.Late {
		c.j.leave = func(f *formulaAt) bool {
			if !c.leaving || !f.pending {
				return false
			}
			c.left = true
			return true
		}
	}
	c.j.work.Begin(len(pending))
	// A dynamic array whose result finds no room shows #SPILL!, and what
	// reads it reads that.
	seen := map[*formulaAt]bool{}
	c.anew = func() {
		clear(seen)
		c.j.native = native()
	}
	c.j.blocked = func(f *formulaAt) bool {
		if b, ok := seen[f]; ok || !f.pending {
			return b
		}
		seen[f] = false // while it is worked out
		s := c.wb.Sheet(f.sheet)
		if s == nil || c.j.cycle[f] {
			return false
		}
		if _, legacy := legacyArray(s, f.row, f.col); legacy {
			return false
		}
		_, _, fill, ok := book.ArrayAt(f.sheet, f.row, f.col)
		if !ok || fill.R1 != f.row || fill.C1 != f.col {
			return false
		}
		eng.Eval(f.sheet, f.row, f.col, calcOf(f))
		if a, done := eng.ArrayOf(f.sheet, f.row, f.col); done && a.Rows*a.Cols > 1 {
			seen[f], _ = spillBlocked(s, tablesIn(s), grid.Range{R1: f.row, C1: f.col, R2: f.row + a.Rows - 1, C2: f.col + a.Cols - 1}, grid.Range(fill), f.row, f.col)
		}
		return seen[f]
	}
	c.j.dynamic = func(sheet string, row, col int) bool {
		s := c.wb.Sheet(sheet)
		if s == nil {
			return false
		}
		if _, legacy := legacyArray(s, row, col); legacy {
			return false
		}
		_, _, fill, ok := book.ArrayAt(sheet, row, col)
		return ok && fill.R1 == row && fill.C1 == col
	}
	c.j.oneCell = func(sheet string, row, col int) bool {
		s := c.wb.Sheet(sheet)
		if s == nil {
			return false
		}
		rg, ok := legacyArray(s, row, col)
		return ok && rg.Rows()*rg.Cols() == 1
	}
	c.known.Store(true) // not where a fault broke it off
}

// afresh has what was worked out done again by who asks next: a fault on the way may have
// left it half done. One caller at a time.
func (c *calc) afresh() {
	if c.known.Swap(false) {
		c.once = fault.Once{}
	}
}

// errUnsupported marks formulas the engine cannot compute although Excel
// can (functions it does not have, links to other workbooks).
var errUnsupported = errors.New("not supported by the sheets calculator")
