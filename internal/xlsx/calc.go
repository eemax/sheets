package xlsx

import (
	"errors"
	"sync/atomic"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
)

// calc computes formulas whose results a file does not hold, with the
// sheets calculator (internal/engine) over the workbook as read. As when storing results, an
// answer counts only when the judge says it holds (see judge.go).
type calc struct {
	wb   *grid.Workbook
	once fault.Once

	at map[cellKey]*formulaAt
	j  *judge
	// spent is how long was calculated already, over all that was asked.
	spent time.Duration
	// known is set once they are there.
	known atomic.Bool
}

// askedTime is how long what is asked of a workbook may calculate, all questions taken
// together: once it is up, what is not worked out is unknown, at once, whoever asks.
const askedTime = time.Minute

// timed gives what is asked the time that is left, until what it returns is called.
func (c *calc) timed() (done func()) {
	start := time.Now()
	c.j.deadline = start.Add(limitOf(askedTime) - c.spent)
	return func() { c.spent += time.Since(start) }
}

// LeftOut tells whether a workbook has formulas whose results were left out for want of
// time, as far as anybody asked.
func LeftOut(wb *grid.Workbook) bool {
	c, _ := wb.Resolver.(*calc)
	return c != nil && (wb.Late || c.known.Load() && c.j.late)
}

func (c *calc) Resolve(sheet string, row, col int) (grid.Cell, error) {
	c.once.Do(c.analyse)
	f := c.at[keyOf(sheet, row, col)]
	if f == nil {
		return grid.Cell{}, errUnsupported
	}
	defer c.timed()()
	if ok, _ := c.j.holds(f); !ok {
		return grid.Cell{}, errUnsupported
	}
	return c.j.result(f).v, nil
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
	g := newCycleGraph(list, readThem(list, rs).values, book.arraysIn)
	used := func(sheet string) grid.Range {
		if s := c.wb.Sheet(sheet); s != nil {
			return s.Used()
		}
		return grid.Range{R1: 1, C1: 1}
	}
	plan.native = nativeAggregates(used, func(j *judge, sheet string, r, col int) (grid.Cell, bool) {
		if f := c.at[keyOf(sheet, r, col)]; f != nil {
			res := j.result(f)
			return res.v, res.err == nil
		}
		if s := c.wb.Sheet(sheet); s != nil {
			return s.Get(r, col), true
		}
		return grid.Cell{}, true
	})
	plan.keepLinked(list, rs, nil)
	eng := engine.New(book)
	eng.Date1904 = c.wb.Date1904
	c.j = newJudge(eng, g, rs, pending, plan, func(f *formulaAt) (grid.Cell, bool) {
		return f.stored, f.stored.Kind != grid.Empty && !f.pending
	}, time.Time{})
	if c.wb.Late {
		c.j.leave = func(f *formulaAt) bool { return f.pending }
	}
	c.j.work.Begin(len(pending))
	// A dynamic array whose result finds no room shows #SPILL!, and what
	// reads it reads that.
	seen := map[*formulaAt]bool{}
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
