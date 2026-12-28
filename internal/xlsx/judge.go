package xlsx

import (
	"fmt"
	"math"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// The engine's answer for a formula holds only when it holds for
// everything the formula reads, and the judge checks that, through the
// graph of what reads what:
//
//   - the formula is computable at all (see computable) and the engine
//     computes it without meeting anything it cannot (a function it does
//     not have, a link to another workbook, a date written in a way only
//     Excel's language setting decides);
//   - it is not in, and does not read, a circular reference;
//   - where Excel stored a result the engine recomputes on the way, the
//     engine agrees with it;
//   - the same holds for everything it reads.

type judge struct {
	eng      *engine.Engine
	g        *cycleGraph
	cycle    map[*formulaAt]bool // in or reading a circular reference
	members  []*formulaAt        // in one
	rs       *resolver
	fresh    map[*formulaAt]bool // results being recomputed: none to check against
	frozen   map[*formulaAt]bool // taken at their stored results (see calcPlan)
	veto     map[*formulaAt]string
	plan     calcPlan
	native   func(j *judge, f *formulaAt) (grid.Cell, bool)
	stored   func(f *formulaAt) (grid.Cell, bool)
	deadline time.Time
	late     bool // the deadline passed while there was still something to work out
	// leave tells of the formulas left out before, which are not tried again; nil: none.
	leave func(f *formulaAt) bool
	did   int // how many of fresh have a result
	// oneCell tells whether a cell anchors a legacy array formula in one
	// cell (see oneCellNote); nil where none is told.
	oneCell func(sheet string, row, col int) bool
	// blocked tells whether a dynamic array shows #SPILL!, which is what
	// other formulas then read there; nil where none is told.
	blocked func(f *formulaAt) bool
	// dynamic tells whether a cell holds a dynamic array, for tooLarge; nil
	// where none is told.
	dynamic func(sheet string, row, col int) bool

	work    *work.Work             // which is told how far it is
	evals   []*judged              // by formula of the graph
	others  map[*formulaAt]*judged // and of others
	asking  map[*formulaAt]bool    // being computed by doubt
	statics []string               // per formula: what static says, of those it was asked of
	asked   []bool
	out     []int8           // per node: 0 not asked, 1 reads another workbook, 2 does not (see outside)
	state   []int8           // per node: 0 not seen, 1 holds, 2 does not, 3 working
	why     map[int32]string // per node that does not hold: why
	cause   []int32          // and which node it comes from, itself or one it reads
}

// judged is the engine's answer for a formula: a value, or err with a
// note saying why there is none.
type judged struct {
	v    grid.Cell
	note string
	err  error
}

// newJudge judges the engine's answers for the formulas of g. The engine
// takes formulas the plan freezes at their stored results, and computes
// aggregates of long ranges natively (see nativeAggregates).
func newJudge(eng *engine.Engine, g *cycleGraph, rs *resolver, fresh map[*formulaAt]bool, plan calcPlan,
	stored func(*formulaAt) (grid.Cell, bool), deadline time.Time) *judge {
	cycle, members := g.cycles()
	j := &judge{work: work.Now(), eng: eng, g: g, cycle: cycle, members: members, rs: rs, fresh: fresh, frozen: plan.frozen, veto: plan.veto, plan: plan, native: plan.native, stored: stored,
		deadline: deadline, evals: make([]*judged, g.n), others: map[*formulaAt]*judged{}, asking: map[*formulaAt]bool{}, state: make([]int8, g.nodes()), why: map[int32]string{}, cause: make([]int32, g.nodes())}
	eng.Watch = func() bool {
		work.Poll()
		return j.over()
	}
	eng.Override = func(sheet string, row, col int) (engine.Value, bool) {
		f := g.formulaIn(sheet, row, col)
		if f == nil {
			return engine.Value{}, false
		}
		if j.isFrozen(f) {
			return cellToCalc(f.stored), true
		}
		if j.blocked != nil && j.blocked(f) {
			return engine.Value{Kind: engine.Error, Str: engine.ErrSpill}, true
		}
		if !j.asking[f] && j.mayDoubt(f) {
			if why := j.doubt(f); why != "" {
				return engine.Unknown("it reads " + refOf(f) + ", whose result is unknown here (" + why + ")"), true
			}
		}
		if j.native != nil && !g.fills[f] {
			if v, ok := j.native(j, f); ok {
				return cellToCalc(v), true
			}
		}
		return engine.Value{}, false
	}
	return j
}

// isFrozen tells whether f is taken at its stored result.
func (j *judge) isFrozen(f *formulaAt) bool {
	if j.plan.frozenNow != nil {
		return j.plan.frozenNow(f)
	}
	is, known := j.frozen[f]
	if !known && j.plan.freezes != nil {
		is = j.plan.freezes(f)
		j.frozen[f] = is
	}
	return is
}

// mayDoubt tells whether f may have an answer from the engine that does not
// hold and yet be read where the graph has no edge for it (INDIRECT). The
// engine is then told so itself, and what reads f is unknown too.
func (j *judge) mayDoubt(f *formulaAt) bool {
	return j.g.loose || j.veto[f] != "" || j.plan.keeps(f) && j.rs.linked(calcOf(f), f.sheet)
}

// doubt says why the engine's answer for f does not hold, by itself: what f
// reads is asked in turn, as the engine reads it.
func (j *judge) doubt(f *formulaAt) string {
	if i, ok := j.g.idOf(f); ok {
		if why := j.static(i); why != "" {
			return why
		}
	}
	if j.leave != nil && j.leave(f) {
		return engine.OutOfTime
	}
	j.asking[f] = true
	defer delete(j.asking, f)
	r := j.judged(j.eng.Compute(f.sheet, f.row, f.col))
	if r.err != nil {
		return r.note
	}
	if why := j.tooLarge(f); why != "" {
		return why
	}
	return j.disagrees(f, r.v)
}

func refOf(f *formulaAt) string {
	return grid.FormatRef(f.sheet, grid.Range{R1: f.row, C1: f.col, R2: f.row, C2: f.col})
}

// outside tells whether f, whose answer does not hold, reads another
// workbook, itself or through formulas whose answers do not hold either.
func (j *judge) outside(f *formulaAt) bool {
	if r := j.evalOf(f); r != nil && r.err != nil && strings.Contains(r.note, "another workbook") {
		return true // read where the graph has no edge for it
	}
	if j.out == nil {
		j.out = make([]int8, j.g.nodes())
	}
	i, ok := j.g.idOf(f)
	return ok && j.outsideNode(i)
}

func (j *judge) outsideNode(v int) bool {
	if j.out[v] != 0 {
		return j.out[v] == 1
	}
	j.out[v] = 2 // until found: a circular reference comes back here
	if v < j.g.n {
		f := j.g.fs[v]
		if j.node(v) {
			return false // known: nothing it reads is in doubt
		}
		if j.rs.linked(calcOf(f), f.sheet) {
			j.out[v] = 1
			return true
		}
	}
	for _, w := range j.g.next(int32(v)) {
		if j.outsideNode(int(w)) {
			j.out[v] = 1
			return true
		}
	}
	return false
}

// result is the engine's answer for f, computed once.
func (j *judge) result(f *formulaAt) *judged {
	if r := j.evalOf(f); r != nil {
		return r
	}
	var r *judged
	if j.isFrozen(f) {
		r = &judged{v: f.stored}
	} else {
		first := !j.asking[f]
		if first { // it does not read itself: the doubt about it is asked below
			j.asking[f] = true
			defer delete(j.asking, f)
		}
		before := engine.EpochUses()
		r = j.judged(j.eng.Compute(f.sheet, f.row, f.col))
		if j.eng.Date1904 && r.err == nil && engine.EpochUses() != before {
			r = &judged{note: date1904Note, err: errUnsupported}
		}
		if r.err == nil && j.oneCell != nil && j.oneCell(f.sheet, f.row, f.col) {
			if a, done := j.eng.ArrayOf(f.sheet, f.row, f.col); done && a.Rows*a.Cols > 1 {
				r = &judged{note: oneCellNote(a), err: errUnsupported}
			}
		}
		if r.err == nil {
			why := j.tooLarge(f)
			if why == "" && first && j.mayDoubt(f) {
				if i, ok := j.g.idOf(f); ok {
					why = j.static(i)
				}
				if why == "" {
					why = j.disagrees(f, r.v)
				}
			}
			if why != "" {
				r = &judged{note: why, err: errUnsupported}
				j.eng.Forget(f.sheet, f.row, f.col, why) // what INDIRECT reads there is unknown too
			}
		}
		if r.err == nil && r.v.Kind == grid.Error && r.v.Text == "#NAME?" {
			// Say which name Excel does not know.
			isName := func(n string) bool { return j.rs.lookup(n, f.sheet) != nil }
			if unknown := formula.UnknownFunctions(f.text, isName); len(unknown) > 0 {
				r.note = "unknown function " + strings.Join(unknown, ", ")
			}
		}
	}
	if i, ok := j.g.idOf(f); ok {
		j.evals[i] = r
	} else {
		j.others[f] = r
	}
	return r
}

// evalOf is what result gave of f, nil before.
func (j *judge) evalOf(f *formulaAt) *judged {
	if i, ok := j.g.idOf(f); ok {
		return j.evals[i]
	}
	return j.others[f]
}

func (j *judge) judged(v engine.Value) *judged {
	r := judgedOf(v)
	if j.rs.iterate && v.Kind == engine.Error && v.Str == engine.ErrCycle {
		r.note = iterateNote
	}
	return r
}

// judgedOf reads an engine value: unknown ones carry why.
func judgedOf(v engine.Value) *judged {
	if v.Kind == engine.Error {
		switch v.Str {
		case engine.ErrUnsupported:
			return &judged{note: v.Why(), err: errUnsupported}
		case engine.ErrCycle:
			return &judged{note: "it reads a circular reference", err: errUnsupported}
		}
	}
	return &judged{v: calcToCell(v)}
}

// holds reports whether the engine's answer for f can be trusted;
// reason says why not.
func (j *judge) holds(f *formulaAt) (bool, string) {
	i, ok := j.g.idOf(f)
	if !ok {
		return false, "not a formula sheets knows of"
	}
	if j.node(i) {
		return true, ""
	}
	return false, j.why[int32(i)]
}

func (j *judge) node(v int) bool {
	switch j.state[v] {
	case 1:
		return true
	case 2, 3:
		return false // 3: on the path, which cycles were marked to prevent
	}
	if v < j.g.n && j.isFrozen(j.g.fs[v]) {
		j.state[v] = 1 // its stored result stands, whatever it reads
		return true
	}
	j.state[v] = 3
	j.cause[v] = int32(v)
	// What it reads first: a failure there is the cause, and the
	// engine's answer for this formula would be built on it.
	why := j.static(v)
	if why == "" {
		for _, w := range j.g.next(int32(v)) {
			if !j.node(int(w)) {
				why, j.cause[v] = j.why[w], j.cause[w]
				if int(w) < j.g.n && !strings.HasPrefix(why, "it reads ") {
					f := j.g.fs[w]
					why = "it reads " + refOf(f) + ", whose result is unknown here (" + why + ")"
				}
				break
			}
		}
	}
	if why == "" {
		why = j.check(v)
	}
	if why == "" {
		j.state[v] = 1
		return true
	}
	j.why[int32(v)] = why
	j.state[v] = 2
	return false
}

// static judges a formula by its text (nothing for a tree node); "" when
// the engine can compute it.
func (j *judge) static(v int) string {
	if v >= j.g.n {
		return ""
	}
	if j.statics == nil {
		j.statics, j.asked = make([]string, j.g.n), make([]bool, j.g.n)
	}
	if !j.asked[v] {
		j.statics[v], j.asked[v] = j.staticOf(v), true
	}
	return j.statics[v]
}

func (j *judge) staticOf(v int) string {
	f := j.g.fs[v]
	if f.unprefixed {
		return unprefixedNote(f.text)
	}
	if j.cycle[f] {
		if j.rs.iterate {
			return iterateNote
		}
		if !j.rs.precision {
			return "circular reference: Excel cannot compute it"
		}
	}
	if j.rs.precision {
		return precisionNote
	}
	if len(j.rs.tablesOf) > 0 {
		refs, _ := j.rs.valueReads(f)
		if why := j.rs.readsWhatIf(refs); why != "" {
			return why
		}
	}
	// What the calculator cannot do at all says more than why it is not
	// trusted here.
	if ok, why := computable(calcOf(f), j.rs, f.sheet); !ok {
		return why
	}
	return j.veto[f]
}

// unprefixedNote says why a formula stored without a function's prefix
// has no result.
func unprefixedNote(text string) string {
	fns := formula.Unprefixed(text)
	return strings.Join(fns, ", ") + map[bool]string{true: " is", false: " are"}[len(fns) == 1] +
		" stored without the _xlfn. prefix Excel needs, so Excel shows #NAME? until the formula is entered again (sheets check --fix adds it)"
}

// calcOf is the text the engine computes for f.
func calcOf(f *formulaAt) string {
	if f.calc != "" {
		return f.calc
	}
	return f.text
}

// check judges the engine's answer for a formula whose inputs hold
// (nothing for a tree node); "" when it holds.
func (j *judge) check(v int) string {
	if v >= j.g.n {
		return ""
	}
	f := j.g.fs[v]
	if j.left(f) {
		return engine.OutOfTime
	}
	if j.fresh[f] {
		defer j.work.Did()
	}
	r := j.result(f)
	if r.err != nil {
		return r.note
	}
	if j.fresh[f] {
		j.did++
	}
	return j.disagrees(f, r.v)
}

// resume has the judge go on after its time was up, or after a panic: what holds stays, and
// all else is judged again when it is asked for.
func (j *judge) resume() {
	for i, r := range j.evals {
		if r != nil && r.err != nil {
			j.evals[i] = nil
		}
	}
	for f, r := range j.others {
		if r.err != nil {
			delete(j.others, f)
		}
	}
	j.did = 0
	for v, s := range j.state {
		if s != 1 {
			j.state[v] = 0
		} else if v < j.g.n && j.fresh[j.g.fs[v]] {
			j.did++
		}
	}
	j.out, j.late, j.asking = nil, false, map[*formulaAt]bool{}
	j.eng.Resume()
}

// over tells whether the time is up.
func (j *judge) over() bool {
	if !j.late && time.Now().After(j.deadline) {
		j.late = true
	}
	return j.late
}

// left tells whether f is not worked out for want of time, now or before.
func (j *judge) left(f *formulaAt) bool {
	return j.leave != nil && j.leave(f) || !j.isFrozen(f) && j.over()
}

// tooLarge says why a dynamic array's result is not laid out: its cells would be
// empty, and what reads them wrong, so its result is unknown.
func (j *judge) tooLarge(f *formulaAt) string {
	if j.dynamic == nil || !j.fresh[f] || !j.dynamic(f.sheet, f.row, f.col) || j.blocked != nil && j.blocked(f) {
		return ""
	}
	if a, done := j.eng.ArrayOf(f.sheet, f.row, f.col); done && a.Rows*a.Cols > maxSpill {
		return fmt.Sprintf("its result fills %d × %d cells, and sheets lays out at most %d", a.Rows, a.Cols, maxSpill)
	}
	return ""
}

// disagrees says how the engine's answer for f differs from the result Excel
// stored for it, or the one kept though out of date; "" when it does not.
func (j *judge) disagrees(f *formulaAt, v grid.Cell) string {
	volatile := func() bool { return formula.DepsOf(f.text).Volatile }
	if j.plan.keeps(f) && f.staleRes != nil && !agreesCell(v, *f.staleRes) && j.rs.linked(calcOf(f), f.sheet) && !volatile() {
		return "it reads another workbook, and its result, " + show(*f.staleRes) + ", is not what the values this file keeps of that workbook give, " + show(v)
	}
	if j.fresh[f] {
		return ""
	}
	if want, ok := j.stored(f); ok && !agreesCell(v, want) && !volatile() {
		return "the sheets calculator gets " + show(v) + " where Excel stored " + show(want)
	}
	return ""
}

// agreesCell tells whether the engine's value matches a result Excel
// stored, allowing for the last digits of a float.
func agreesCell(got, want grid.Cell) bool {
	if got.Kind != want.Kind {
		return false
	}
	switch want.Kind {
	case grid.Number:
		a, b := got.Num, want.Num
		return a == b || math.Abs(a-b) <= 1e-9*math.Max(1, math.Max(math.Abs(a), math.Abs(b)))
	case grid.Text, grid.Error:
		return got.Text == want.Text
	case grid.Bool:
		return got.Bool == want.Bool
	}
	return true
}

func show(c grid.Cell) string {
	switch c.Kind {
	case grid.Text:
		return strconv.Quote(c.Text)
	case grid.Error:
		return c.Text
	case grid.Bool:
		return strings.ToUpper(strconv.FormatBool(c.Bool))
	case grid.Number:
		return grid.FormatNumber(c.Num)
	}
	return "nothing"
}

// oneCellNote says why an array formula in one cell whose result is
// larger has no value: entered with Ctrl+Shift+Enter, Excel shows the
// result's first value; a dynamic array there shows #SPILL! (or spills),
// and the mark that says a formula is one, tools such as openpyxl drop.
func oneCellNote(a *engine.Arr) string {
	return fmt.Sprintf("it is an array formula in one cell whose result is %d×%d: Excel shows its first value if it was entered with Ctrl+Shift+Enter, "+
		"but spills it (or shows #SPILL!) if it is a dynamic array whose mark was dropped, as openpyxl does; the file cannot tell which", a.Rows, a.Cols)
}

// date1904Note says why a result that reads a date written as text as a
// number (arithmetic on one, VALUE) has no value in a workbook of the 1904
// date system: the calculator reads it as a serial of the 1900 system.
const date1904Note = "it reads a date written as text as a number, and this workbook counts dates in the 1904 system, which the sheets calculator does not do for text"
