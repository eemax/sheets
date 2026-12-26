package xlsx

import (
	"maps"
	"runtime"
	"slices"
	"strings"
	"sync/atomic"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// Reading what all formulas of a workbook read takes longer than most edits do
// besides. So it is done side by side, each formula's text looked through once;
// what an edit read of the workbook it leaves goes on to the next (see
// State.reads), which takes it as it is where the formulas are the same.

// sideBySide has fn work through 0..n in parts, several at once.
func sideBySide(n int, fn func(from, to int)) { sideBySideIn(n, 512, fn) }

func sideBySideIn(n, part int, fn func(from, to int)) {
	workers := min(runtime.GOMAXPROCS(0), (n+part-1)/part)
	if workers < 2 {
		fn(0, n)
		return
	}
	var next atomic.Int64
	var wg fault.Group
	for range workers {
		wg.Go("work side by side", func() {
			for {
				from := int(next.Add(int64(part))) - part
				if from >= n {
					return
				}
				fn(from, min(from+part, n))
			}
		})
	}
	wg.Wait()
}

// readFormula is what one formula reads.
type readFormula struct {
	refs   []formula.Ref // what it may read
	values []formula.Ref // what it reads the values of (see resolver.valueReads)
	always bool          // it may read anything
	whole  bool          // values are all it reads
}

// readAll is what the formulas of a workbook read, as they were read in one go.
type readAll struct {
	keys   []cellKey // by formula
	calc   []string  // the text the calculator computes
	loose  map[int]bool
	linked bool // one of them, or a name, reads another workbook
	spans  bool // one reads across sheets (Jan:Mar!B2)

	once   fault.Once
	reads  []readFormula // until it is settled
	x      *depIndex
	placed fault.Once
	at     map[cellKey]int32 // see place
	let    fault.Once
}

// formulasRead lists the formulas of a workbook as it was opened.
func (s *StreamEditor) formulasRead() []*formulaAt {
	n := 0
	each := func(fn func(sh *grid.Sheet, r, c int, x *grid.Cell)) {
		for _, sh := range s.wb.Sheets {
			sh.Each(sh.Used(), func(r, c int, x *grid.Cell) {
				if x.Formula != "" {
					fn(sh, r, c, x)
				}
			})
		}
	}
	each(func(*grid.Sheet, int, int, *grid.Cell) { n++ })
	all, out := make([]formulaAt, 0, n), make([]*formulaAt, 0, n)
	each(func(sh *grid.Sheet, r, c int, x *grid.Cell) {
		cell := s.wb.AsRead(sh, r, c, x)
		all = append(all, formulaAt{sheet: sh.Name, row: r, col: c, text: cell.Formula, pending: cell.Pending, stored: valueOf(cell), staleRes: staleOf(cell), unprefixed: cell.Unprefixed})
		out = append(out, &all[len(all)-1])
	})
	return out
}

// place makes what finds formulas by their cells: for the versions to come.
func (a *readAll) place() {
	a.placed.Do(func() {
		a.at = make(map[cellKey]int32, len(a.keys))
		for id, k := range a.keys {
			a.at[k] = int32(id)
		}
	})
}

// index makes what finds formulas by what they read.
func (a *readAll) index() {
	a.once.Do(func() {
		a.x = newDepIndex()
		for id := range a.reads {
			f := &a.reads[id]
			if f.always {
				a.x.always = append(a.x.always, id)
				continue
			}
			for _, ref := range f.refs {
				a.x.add(id, ref.Sheet, ref.Range)
			}
		}
		a.x.ready()
	})
}

// settle makes both and lets go of what only it and the graph of circular
// references are made from. Two versions of a workbook may ask it of one at once.
func (a *readAll) settle() {
	if a.let.Done() {
		return
	}
	var wg fault.Group
	wg.Go("placing formulas", a.place)
	a.index()
	wg.Wait()
	a.let.Do(func() { a.reads = nil })
}

// readings counts the times all formulas of a workbook were read, for tests.
var readings atomic.Int64

// setCalc works out the text the calculator computes of each formula.
func setCalc(fs []*formulaAt, rs *resolver) {
	sideBySide(len(fs), func(from, to int) {
		for i, f := range fs[from:to] {
			if i&255 == 0 {
				work.Poll()
			}
			f.calc = rs.calcText(f)
		}
	})
}

// readThem reads what formulas read; their calc is set.
func readThem(fs []*formulaAt, rs *resolver) *reading { return readFor(fs, rs, true) }

// readFor is readThem; where the reading is not kept for the versions to come, it
// leaves out what only they ask for.
func readFor(fs []*formulaAt, rs *resolver, kept bool) *reading {
	readings.Add(1)
	a := &readAll{reads: make([]readFormula, len(fs)), loose: map[int]bool{}}
	if kept {
		a.keys, a.calc = make([]cellKey, len(fs)), make([]string, len(fs))
	}
	for name, defs := range rs.names {
		for _, d := range defs {
			a.linked = a.linked || rs.linked(d.text, d.scope) || rs.linked(name, d.scope)
		}
	}
	lower := map[string]string{}
	for _, f := range fs {
		if _, ok := lower[f.sheet]; !ok {
			lower[f.sheet] = strings.ToLower(f.sheet)
		}
	}
	var linked, spans atomic.Bool
	sideBySide(len(fs), func(from, to int) {
		for i, f := range fs[from:to] {
			if i += from; i&255 == 0 {
				work.Poll()
			}
			calc := calcOf(f)
			if kept {
				a.keys[i], a.calc[i] = cellKey{lower[f.sheet], f.row, f.col}, calc
			}
			d := formula.DepsOf(calc)
			a.reads[i] = rs.read(f, calc, d)
			if len(d.Spans) > 0 {
				spans.Store(true)
			}
			if rs.linked(calc, f.sheet) {
				linked.Store(true)
			}
		}
	})
	a.linked, a.spans = a.linked || linked.Load(), spans.Load()
	for i := range a.reads {
		if !a.reads[i].whole {
			a.loose[i] = true
		}
	}
	return &reading{rs: rs, readAll: a}
}

// read is what a formula reads, whose text the calculator computes is calc,
// with d read off it.
func (rs *resolver) read(f *formulaAt, calc string, d formula.Deps) readFormula {
	var out readFormula
	refs, ok := rs.ranges(f.sheet, f.row, f.col, d, 0)
	if readsPlainly(calc, d) {
		out.values, out.whole = refs, ok
	} else {
		out.values, out.whole = rs.readsOf(f, calc)
	}
	if !ok {
		// A table reference not translated: it may read anything
		// in its table, nothing more.
		refs, ok = rs.tableRanges(f, d)
	}
	out.refs, out.always = refs, !ok
	return out
}

// tells tells whether r is what these formulas read, with these names and
// tables; their calc is set.
func (r *reading) tells(fs []*formulaAt, rs *resolver) bool {
	if r == nil || r.rs.moved && r.spans || !r.rs.same(rs) {
		return false
	}
	r.place()
	n := len(r.at)
	r.written(func(k cellKey, o *ownFormula) {
		if _, had := r.at[k]; had && o == nil {
			n--
		} else if !had && o != nil {
			n++
		}
	})
	if n != len(fs) {
		return false
	}
	var other atomic.Bool
	sideBySide(len(fs), func(from, to int) {
		sheet, lower := "", ""
		for _, f := range fs[from:to] {
			if f.sheet != sheet {
				sheet, lower = f.sheet, strings.ToLower(f.sheet)
			}
			if r.calcAt(cellKey{lower, f.row, f.col}) != calcOf(f) {
				other.Store(true)
				return
			}
		}
	})
	return !other.Load()
}

// on is the reading for the edits of a workbook with this resolver, which says
// the same as its own.
func (r *reading) on(rs *resolver) *reading {
	if r.rs == rs {
		return r
	}
	out := *r
	if out.rs = rs; !r.rs.moved {
		rs.told = r.rs.told
	}
	return &out
}

// same tells whether two resolvers say the same of every formula.
func (rs *resolver) same(o *resolver) bool {
	if rs == o {
		return true
	}
	plain := func(names map[string][]nameDef) map[string][]nameDef {
		out := make(map[string][]nameDef, len(names))
		for n, defs := range names {
			if !strings.HasPrefix(n, strings.ToLower(recordPrefix)) { // no formula names sheets' own records
				defs = slices.Clone(defs)
				slices.SortFunc(defs, func(a, b nameDef) int { return strings.Compare(a.scope, b.scope) })
				out[n] = defs
			}
		}
		return out
	}
	arrays := func(m map[cellKey]bool) map[cellKey]bool {
		out := map[cellKey]bool{}
		for k, is := range m {
			if is {
				out[k] = true
			}
		}
		return out
	}
	return slices.Equal(rs.sheets, o.sheets) &&
		slices.EqualFunc(rs.tables, o.tables, func(a, b tableNow) bool {
			return a.name == b.name && a.sheet == b.sheet && a.ref == b.ref && a.headers == b.headers && a.totals == b.totals && slices.Equal(a.columns, b.columns)
		}) &&
		maps.Equal(arrays(rs.arrays), arrays(o.arrays)) &&
		maps.EqualFunc(plain(rs.names), plain(o.names), func(a, b []nameDef) bool { return slices.Equal(a, b) })
}

// cyclic tells whether formulas refer to each other in a circle.
func (r *reading) cyclic(fs []*formulaAt, arrays func(sheet string) []grid.Range) bool {
	_, members := newCycleGraph(fs, r.values, arrays).cycles()
	return len(members) > 0
}

// values is what the i-th formula reads the values of, while that is kept.
func (r *reading) values(i int, _ *formulaAt) ([]formula.Ref, bool) {
	return r.reads[i].values, r.reads[i].whole
}

// lots is sideBySide for work that is large each time.
func lots(n int, fn func(from, to int)) { sideBySideIn(n, 1, fn) }
