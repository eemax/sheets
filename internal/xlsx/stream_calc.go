package xlsx

import (
	"regexp"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// Results for a streaming edit are computed in a workbook of their own,
// holding only what the formulas being computed read: the values of the
// cells in their ranges, the formulas among those that are being computed
// too, and, for the rest, the results the file stores, which Excel
// computed. A sample of those (crossCheck per range) is computed again and
// checked against what the file stores, as the judge checks everything in
// a small workbook: a calculator that disagrees with Excel there is not
// trusted with the rest.

// crossCheck is how many stored results of a range are computed again.
const crossCheck = 16

// resolver turns names and tables into ranges, as they are now.
func (s *StreamEditor) resolver() *resolver {
	rs := &resolver{excelModes: modesOf(s.wb), names: map[string][]nameDef{}, sheets: s.wb.SheetNames()}
	for _, n := range s.wb.Names {
		k := strings.ToLower(n.Name)
		rs.names[k] = append(rs.names[k], nameDef{strings.ToLower(n.Scope), s.nameNow(n.Ref)})
	}
	rs.tables = s.tablesNow("")
	if len(rs.tables) > 0 {
		rs.arrays = map[cellKey]bool{}
		for _, sh := range s.wb.Sheets {
			for _, a := range s.arraysNow(sh.Name) {
				rs.arrays[keyOf(sh.Name, a.R1, a.C1)] = true
			}
		}
	}
	rs.placeNames()
	return rs
}

func (s *StreamEditor) sheetOrder(name string) int {
	for i, sh := range s.wb.Sheets {
		if strings.EqualFold(sh.Name, name) {
			return i
		}
	}
	return len(s.wb.Sheets)
}

func (s *StreamEditor) calcState() calcState {
	st := s.calcStateNow()
	st.late = s.wb.Late || s.st != nil && s.st.late
	st.timing = batchTime(s.path)
	if s.besideSpills() {
		st.spills = func(f *formulaAt) bool { return s.spillsAt(f, st.rs) }
	}
	return st
}

// besideSpills tells whether the session typed cells into a workbook with dynamic arrays and
// comes to none of them: they stand as they are stored.
func (s *StreamEditor) besideSpills() bool {
	return !s.laysOut && s.sorted == nil && s.filtered == nil && s.changed.Len() > 0 && s.anySpills()
}

// arraysWorked are arraysNow for working out results: a dynamic array nothing comes to is the
// values its cells hold, and no formula.
func (s *StreamEditor) arraysWorked(sheet string) []grid.Range {
	out := s.arraysNow(sheet)
	if s.besideSpills() {
		out = slices.DeleteFunc(out, func(r grid.Range) bool { return s.spilling(sheet, r.R1, r.C1) })
	}
	return out
}

func (s *StreamEditor) calcStateNow() calcState {
	if s.laysOut || len(s.ops) > 0 {
		s.known = nil // formulas moved: all of them are looked at
	}
	if s.known != nil {
		return calcState{budget: s.budget, known: s.known, rs: s.facts.reads.rs, changed: &s.changed, order: s.sheetOrder, calcFile: s.calcBook(nil), within: s.withinArray, oneCell: s.oneCellArray, date1904: s.wb.Date1904}
	}
	all := s.formulasNow()
	st := calcState{budget: s.budget, was: s.st.told(), formulas: all, rs: s.resolver(), changed: &s.changed, carried: s.carried, recompute: s.recompute, shown: s.shown(),
		edited: len(s.ops) > 0, order: s.sheetOrder, calcFile: s.calcBook(all), multi: s.multiArray, within: s.withinArray, oneCell: s.oneCellArray, deferArrays: s.laysOut, date1904: s.wb.Date1904}
	st.rereadTables(s.wb)
	return st
}

// unfollowed are functions whose inputs cannot be read off their
// arguments, or that answer for the workbook around them: the calculation
// workbook, which holds what formulas name, does not hold what they would
// look at.
//
// The results of INDIRECT, OFFSET and a range between names (Start:End) are worked out all the same, with every cell they
// could look at (calcBookOf).
var unfollowed = setOf(`INDIRECT OFFSET CELL INFO SHEET SHEETS`)

// aroundIt tells whether a function the engine has tells of the workbook around a formula:
// the full editor alone has all of it.
func aroundIt(fn string) bool {
	return unfollowed[fn] && fn != "INDIRECT" && fn != "OFFSET" && engine.Has(fn)
}

func wholeSheet(name string) formula.Ref {
	return formula.Ref{Sheet: name, Range: grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols}}
}

func setOf(s string) map[string]bool {
	m := map[string]bool{}
	for _, w := range strings.Fields(s) {
		m[w] = true
	}
	return m
}

// calcBook builds the calculation workbook for the formulas being
// computed (see above).
// all are the formulas of the workbook, nil where only those that a change reaches are looked at.
func (s *StreamEditor) calcBook(all *formulas) func(list []*formulaAt, rs *resolver, computing map[*formulaAt]bool) (engine.Book, calcPlan, error) {
	return func(_ []*formulaAt, rs *resolver, computing map[*formulaAt]bool) (engine.Book, calcPlan, error) {
		return s.calcBookOf(all, rs, computing)
	}
}

func (s *StreamEditor) calcBookOf(all *formulas, rs *resolver, computing map[*formulaAt]bool) (engine.Book, calcPlan, error) {
	// The plan is made here: what is frozen (taken at its stored result)
	// is decided below, for what the formulas computed read.
	plan := calcPlan{veto: map[*formulaAt]string{}}
	find := func(k cellKey) *formulaAt { return s.known.at(k) }
	if all != nil {
		find = all.get
	}
	reading := *rs
	reading.whole = true
	given := &reading
	cells := &byCell[cellEntry]{}
	included := func(f *formulaAt) bool {
		return cells.get(f.sheet, f.row, f.col) == cellEntry{f: f}
	}
	// What the formulas included read: the rows of each
	// column read so far (each is read once), and the rows holding an error
	// the calculator cannot hold.
	type colKey struct {
		sheet string // lower-cased
		col   int
	}
	covered := map[colKey]*rowSpans{}
	checked := map[colKey]int{}
	whole := map[string]bool{} // the sheets, lower-cased, of which every cell was read
	var queue []*formulaAt
	arrays := map[string]*arrayIndex{} // by lower-cased sheet
	include := func(f *formulaAt) {
		if included(f) {
			return
		}
		cells.set(f.sheet, f.row, f.col, cellEntry{f: f})
		queue = append(queue, f)
	}
	var start []*formulaAt
	for f := range computing {
		start = append(start, f)
	}
	sort.Slice(start, func(i, j int) bool {
		a, b := start[i], start[j]
		if a.sheet != b.sheet {
			return a.sheet < b.sheet
		}
		if a.row != b.row {
			return a.row < b.row
		}
		return a.col < b.col
	})
	for _, f := range start {
		include(f)
	}
	for len(queue) > 0 {
		f := queue[0]
		queue = queue[1:]
		text := calcOf(f)
		// The formula's own functions and those of the names it uses.
		anywhere, offset := false, false
		rs.anyText(text, func(text string) bool {
			for _, fn := range formula.CalledFunctions(text) {
				switch {
				case fn == "INDIRECT":
					anywhere = true
				case fn == "OFFSET":
					offset = true
				case aroundIt(fn):
					plan.veto[f] = fn + " tells of the workbook around it, which a streaming edit does not read"
				}
			}
			offset = offset || formula.DepsOf(text).Between
			return false
		})
		if plan.veto[f] != "" {
			s.partial = true
			continue
		}
		d := rs.depsOf(text)
		// A volatile function (TODAY, RAND) changes its result, not what it reads; where
		// INDIRECT, OFFSET and a range between names look is added below.
		refs, ok := given.ranges(f.sheet, f.row, f.col, d, 0)
		if !ok {
			refs, ok = given.tableRanges(f, d)
		}
		if !ok || d.Multi {
			plan.veto[f], s.partial = unreadable, true
			continue
		}
		// Where OFFSET and INDIRECT look only computing them tells: OFFSET and a range
		// between names on the sheets they are given cells of, INDIRECT on any. All of those are read.
		if offset {
			for _, ref := range refs[:len(refs):len(refs)] {
				refs = append(refs, wholeSheet(ref.Sheet))
			}
		}
		if anywhere && s.besideSpills() {
			return nil, plan, errUpgrade // INDIRECT("D2#") reads an array whole
		}
		if anywhere {
			for _, sh := range s.wb.Sheets {
				refs = append(refs, wholeSheet(sh.Name))
			}
		}
		for _, ref := range refs {
			sheet := ref.Sheet
			if sheet == "" {
				sheet = f.sheet
			}
			if ref.Range == wholeSheet("").Range {
				if lower := strings.ToLower(sheet); whole[lower] {
					continue
				} else {
					whole[lower] = true
				}
			}
			sh := s.wb.Sheet(sheet)
			if sh == nil {
				continue
			}
			sheet = sh.Name
			used := s.usedNow(sheet)
			rg := ref.Range.Intersect(used)
			if rg.Empty() {
				continue
			}
			lower := strings.ToLower(sheet)
			if arrays[lower] == nil {
				arrays[lower] = newArrayIndex(s.arraysWorked(sheet))
			}
			// A sample of the stored results read, spread over each
			// column, is computed again and checked (see crossCheck).
			step := max(1, used.Rows()/crossCheck)
			take := func(r, c int, v *grid.Cell) {
				ck := colKey{lower, c}
				k := cellKey{lower, r, c}
				if v.Formula == "" {
					cells.set(lower, r, c, cellEntry{v: v})
					// Part of an array formula's result: that formula's.
					if a, ok := arrays[lower].at(r, c); ok {
						if g := find(cellKey{lower, a.R1, a.C1}); g != nil && (computing[g] || g.pending) {
							include(g)
						}
					}
					return
				}
				g := find(k)
				if g == nil {
					return
				}
				if computing[g] || g.pending || !freezable(g.stored) {
					include(g)
					return
				}
				// A stored result to take; or one of the sample, of
				// the formulas the calculator can compute (it takes
				// the others at their results anyway).
				if checked[ck] < crossCheck && (r-used.R1)%step == 0 && (len(s.wb.Sheet(sheet).Spills) == 0 && !rs.spills && !maySpill(g.text) || !s.spillsAt(g, rs)) {
					if ok, _ := computable(calcOf(g), rs, g.sheet); ok && !rs.linked(calcOf(g), g.sheet) {
						checked[ck]++
						include(g)
						return
					}
				}
				if !included(g) {
					cells.set(lower, r, c, cellEntry{v: &g.stored, f: g})
				}
			}
			// For a wide, possibly sparse rectangle walk the rows once.
			// A column at a time would visit every blank row for each column.
			wide := largeArea(rg)
			if wide {
				// Repeated or growing sums need only the uncovered strip.
				missing := grid.Range{R1: rg.R2 + 1, C1: rg.C2 + 1}
				for c := rg.C1; c <= rg.C2; c++ {
					sp := covered[colKey{lower, c}]
					if sp == nil {
						sp = &rowSpans{}
					}
					for _, x := range sp.missing(rg.R1, rg.R2) {
						missing.R1 = min(missing.R1, x[0])
						missing.R2 = max(missing.R2, x[1])
						missing.C1 = min(missing.C1, c)
						missing.C2 = max(missing.C2, c)
					}
				}
				if missing.Empty() {
					continue
				}
				s.eachNow(sheet, missing, func(r, c int, v *grid.Cell) {
					if sp := covered[colKey{lower, c}]; sp == nil || !sp.has(r) {
						take(r, c, v)
					}
				})
			}
			for c := rg.C1; c <= rg.C2; c++ {
				ck := colKey{lower, c}
				if covered[ck] == nil {
					covered[ck] = &rowSpans{}
				}
				if wide {
					covered[ck].add(rg.R1, rg.R2)
					continue
				}
				for _, part := range covered[ck].missing(rg.R1, rg.R2) {
					s.eachNow(sheet, grid.Range{R1: part[0], C1: c, R2: part[1], C2: c}, take)
					covered[ck].add(part[0], part[1])
				}
			}
		}
	}

	if len(plan.veto) > 0 && s.besideSpills() {
		return nil, plan, errUpgrade // as any formula beside arrays the full editor alone works out
	}
	if s.known != nil {
		cells.each(func(e cellEntry) {
			if e.f != nil {
				plan.read = append(plan.read, e.f)
			}
		})
	}
	plan.frozenNow = func(f *formulaAt) bool {
		return cells.get(f.sheet, f.row, f.col) == cellEntry{v: &f.stored, f: f}
	}

	book := &cellsBook{keptValues: keptValues{s.wb.Linked}, cells: cells, sheets: map[string]string{}, used: s.usedNow, rs: rs, arrays: s.arraysWorked, hidden: s.hiddenNow, filtered: s.filterOn,
		read: func(sheet string, row, col int) bool {
			sp := covered[colKey{sheet, col}]
			return sp != nil && sp.has(row) || !s.usedNow(sheet).Contains(row, col)
		}}
	book.present = func(sheet string, rg grid.Range, visit func(int, int) bool) bool {
		if !largeArea(rg) {
			return false
		}
		lower := strings.ToLower(sheet)
		for c := rg.C1; c <= rg.C2; c++ {
			sp := covered[colKey{lower, c}]
			if sp == nil || len(sp.missing(rg.R1, rg.R2)) != 0 {
				return false
			}
		}
		for _, a := range s.arraysWorked(sheet) {
			if !a.Intersect(rg).Empty() {
				return false
			}
		}
		more := true
		s.eachNow(sheet, rg, func(r, c int, _ *grid.Cell) {
			if more {
				more = visit(r, c)
			}
		})
		return true
	}
	for _, sh := range s.wb.Sheets {
		book.sheets[strings.ToLower(sh.Name)] = sh.Name
	}
	plan.native = nativeAggregates(func(n string) bool { return s.wb.Sheet(n) != nil }, s.usedNow, func(j *judge, sheet string, r, c int) (grid.Cell, bool) {
		k := keyOf(sheet, r, c)
		e := cells.get(k.sheet, r, c)
		switch {
		case e == cellEntry{}:
			return grid.Cell{}, true
		case e.v != nil:
			return *e.v, true
		}
		if g := find(k); g != nil && included(g) {
			res := j.result(g)
			return res.v, res.err == nil
		}
		return grid.Cell{}, false
	})
	return book, plan, nil
}

// cellsBook is a calculation workbook of the cells formulas read (see
// calcBook): values, and the formulas being computed.
type cellsBook struct {
	keptValues
	// read tells whether a cell was read from the file: what none of the
	// formulas was seen to read is not known to be blank.
	read    func(sheet string, row, col int) bool
	present func(string, grid.Range, func(int, int) bool) bool
	cells   *byCell[cellEntry]
	sheets  map[string]string // lower-cased name to name
	used    func(sheet string) grid.Range
	rs      *resolver
	// arrays are a sheet's array formulas, where they are now; arrayAt
	// finds them, by sheet as asked for.
	arrays  func(sheet string) []grid.Range
	arrayAt map[string]*arrayIndex
	// hidden and filtered tell which rows are hidden, and where a filter
	// is in use, for SUBTOTAL and AGGREGATE.
	hidden   func(sheet string, row int) bool
	filtered func(sheet string) bool
}

func (b *cellsBook) RowHidden(sheet string, row int) bool { return b.hidden(sheet, row) }

func (b *cellsBook) Filtered(sheet string) bool { return b.filtered(sheet) }

// hiddenNow tells whether a row, numbered as rows are now, is hidden.
func (s *StreamEditor) hiddenNow(sheet string, row int) bool {
	if s.filtered.on(sheet) {
		return s.filtered.now.RowHidden(row)
	}
	sh := s.wb.Sheet(sheet)
	if sh == nil || len(sh.HiddenRows) == 0 {
		return false
	}
	r, ok := s.rowThen(sheet, row)
	if f := sh.Filter; sh.FilterInUse() && f.R1 < r && r <= f.R2 && s.filterGone(sh.Name, f) {
		return false // it shows the rows it hid (see filterGone)
	}
	return ok && sh.RowHidden(r)
}

func (s *StreamEditor) filterOn(sheet string) bool {
	if s.filtered.on(sheet) {
		return s.filtered.now.Filtered()
	}
	sh := s.wb.Sheet(sheet)
	if sh == nil {
		return false
	}
	if sh.Filter.R1 > 0 && s.filterGone(sh.Name, sh.Filter) {
		now := *sh
		now.FilterMode, now.FilterChoice = false, false
		sh = &now
	}
	return sh.Filtered()
}

// shown are the sheets, lower-cased, whose hidden rows moved, as a filter may have
// gone with its header, and one whose filter changed.
func (s *StreamEditor) shown() map[string]bool {
	var out map[string]bool
	if s.filtered != nil {
		out = map[string]bool{strings.ToLower(s.filtered.now.Name): true}
	}
	for _, op := range s.ops {
		if sh := s.wb.Sheet(op.sheet); sh != nil && len(sh.HiddenRows) == 0 {
			continue
		}
		if out == nil {
			out = map[string]bool{}
		}
		out[strings.ToLower(op.sheet)] = true
	}
	return out
}

// ArrayAt finds the array formula covering a cell: one entered with
// Ctrl+Shift+Enter computes as an array, as Excel computes it.
func (b *cellsBook) ArrayAt(sheet string, row, col int) (int, int, engine.Area, bool) {
	if b.arrays == nil {
		return 0, 0, engine.Area{}, false
	}
	x, ok := b.arrayAt[sheet]
	if !ok {
		x = newArrayIndex(b.arrays(sheet))
		if b.arrayAt == nil {
			b.arrayAt = map[string]*arrayIndex{}
		}
		b.arrayAt[sheet] = x
	}
	if a, ok := x.at(row, col); ok {
		return a.R1, a.C1, engine.Area{R1: a.R1, C1: a.C1, R2: a.R2, C2: a.C2}, true
	}
	return 0, 0, engine.Area{}, false
}

// arrayIndex finds the array formula a cell lies in: by cell for the
// small ones, by going through the large ones.
type arrayIndex struct {
	cells map[[2]int]grid.Range
	large []grid.Range
}

func newArrayIndex(rs []grid.Range) *arrayIndex {
	x := &arrayIndex{cells: map[[2]int]grid.Range{}}
	for _, a := range rs {
		if a.Rows()*a.Cols() > 4096 {
			x.large = append(x.large, a)
			continue
		}
		for r := a.R1; r <= a.R2; r++ {
			for c := a.C1; c <= a.C2; c++ {
				x.cells[[2]int{r, c}] = a
			}
		}
	}
	return x
}

func (x *arrayIndex) at(row, col int) (grid.Range, bool) {
	if a, ok := x.cells[[2]int{row, col}]; ok {
		return a, true
	}
	for _, a := range x.large {
		if a.Contains(row, col) {
			return a, true
		}
	}
	return grid.Range{}, false
}

// arraysNow lists a sheet's array formulas where they are now, but for
// those whose first cell this session wrote.
func (s *StreamEditor) arraysNow(sheet string) []grid.Range {
	sh := s.wb.Sheet(sheet)
	if sh == nil {
		return nil
	}
	var out []grid.Range
	for _, a := range sh.Arrays {
		now, ok := s.area(sh.Name, a, false)
		if ok && s.edit(sh.Name, now.R1, now.C1) == nil {
			out = append(out, now)
		}
	}
	return out
}

func (b *cellsBook) arraysIn(sheet string) []grid.Range { return b.arrays(sheet) }

// cellEntry is what a cell the formulas read has: a value, a formula to compute, or the
// stored result of a formula, not computed again.
type cellEntry struct {
	v *grid.Cell
	f *formulaAt
}

func (b *cellsBook) Cell(sheet string, row, col int) (engine.Value, string) {
	e := b.cells.get(sheet, row, col)
	switch {
	case e.v != nil:
		if e.v.Pending && b.rs != nil {
			for _, rg := range b.rs.tablesOf[strings.ToLower(sheet)] {
				if rg.Contains(row, col) {
					return engine.Unknown(tableRead(sheet, row, col)), ""
				}
			}
		}
		return cellToCalc(*e.v), ""
	case e.f != nil:
		if calc := calcOf(e.f); calc != "" {
			return engine.Value{}, calc
		}
	case b.read != nil && !b.read(strings.ToLower(sheet), row, col):
		return engine.Unknown("it reads " + grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}) + ", which a streaming edit did not see it would"), ""
	}
	return cellToCalc(grid.Cell{}), ""
}

// KeptFormula is the formula of a cell given as its stored result: SUBTOTAL
// leaves out those that hold one themselves.
func (b *cellsBook) KeptFormula(sheet string, row, col int) string {
	if e := b.cells.get(sheet, row, col); e.v != nil && e.f != nil {
		return calcOf(e.f)
	}
	return ""
}

func (b *cellsBook) Extent(sheet string) (int, int, bool) {
	name, ok := b.sheets[strings.ToLower(sheet)]
	if !ok {
		return 0, 0, false
	}
	u := b.used(name)
	return max(u.R2, 0), max(u.C2, 0), true
}

// Start is the first row and column a sheet uses.
func (b *cellsBook) Start(sheet string) (int, int) {
	u := b.used(b.sheets[strings.ToLower(sheet)])
	return u.R1, u.C1
}

func (b *cellsBook) Name(name, sheet string) (string, bool) {
	if def := b.rs.lookup(name, sheet); def != nil {
		return def.text, true
	}
	return "", false
}

// rowSpans are the rows of a column read so far, as sorted, separate
// spans.
type rowSpans struct{ spans [][2]int }

// missing lists the parts of rows r1..r2 not read yet.
func (sp *rowSpans) missing(r1, r2 int) [][2]int {
	var out [][2]int
	at := r1
	i := sort.Search(len(sp.spans), func(i int) bool { return sp.spans[i][1] >= r1 })
	for ; i < len(sp.spans) && at <= r2; i++ {
		x := sp.spans[i]
		if x[0] > r2 {
			break
		}
		if x[0] > at {
			out = append(out, [2]int{at, x[0] - 1})
		}
		at = max(at, x[1]+1)
	}
	if at <= r2 {
		out = append(out, [2]int{at, r2})
	}
	return out
}

// has tells whether a row was read.
func (sp *rowSpans) has(row int) bool {
	i := sort.Search(len(sp.spans), func(i int) bool { return sp.spans[i][1] >= row })
	return i < len(sp.spans) && sp.spans[i][0] <= row
}

// add marks rows r1..r2 read.
func (sp *rowSpans) add(r1, r2 int) {
	i := sort.Search(len(sp.spans), func(i int) bool { return sp.spans[i][1] >= r1-1 })
	j := i
	for j < len(sp.spans) && sp.spans[j][0] <= r2+1 {
		r1, r2 = min(r1, sp.spans[j][0]), max(r2, sp.spans[j][1])
		j++
	}
	sp.spans = append(sp.spans[:i], append([][2]int{{r1, r2}}, sp.spans[j:]...)...)
}

// nameOf spells a defined name as the workbook does.
func nameOf(wb *grid.Workbook, lower string) string {
	for _, n := range wb.Names {
		if strings.ToLower(n.Name) == lower {
			return n.Name
		}
	}
	return lower
}

func hasFn(f string, fns ...string) bool {
	for _, c := range formula.CalledFunctions(f) {
		for _, fn := range fns {
			if c == fn {
				return true
			}
		}
	}
	return false
}

func (b *cellsBook) EachPresent(sheet string, a engine.Area, visit func(int, int) bool) bool {
	return b.present != nil && b.present(sheet, grid.Range(a), visit)
}

// eachNow calls fn with every non-empty cell of a range as it is now.
func (s *StreamEditor) eachNow(sheet string, rg grid.Range, fn func(r, c int, v *grid.Cell)) {
	sh := s.wb.Sheet(sheet)
	edits := s.edits[strings.ToLower(sheet)]
	var last map[int]int
	if largeArea(rg) && len(edits) > 0 {
		last = map[int]int{}
		for rc := range edits {
			if rg.Contains(rc[0], rc[1]) {
				last[rc[0]] = max(last[rc[0]], rc[1])
			}
		}
	}
	for r := rg.R1; r <= rg.R2; r++ {
		if r&255 == 0 {
			work.Poll()
		}
		orig, ok := s.rowThen(sheet, r)
		if (!ok || sh == nil) && len(edits) == 0 {
			continue
		}
		end := rg.C2
		if last != nil {
			end = last[r]
			if ok && sh != nil {
				end = max(end, min(rg.C2, sh.RowLen(orig)))
			}
		}
		for c := rg.C1; c <= end; c++ {
			if e, ok := edits[[2]int{r, c}]; ok {
				if v := s.cellNow(sheet, r, c); !v.IsEmpty() || e.v.Formula != "" {
					fn(r, c, &v)
				}
				continue
			}
			if !ok || sh == nil {
				continue
			}
			if c > sh.RowLen(orig) {
				if len(edits) == 0 {
					break
				}
				continue
			}
			x := sh.At(orig, c)
			if x == nil || x.IsEmpty() {
				continue
			}
			if x.Formula != "" && len(s.ops) > 0 {
				v := *x
				v.Formula = s.rewrite(v.Formula, sh.Name)
				x = &v
			}
			fn(r, c, x)
		}
	}
}

// aggregate is a call of an aggregate function on references alone:
// =SUM(I2:I200001), =MAX(B2:B9,D2:D9).
var aggregate = regexp.MustCompile(`^(?i)(SUM|COUNT|COUNTA|AVERAGE|MIN|MAX)\((.+)\)$`)

// aggregateOf reads a formula that is an aggregate of references alone.
func aggregateOf(text string) (string, []formula.RefUse, bool) {
	text, plain := dropSpaces(text)
	if !plain {
		return "", nil, false
	}
	m := aggregate.FindStringSubmatch(text)
	if m == nil || strings.Contains(text, "[") { // [1]Sheet!A1: not in this workbook
		return "", nil, false
	}
	uses := formula.RefUses(m[2])
	// Nothing but the references, separated by commas.
	var parts []string
	for _, u := range uses {
		parts = append(parts, strings.ReplaceAll(u.Text, "$", ""))
	}
	if len(uses) == 0 || !strings.EqualFold(strings.Join(parts, ","), strings.ReplaceAll(m[2], "$", "")) {
		return "", nil, false
	}
	return strings.ToUpper(m[1]), uses, true
}

// dropSpaces drops the spaces of a formula outside quoted sheet names and
// strings. plain is false when one of them is an operator: Nums D!A2:A3 is
// the cells the two share, and no name NumsD.
func dropSpaces(s string) (out string, plain bool) {
	if !strings.Contains(s, " ") {
		return s, true
	}
	plain = true
	var b strings.Builder
	var quote byte
	for i := 0; i < len(s); i++ {
		c := s[i]
		switch {
		case quote != 0:
			if c == quote {
				quote = 0
			}
		case c == '\'' || c == '"':
			quote = c
		case c == ' ':
			next := strings.TrimLeft(s[i:], " ")
			if i > 0 && s[i-1] != ' ' && next != "" && !strings.ContainsRune("=(,:!", rune(s[i-1])) && !strings.ContainsRune("),:!(", rune(next[0])) {
				plain = false
			}
			continue
		}
		b.WriteByte(c)
	}
	return b.String(), plain
}

// nativeAggregates computes aggregates of references straight from the
// values the calculation workbook holds: for the totals of large tables,
// the calculator walks every cell of its range, slowly. value gives a
// cell's value, false for a formula whose result is unknown. A sheet that is not
// there (has) is no empty one: the engine gives what the function makes of that.
//
// Formulas are computed top to bottom, so ranges that start alike and grow
// (running totals, =SUM($B$2:B9)) are each scanned on from where the one
// before stopped.
func nativeAggregates(has func(sheet string) bool, usedNow func(sheet string) grid.Range, value func(j *judge, sheet string, r, c int) (grid.Cell, bool)) func(j *judge, f *formulaAt) (grid.Cell, bool) {
	type scanKey struct {
		sheet      string
		r1, c1, c2 int
	}
	scans := map[scanKey]*aggScan{}
	begun := map[scanKey]int{}         // from row 0: how often a scan of these columns began anew
	extents := map[string]grid.Range{} // asked once a sheet: it can cost a look at every cell
	usedOf := func(sheet string) grid.Range {
		x, ok := extents[sheet]
		if !ok {
			x = usedNow(sheet)
			extents[sheet] = x
		}
		return x
	}
	return func(j *judge, f *formulaAt) (grid.Cell, bool) {
		fn, uses, ok := aggregateOf(calcOf(f))
		if !ok {
			return grid.Cell{}, false
		}
		if len(uses) > 1 && (fn == "SUM" || fn == "AVERAGE") {
			return grid.Cell{}, false // one running sum, through them all: the engine's
		}
		var total aggScan
		for _, u := range uses {
			sheet := u.Sheet
			if sheet == "" {
				sheet = f.sheet
			} else if !has(sheet) {
				return grid.Cell{}, false
			}
			rg := u.Range.Intersect(usedOf(sheet))
			if largeArea(rg) {
				// The engine can visit just the cells present, in reading order.
				return grid.Cell{}, false
			}
			if rg.Empty() {
				continue
			}
			k := scanKey{strings.ToLower(sheet), rg.R1, rg.C1, rg.C2}
			sc := scans[k]
			if sc == nil || sc.r2 > rg.R2 {
				from := k
				from.r1 = 0
				if begun[from]++; begun[from] > beginsMost && rg.Rows() > crossCheck {
					// Each from a row of its own (=SUM(B2:B$9)): the engine keeps the
					// column, and need not look each cell up again.
					return grid.Cell{}, false
				}
				sc = &aggScan{r2: rg.R1 - 1}
			}
			if !sc.extend(rg, func(r, c int) (grid.Cell, bool) {
				if j != nil && j.g.filled(sheet, r, c) {
					return grid.Cell{}, false // the engine works out the array
				}
				return value(j, sheet, r, c)
			}) {
				delete(scans, k) // read in part: of no use to the next
				return grid.Cell{}, false
			}
			scans[k] = sc
			total.add(sc, fn)
		}
		return total.result(fn)
	}
}

const beginsMost = 8

// aggScan is what an aggregate has read of a range, rows R1 to r2.
type aggScan struct {
	r2        int
	sum       float64
	was, last float64 // the sum before its last number, and that number
	low, high float64
	n, filled int        // numbers; cells holding anything
	err       *grid.Cell // the first error, in reading order
	picture   bool       // filled for COUNTA, unknown otherwise
}

// extend reads on to the last row of rg; false when a value is unknown.
func (sc *aggScan) extend(rg grid.Range, value func(r, c int) (grid.Cell, bool)) bool {
	for r := sc.r2 + 1; r <= rg.R2; r++ {
		for c := rg.C1; c <= rg.C2; c++ {
			v, ok := value(r, c)
			if !ok || v.Pending {
				return false
			}
			switch v.Kind {
			case grid.Empty:
				continue
			case grid.Picture:
				sc.picture = true
			case grid.Error:
				if sc.err == nil {
					e := v
					sc.err = &e
				}
			case grid.Number:
				if sc.n == 0 || v.Num < sc.low {
					sc.low = v.Num
				}
				if sc.n == 0 || v.Num > sc.high {
					sc.high = v.Num
				}
				sc.was, sc.last = sc.sum, v.Num
				sc.sum += v.Num
				sc.n++
			case grid.Text, grid.Bool:
			default:
				return false
			}
			sc.filled++
		}
		sc.r2 = r
	}
	return true
}

// add takes in another range's scan, for an aggregate of several.
func (sc *aggScan) add(o *aggScan, fn string) {
	if sc.err == nil && o.err != nil {
		sc.err = o.err
	}
	if o.n > 0 {
		if sc.n == 0 || o.low < sc.low {
			sc.low = o.low
		}
		if sc.n == 0 || o.high > sc.high {
			sc.high = o.high
		}
	}
	sc.sum += o.sum
	sc.was, sc.last = o.was, o.last // of the one range a sum is given
	sc.n += o.n
	sc.filled += o.filled
	sc.picture = sc.picture || o.picture
}

// result is the aggregate's value, as Excel gives it: errors pass COUNT
// by and count for COUNTA; the others give the first.
func (sc *aggScan) result(fn string) (grid.Cell, bool) {
	if sc.picture && fn != "COUNTA" {
		return grid.Cell{}, false // let the engine say why the result is unknown
	}
	if sc.err != nil && fn != "COUNT" && fn != "COUNTA" {
		return *sc.err, true
	}
	sum := engine.NearZero(sc.was, sc.last) // SUM(A1:A3) of 0.1, 0.2 and -0.3 is 0
	switch fn {
	case "SUM":
		return grid.Cell{Kind: grid.Number, Num: sum}, true
	case "COUNT":
		return grid.Cell{Kind: grid.Number, Num: float64(sc.n)}, true
	case "COUNTA":
		return grid.Cell{Kind: grid.Number, Num: float64(sc.filled)}, true
	case "AVERAGE":
		if sc.n == 0 {
			return grid.Cell{Kind: grid.Error, Text: "#DIV/0!"}, true
		}
		return grid.Cell{Kind: grid.Number, Num: sum / float64(sc.n)}, true
	case "MIN":
		return grid.Cell{Kind: grid.Number, Num: sc.low}, true
	case "MAX":
		return grid.Cell{Kind: grid.Number, Num: sc.high}, true
	}
	return grid.Cell{}, false
}

// multiArray tells whether a cell anchors a legacy array formula over
// several cells, whose other cells the streaming editor does not fill.
func (s *StreamEditor) multiArray(sheet string, row, col int) bool {
	sh := s.wb.Sheet(sheet)
	if sh == nil || len(sh.Arrays) == 0 {
		return false
	}
	r, ok := s.rowThen(sheet, row)
	if !ok || s.edit(sheet, row, col) != nil {
		return false
	}
	_, multi := multiArrayAt(sh, r, col)
	return multi
}

// oneCellArray tells whether a cell anchors a legacy array formula in
// one cell, as opened.
func (s *StreamEditor) oneCellArray(sheet string, row, col int) bool {
	sh := s.wb.Sheet(sheet)
	if sh == nil || len(sh.Arrays) == 0 {
		return false
	}
	r, ok := s.rowThen(sheet, row)
	if !ok || s.edit(sheet, row, col) != nil {
		return false
	}
	rg, legacy := legacyArray(sh, r, col)
	return legacy && rg.Rows()*rg.Cols() == 1
}

// withinArray tells whether a cell lies inside another cell's legacy
// array formula.
func (s *StreamEditor) withinArray(sheet string, row, col int) bool {
	sh := s.wb.Sheet(sheet)
	if sh == nil || len(sh.Arrays) == 0 {
		return false
	}
	r, ok := s.rowThen(sheet, row)
	if !ok {
		return false
	}
	a, ok := sh.ArrayAt(r, col)
	if !ok || a.R1 == r && a.C1 == col {
		return false
	}
	_, legacy := legacyArray(sh, a.R1, a.C1)
	return legacy
}
