package xlsx

import (
	"cmp"
	"fmt"
	"slices"
	"sort"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
	"github.com/xuri/excelize/v2"
)

// Formula results kept in the file. Excel recalculates when it opens a
// file sheets saved, but everything else that reads it (pandas, previews,
// other tools and agents) shows the results the file stores. So when
// saving, sheets recomputes every formula an edit can have changed and
// stores the result; a formula it cannot compute loses its old result
// rather than keep a wrong one. A file sheets saves never shows a stale
// number: each result is current, or absent until Excel computes it.

// recalcBudget bounds the time spent computing results when saving; the
// formulas left over lose their stored results. An editor may be given another
// (see Editor.budget): two workbooks are saved at once, each in its own time.
var recalcBudget = 15 * time.Second

// BatchTime counts the same interval as the ordinary save deadline.
// Editors run one at a time within a batch. Discarding a speculative
// save or changing editors does not put its time back.
type BatchTime struct{ Spent time.Duration }

func batchTime(path string) *BatchTime {
	if b := held(path); b != nil {
		return b.timing
	}
	return nil
}

// cellKey is a cell; sheet is lower-cased, as Excel compares sheet names.
type cellKey struct {
	sheet    string
	row, col int
}

func keyOf(sheet string, row, col int) cellKey { return cellKey{strings.ToLower(sheet), row, col} }

// formulaAt is a formula where it stands now.
type formulaAt struct {
	sheet    string // as the workbook spells it
	row, col int
	text     string
	pending  bool       // its stored result was missing or stale when opened
	staleRes *grid.Cell // the stale result a pending formula stored, nil for none (it says nothing of what Excel shows)
	stored   grid.Cell  // its stored result when opened, if any (Empty if none)
	// written: the formula is one this session wrote. prior is the stored
	// result of the formula it replaced (priorKnown), or priorBlank: that
	// one had none; for the change report (see effects.go).
	written                bool
	prior                  *grid.Cell
	priorKnown, priorBlank bool
	// unprefixed: it calls a function stored without its prefix, which
	// Excel shows as #NAME? (see grid.Cell.Unprefixed).
	unprefixed bool
	// calc is the text the calculator computes: text with table
	// references translated (see formula/translate.go), when
	// they could be.
	calc string
}

// noteFresh notes, before a cell is first written in this session,
// whether it is empty.
func (e *Editor) noteFresh(sheet string, row, col int) {
	e.dropMeta(sheet, row, col)
	k := keyOf(sheet, row, col)
	if e.changed.has(k) {
		return
	}
	cell := grid.CellName(row, col)
	v, _ := e.f.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true})
	f, _ := e.f.GetCellFormula(sheet, cell)
	if v == "" && f == "" {
		e.wasEmpty.add(k, sheet)
	} else {
		e.wasEmpty.drop(k)
	}
}

// touch records that a cell's content changed in this session.
func (e *Editor) touch(sheet string, row, col int) {
	e.touchKey(keyOf(sheet, row, col), sheet)
}

func (e *Editor) touchKey(k cellKey, sheet string) {
	e.changed.add(k, sheet)
	delete(e.spilled, k) // written, whatever else it was
	delete(e.regrown, k)
	e.blanks.drop(k)
	delete(e.ownFmt, k)
	delete(e.asText, k)
	e.edits++
}

// touchSpill records that a cell's value changed because a dynamic array's
// result fills it or leaves it (readers of it are recomputed), not
// because the command wrote it. was is its value before; now, as it is
// left.
func (e *Editor) touchSpill(sheet string, row, col int, was, now grid.Cell) {
	k := keyOf(sheet, row, col)
	if c := e.spilled[k]; c != nil {
		c.after = valueOnly(now)
		e.edits++
		return
	}
	if e.changed.has(k) {
		e.edits++
		return
	}
	e.touch(sheet, row, col)
	if e.spilled == nil {
		e.spilled = map[cellKey]*spillCell{}
	}
	e.spilled[k] = &spillCell{sheet: sheet, before: valueOnly(was), after: valueOnly(now)}
}

// mustRecompute records a formula an edit of rows, columns or sheets may
// have given a new result.
func (e *Editor) mustRecompute(sheet string, row, col int) {
	if e.recompute == nil {
		e.recompute = map[cellKey]bool{}
	}
	e.recompute[keyOf(sheet, row, col)] = true
	e.edits++
}

// formulasNow lists the workbook's formulas as they stand: those read at
// opening (or moved by a structural edit), with the cells this session
// wrote read back from excelize.
func (e *Editor) formulasNow() (map[cellKey]*formulaAt, error) {
	all := map[cellKey]*formulaAt{}
	if e.lines != nil {
		for i := range e.lines {
			l := &e.lines[i]
			all[keyOf(l.sheet, l.row, l.col)] = l
		}
	} else {
		for _, s := range e.wb.Sheets {
			for _, at := range s.Formulas(lots) {
				r, c := at[0], at[1]
				all[keyOf(s.Name, r, c)] = formulaOf(e.wb, s, r, c, s.At(r, c))
			}
		}
	}
	was, there, thin := "", false, (*thinSheet)(nil)
	for k, sheet := range e.changed.all() {
		if sheet != was {
			i, err := e.f.GetSheetIndex(sheet)
			was, there = sheet, err == nil && i >= 0
			if thin = nil; there {
				thin = e.f.on(sheet)
			}
		}
		if !there {
			delete(all, k)
			continue
		}
		text, err := "", error(nil)
		if thin == nil || thin.formulaAt(e.f, k.row, k.col) {
			text, err = e.f.GetCellFormula(sheet, grid.CellName(k.row, k.col))
		}
		if err != nil {
			return nil, err
		}
		if text == "" {
			delete(all, k)
		} else {
			nf := &formulaAt{sheet: sheet, row: k.row, col: k.col, text: formula.FromFile(text), unprefixed: len(formula.Unprefixed(text)) > 0, written: true}
			nf.notePrior(all[k])
			all[k] = nf
		}
	}
	return all, nil
}

// formulaOf is a formula as the workbook was read with it.
func formulaOf(wb *grid.Workbook, s *grid.Sheet, row, col int, c *grid.Cell) *formulaAt {
	cell := wb.AsRead(s, row, col, c)
	return &formulaAt{sheet: s.Name, row: row, col: col, text: cell.Formula, pending: cell.Pending, stored: valueOf(cell), staleRes: staleOf(cell), unprefixed: cell.Unprefixed}
}

// depIndex finds the formulas that read a cell. Each formula is wanted
// once (see computeResults), so what was reported is dropped.
type depIndex struct {
	ids     []*formulaAt
	columns map[cellKey]*rowReaders         // cells and narrow ranges, by sheet and column (row 0)
	taken   map[*rowReaders]*unread         // what was reported
	wide    map[string]map[grid.Range][]int // ranges over many columns, by sheet
	always  []int                           // volatile: read anything
}

// hot tells, by sheet, which columns hold one of the formulas or a cell one reads.
func (x *depIndex) hot(fs []*formulaAt) map[string][]bool {
	out := map[string][]bool{}
	mark := func(sheet string, c1, c2 int) {
		cols := out[sheet]
		if c2 >= len(cols) {
			cols = append(cols, make([]bool, c2+1-len(cols))...)
			out[sheet] = cols
		}
		for c := c1; c <= c2; c++ {
			cols[c] = true
		}
	}
	name, key := "", ""
	for _, f := range fs {
		if f.sheet != name {
			name, key = f.sheet, strings.ToLower(f.sheet)
		}
		mark(key, f.col, f.col)
	}
	for k := range x.columns {
		mark(k.sheet, k.col, k.col)
	}
	for sheet, ranges := range x.wide {
		for rg := range ranges {
			mark(sheet, rg.C1, rg.C2)
		}
	}
	return out
}

func (x *depIndex) add(id int, sheet string, rg grid.Range) {
	sheet = strings.ToLower(sheet)
	switch {
	case rg.Cols() <= 16:
		for c := rg.C1; c <= rg.C2; c++ {
			k := cellKey{sheet, 0, c}
			if x.columns[k] == nil {
				x.columns[k] = &rowReaders{}
			}
			x.columns[k].add(rg.R1, rg.R2, id)
		}
	default:
		if x.wide[sheet] == nil {
			x.wide[sheet] = map[grid.Range][]int{}
		}
		x.wide[sheet][rg] = append(x.wide[sheet][rg], id)
	}
}

// readers calls fn with every formula that reads cell k, and not again.
func (x *depIndex) readers(k cellKey, fn func(id int)) {
	if t := x.columns[cellKey{k.sheet, 0, k.col}]; t != nil {
		if x.taken[t] == nil {
			if x.taken == nil {
				x.taken = map[*rowReaders]*unread{}
			}
			x.taken[t] = &unread{}
		}
		t.readers(k.row, x.taken[t], fn)
	}
	for rg, ids := range x.wide[k.sheet] {
		if rg.Contains(k.row, k.col) {
			for _, id := range ids {
				fn(id)
			}
			delete(x.wide[k.sheet], rg)
		}
	}
}

// readersOf calls fn with every formula that reads cell k, leaving them in
// the index (readers drops them), for tracing from one cell after another.
// A formula may be given more than once.
func (x *depIndex) readersOf(k cellKey, fn func(id int)) {
	if t := x.columns[cellKey{k.sheet, 0, k.col}]; t != nil {
		t.readers(k.row, nil, fn)
	}
	for rg, ids := range x.wide[k.sheet] {
		if rg.Contains(k.row, k.col) {
			for _, id := range ids {
				fn(id)
			}
		}
	}
}

// ready makes what the index is asked with; one that several use at once is made ready before.
func (x *depIndex) ready() {
	for _, t := range x.columns {
		t.ready()
	}
}

// resolver turns the names and tables a formula uses into ranges. It is made whole
// (see placeNames) and then only read: the versions of a held workbook share one,
// and several goroutines ask it at once.
type resolver struct {
	excelModes
	names  map[string][]nameDef // lower-cased name → definitions
	tables []tableNow
	// renames gives a formula the names of table columns renamed after
	// their headers this session, which it takes when saved (nil: none).
	renames func(text, sheet string, row, col int) string
	arrays  map[cellKey]bool // cells anchoring array formulas, where there are tables
	links   bool             // some name's text may lead to another workbook (see external.go)
	sums    bool             // some name's text calls SUBTOTAL or AGGREGATE
	spills  bool             // some name's text may read a dynamic array whole (D2#)
	// whole: ranges answers for a formula that is worked out now, which has its volatile
	// functions read what they are given: what they look at beside is the caller's to add.
	whole  bool
	sheets []string // in order, for references across several (Jan:Mar!B2)
	moved  bool     // rows, columns or sheets changed: such references may take in others now
	// told keeps what valueReads and depsOf told of formulas, where the
	// resolver serves one edit after another of a held workbook; nil: it does not.
	told *toldReads
}

type nameDef struct {
	scope string // lower-cased sheet, "" for the workbook
	text  string
}

func (e *Editor) resolver() *resolver {
	rs := &resolver{names: map[string][]nameDef{}}
	rs.sheets = e.f.GetSheetList()
	if e.wb != nil {
		rs.excelModes = modesOf(e.wb)
		if len(rs.tablesOf) > 0 {
			rs.tablesOf = nil
			for _, sheet := range rs.sheets {
				if sh := e.wb.Sheet(sheet); sh != nil && len(sh.WhatIf) > 0 {
					moved := e.whatIfOn(sheet)
					for _, was := range sh.WhatIf {
						if now, ok := moved[was]; ok {
							rs.addWhatIf(sheet, now)
						}
					}
				}
			}
		}
	}
	for _, n := range e.f.GetDefinedName() {
		if strings.HasPrefix(n.Name, "_xlnm.") {
			continue
		}
		scope := ""
		if n.Scope != "" && !strings.EqualFold(n.Scope, "Workbook") {
			scope = strings.ToLower(n.Scope)
		}
		k := strings.ToLower(n.Name)
		rs.names[k] = append(rs.names[k], nameDef{scope, strings.TrimPrefix(n.RefersTo, "=")})
	}
	for _, t := range e.patches.tables {
		if tn, ok := t.now(e.patches.rangeRewrites); ok {
			// Column names as saved: after their headers.
			if x, ok := e.patches.tableXML[strings.ToLower(t.part)]; ok {
				tn.columns = columnNames(x)
			}
			rs.tables = append(rs.tables, tn)
		}
	}
	if len(rs.tables) > 0 {
		rs.arrays = map[cellKey]bool{}
		for k := range e.legacyArrays() {
			rs.arrays[k] = !e.changed.has(k)
		}
		for sheet, lay := range e.layouts {
			for at := range lay.spills {
				k := keyOf(sheet, at[0], at[1])
				rs.arrays[k] = !e.changed.has(k)
			}
		}
		for sheet, cells := range e.patches.dynamic {
			for cell, dynamic := range cells {
				if row, col, ok := grid.ParseCell(cell); ok && dynamic {
					rs.arrays[keyOf(sheet, row, col)] = true // written as one this session
				}
			}
		}
	}
	if len(e.patches.columnRenames) > 0 {
		rs.renames = func(text, sheet string, row, col int) string {
			return e.patches.renameColumns(text, func(cr *columnRename) bool {
				return strings.EqualFold(cr.sheet, sheet) && cr.ref.Contains(row, col)
			})
		}
	}
	rs.placeNames()
	return rs
}

// wbResolver is the resolver of a workbook as read.
func wbResolver(wb *grid.Workbook) *resolver {
	rs := &resolver{excelModes: modesOf(wb), names: map[string][]nameDef{}, sheets: wb.SheetNames()}
	for _, n := range wb.Names {
		k := strings.ToLower(n.Name)
		rs.names[k] = append(rs.names[k], nameDef{strings.ToLower(n.Scope), n.Ref})
	}
	for _, s := range wb.Sheets {
		for _, t := range s.Tables {
			rs.tables = append(rs.tables, tableReadFrom(s.Name, t))
		}
	}
	for _, s := range wb.Sheets {
		for _, a := range s.Arrays {
			if rs.arrays == nil {
				rs.arrays = map[cellKey]bool{}
			}
			rs.arrays[keyOf(s.Name, a.R1, a.C1)] = true
		}
	}
	rs.placeNames()
	return rs
}

// subtotals tells whether a formula leaves hidden rows out: by SUBTOTAL or
// AGGREGATE, its own or that of a name it uses, however deep.
func (rs *resolver) subtotals(f *formulaAt) bool {
	if up := strings.ToUpper(calcOf(f)); !rs.sums && !strings.Contains(up, "SUBTOTAL") && !strings.Contains(up, "AGGREGATE") {
		return false // its names call neither, whatever they are
	}
	return rs.anyText(calcOf(f), func(text string) bool {
		up := strings.ToUpper(text)
		return (strings.Contains(up, "SUBTOTAL") || strings.Contains(up, "AGGREGATE")) && hasFn(text, "SUBTOTAL", "AGGREGATE")
	})
}

// readsSpill tells whether a formula reads the whole result of a dynamic array (D2#), itself
// or by a name it uses, however deep.
func (rs *resolver) readsSpill(text string) bool {
	if !rs.spills && !maySpill(text) {
		return false
	}
	return rs.anyText(text, func(text string) bool {
		if !maySpill(text) {
			return false
		}
		reads := hasFn(text, "ANCHORARRAY")
		formula.SpillRefs(text, "", func(ref, _ string) string { reads = true; return ref })
		return reads
	})
}

func maySpill(text string) bool {
	return strings.Contains(text, "#") || strings.Contains(text, "ANCHORARRAY")
}

// anyText tells whether is holds for a formula's text or that of a name it uses, however
// deep. A name that several sheets have is looked at in all of them.
func (rs *resolver) anyText(text string, is func(text string) bool) bool {
	var seen map[string]bool
	var look func(text string) bool
	look = func(text string) bool {
		if is(text) {
			return true
		}
		if len(rs.names) == 0 || seen[text] {
			return false
		}
		if seen == nil {
			seen = map[string]bool{}
		}
		seen[text] = true
		d := formula.DepsOf(text)
		used := func(name string) bool {
			return slices.ContainsFunc(rs.names[strings.ToLower(name)], func(d nameDef) bool { return look(d.text) })
		}
		return slices.ContainsFunc(d.Names, used) || slices.ContainsFunc(d.Scoped, func(n formula.ScopedName) bool { return used(n.Name) })
	}
	return look(text)
}

// ranges lists what a formula on sheet reads; ok is false when that cannot
// be told (a volatile formula, a table that is gone).
func (rs *resolver) ranges(sheet string, row, col int, d formula.Deps, depth int) (out []formula.Ref, ok bool) {
	if d.Volatile && !rs.whole || depth > 8 {
		return nil, false
	}
	if len(d.Refs) > 0 {
		out = make([]formula.Ref, 0, len(d.Refs))
	}
	for _, r := range d.Refs {
		if r.Sheet == "" {
			r.Sheet = sheet
		}
		out = append(out, r)
	}
	for _, n := range d.Scoped {
		// Data!Rate: the name as sheet Data sees it, whatever Rate is here.
		if strings.EqualFold(n.Sheet, sheet) {
			continue
		}
		sub, ok := rs.ranges(n.Sheet, row, col, formula.Deps{Names: []string{n.Name}}, depth+1)
		if !ok {
			return nil, false
		}
		out = append(out, sub...)
	}
	for _, n := range d.Names {
		defs := rs.names[strings.ToLower(n)]
		var def *nameDef
		for i := range defs {
			if defs[i].scope == strings.ToLower(sheet) || defs[i].scope == "" && def == nil {
				def = &defs[i]
			}
		}
		if def == nil {
			if t := rs.table(n); t != nil {
				out = append(out, formula.Ref{Sheet: t.sheet, Range: t.ref}) // a table's name: its cells
			}
			continue // else not a name: #NAME?, which no edit changes
		}
		nd := formula.DepsOf(def.text)
		for _, r := range nd.Refs {
			if r.Sheet == "" {
				return nil, false // a name relative to where it is used
			}
		}
		sub, ok := rs.ranges(sheet, row, col, nd, depth+1)
		if !ok {
			return nil, false
		}
		out = append(out, sub...)
	}
	more, _, ok := rs.beyond(sheet, row, col, d, depth)
	if !ok {
		return nil, false
	}
	out = append(out, more...)
	if len(d.Tables) > 0 {
		// Structured references are read once translated into the cells
		// they stand for (see calcText); one that is not cannot be told.
		return nil, false
	}
	return out, true
}

// tableRanges is what a formula's table references can read: the whole of
// each table; ok is false when that cannot be told either.
func (rs *resolver) tableRanges(f *formulaAt, d formula.Deps) ([]formula.Ref, bool) {
	if len(d.Tables) == 0 || d.Volatile && !rs.whole {
		return nil, false
	}
	plain := d
	plain.Tables = nil
	out, ok := rs.ranges(f.sheet, f.row, f.col, plain, 0)
	if !ok {
		return nil, false
	}
	for _, name := range d.Tables {
		var t *tableNow
		if name == "" {
			for i := range rs.tables {
				if strings.EqualFold(rs.tables[i].sheet, f.sheet) && rs.tables[i].ref.Contains(f.row, f.col) {
					t = &rs.tables[i]
				}
			}
		} else {
			t = rs.table(name)
		}
		if t == nil {
			return nil, false
		}
		out = append(out, formula.Ref{Sheet: t.sheet, Range: t.ref})
	}
	return out, true
}

// calcState is what working out results needs from an editing session.
type calcState struct {
	models    []tableModel
	timing    *BatchTime
	formulas  *formulas      // the workbook's formulas as they stand
	known     *knownFormulas // what is known of them already, in place of formulas
	rs        *resolver
	changed   *Marks                // cells written, by sheet name
	carried   map[cellKey]carryKind // formulas moved that showed an error, or had no result, already
	recompute map[cellKey]bool      // formulas an edit of rows, columns or sheets reached
	shown     map[string]bool       // sheets, lower-cased, whose hidden rows or filter changed
	regrown   map[cellKey]bool      // among changed, formulas only regrown as Excel would (see Editor.regrown)
	edited    bool                  // rows, columns or sheets changed
	budget    time.Duration         // for computing results; 0: recalcBudget
	// late: the workbook has formulas left out for want of time, which are not tried again
	// but for those the edit reaches, or where a program gives more time.
	late bool
	// restore stores again the results of formulas not recomputed: an
	// edit of rows took them off with their formulas (see relines).
	restore bool
	// unshared are formulas whose results are stored again too, where
	// unsharing marked them as text.
	unshared map[cellKey]bool
	order    func(sheet string) int
	// calcFile is the workbook to compute in, as the engine reads it, and
	// the plan for the formulas being computed (see calcplan.go).
	calcFile func(list []*formulaAt, rs *resolver, computing map[*formulaAt]bool) (engine.Book, calcPlan, error)
	date1904 bool
	// dynamic tells whether a formula is a dynamic array, whose whole
	// result is kept (see spill.go).
	dynamic func(sheet string, row, col int) bool
	// legacy gives the range of a legacy array formula (entered with
	// Ctrl+Shift+Enter) over several cells anchored at a cell, whose
	// whole result is laid out over it; nil where the editor does not.
	legacy func(sheet string, row, col int) (grid.Range, bool)
	// multi tells whether a cell anchors a legacy array formula over
	// several cells (its other cells hold its result).
	multi func(sheet string, row, col int) bool
	// spills tells whether working out a formula is for the full editor alone, a dynamic
	// array or what reads one whole: errUpgrade where the edit reaches one. nil where the
	// editor lays them out.
	spills func(f *formulaAt) bool
	// deferArrays: legacy arrays over several cells the streaming editor
	// does not fill go to the full editor, which says what it cannot.
	deferArrays bool
	// within tells whether a cell lies inside another cell's legacy array
	// formula, where Excel allows no formula of its own.
	within func(sheet string, row, col int) bool
	// oneCell tells whether a cell anchors a legacy array formula in one
	// cell, whose result larger than it is unknown (see oneCellNote).
	oneCell func(sheet string, row, col int) bool
	// blocked tells whether a formula is a dynamic array showing #SPILL!.
	blocked func(f *formulaAt) bool
	// arrayless tells whether the workbook is sure to hold no array formula;
	// nil where it is not told.
	arrayless func() bool
	// ahead begins to work out what calcFile needs, beside; nil where that is no
	// use.
	ahead func()
	// was is what the workbook's formulas read before the edit, where that is
	// known.
	was *reading
}

// calcResult is what working out results gives.
type calcResult struct {
	results  map[string]map[string]grid.Cell // by lower-cased sheet and cell; Empty removes a result
	dropped  map[cellKey]string              // why a formula has no stored result, or what its error means
	warnings []string
	touched  Marks               // cells whose values changed, by lower-cased sheet
	arrays   map[cellKey]spilled // whole results of dynamic arrays computed
	legacy   map[cellKey]laidOut // whole results of legacy array formulas over several cells
	unsure   map[cellKey]bool    // results kept though out of date, which the stamp leaves out (see external.go)
	// effects are the results recomputed that moved, went or became
	// errors, for the change report (see effects.go).
	effects []ResultChange
	// reads is what the formulas read, for the state after the edit, and cycle
	// says some refer to each other.
	reads *reading
	cycle bool
	// late: some formula has no result for want of time, now or before; clocked: it was now.
	// untouched: nothing was gone through at all.
	late, clocked, untouched bool
	// still: nothing a formula reads changed, nor any formula, and all have their results.
	still bool
}

// laidOut is a legacy array formula's whole result, over its range.
type laidOut struct {
	sheet string
	rg    grid.Range
	arr   *engine.Arr
}

// spilled is a dynamic array's whole result.
type spilled struct {
	sheet string // as the workbook spells it
	arr   *engine.Arr
}

// recalc works out the results to store: every formula a change in this
// session can have reached, and the ones whose results were missing or
// stale when the file was opened, as far as time allows.
func (e *Editor) recalc() error {
	e.spillAgain()
	res, err := e.results()
	if err != nil {
		return err
	}
	// Dynamic arrays spill: their results are laid out, then what reads
	// the cells they fill is worked out again.
	for pass := 0; pass < 8; pass++ {
		changed, err := e.spillResults(res)
		if err != nil {
			return err
		}
		if !e.spillAgain() && !changed {
			break
		}
		if res, err = e.results(); err != nil {
			return err
		}
	}
	e.patches.results, e.dropped, e.patches.touched, e.patches.unsure = res.results, res.dropped, res.touched, res.stampNote()
	e.patches.blanks = nil
	for _, f := range e.resFormulas {
		e.patches.keepBlank(f)
	}
	if err := e.layLegacy(res); err != nil {
		return err
	}
	e.keepSpills(res)
	e.warnings = append(warnedOnce(e.warnings, res.warnings), e.inWayWarnings(res)...)
	return nil
}

// results works out the results the session's state gives, once per
// state.
func (e *Editor) results() (calcResult, error) {
	if e.res != nil && e.resAt == e.edits {
		return *e.res, nil
	}
	if e.untouched() {
		res := calcResult{results: map[string]map[string]grid.Cell{}, dropped: map[cellKey]string{}, reads: e.reads, still: true, untouched: true}
		e.res, e.resAt, e.resFormulas = &res, e.edits, nil
		return res, nil
	}
	all, err := e.formulasNow()
	if err != nil {
		return calcResult{}, err
	}
	st := calcState{budget: e.budget, was: e.reads, formulas: formulasBy(all), rs: e.resolver(), changed: &e.changed, carried: e.carried, recompute: e.recompute, regrown: e.regrown, shown: e.shown,
		edited: e.structural || e.sheetsChanged, restore: e.lines != nil, unshared: e.unshared, order: e.sheetIndex, calcFile: e.calcFile,
		dynamic: func(sheet string, row, col int) bool { return e.wasDynamic(sheet, grid.CellName(row, col)) }}
	if e.wb != nil {
		st.date1904 = e.wb.Date1904
	}
	st.rereadTables(e.wb)
	st.blocked = e.isBlocked
	broken := map[cellKey]bool{}
	for _, k := range e.brokenArrays {
		broken[k] = true
	}
	// Legacy arrays follow edits of rows, columns and sheets (see relines
	// and sheetEdit); one an edit broke is unknown.
	st.legacy = e.legacyAt
	st.multi = func(sheet string, row, col int) bool {
		_, ok := e.legacyAt(sheet, row, col)
		return ok || broken[keyOf(sheet, row, col)]
	}
	st.within = func(sheet string, row, col int) bool {
		rg, ok := e.legacyArrayIn(sheet, row, col)
		return ok && (rg.R1 != row || rg.C1 != col)
	}
	st.oneCell = func(sheet string, row, col int) bool {
		rg, ok := e.legacyArrays()[keyOf(sheet, row, col)]
		return ok && rg.Rows()*rg.Cols() == 1
	}
	st.arrayless = e.arrayless
	if len(st.rs.tablesOf) > 0 {
		st.models = e.tableModels(st.rs)
	}
	st.ahead = func() { _, _ = e.stateNow() }
	st.late = lateAt(e.path) || e.wb != nil && e.wb.Late
	st.timing = batchTime(e.path)
	res, err := computeResults(st)
	e.clocked = e.clocked || res.clocked
	if err != nil {
		return res, err
	}
	e.res, e.resAt, e.resFormulas = &res, e.edits, all
	return res, nil
}

// untouched is calcState.unchanged of an act on a version held in memory, told without
// going through its formulas: reads is what is known of that very version, whose formulas
// all have their results (see thinNo).
func (e *Editor) untouched() bool {
	if e.thin == nil || e.reads == nil || !e.sameCells() || len(e.recompute)+len(e.shown)+len(e.unshared) > 0 || e.lines != nil {
		return false
	}
	r := e.reads
	return !r.linked && !r.outside && r.acyclic && !(r.rs.moved && r.spans) && r.rs.same(e.resolver())
}

// sameCells tells whether the edits so far left every cell what it holds, where it stands.
func (e *Editor) sameCells() bool {
	return e.changed.Len() == 0 && !e.structural && !e.sheetsChanged
}

// arrayless tells whether the workbook holds no array formula, as opened or
// entered since.
func (e *Editor) arrayless() bool {
	if len(e.legacyArrays()) > 0 || hasCells(e.patches.dynamic) {
		return false
	}
	for _, lay := range e.layouts {
		if lay != nil && len(lay.spills) > 0 {
			return false
		}
	}
	return !slices.ContainsFunc(e.wb.Sheets, func(s *grid.Sheet) bool { return len(s.Arrays) > 0 })
}

// calcFile is the workbook the engine works in: the one being edited, as
// it stands, read as sheets reads files.
func (e *Editor) calcFile(list []*formulaAt, rs *resolver, computing map[*formulaAt]bool) (engine.Book, calcPlan, error) {
	plan := newPlan(list, rs, computing)
	wb, err := e.stateNow()
	if err != nil {
		return nil, plan, err
	}
	at := map[cellKey]*formulaAt{}
	for _, x := range list {
		at[keyOf(x.sheet, x.row, x.col)] = x
	}
	book := &gridBook{wb: wb, rs: rs, text: func(sheet string, row, col int, text string) string {
		if g := at[keyOf(sheet, row, col)]; g != nil {
			return calcOf(g)
		}
		if sheet == "" { // a name's
			return rs.calcText(&formulaAt{text: text})
		}
		return text
	}}
	if e.wb != nil && slices.ContainsFunc(e.wb.Sheets, func(s *grid.Sheet) bool { return len(s.WhatIf) > 0 }) {
		book.tableSource = e.wb
		book.invalid = rs.tablesOf
	}
	plan.native = nativeAggregates(func(n string) bool { return wb.Sheet(n) != nil }, e.used, func(j *judge, sheet string, r, c int) (grid.Cell, bool) {
		if g := at[keyOf(sheet, r, c)]; g != nil {
			res := j.result(g)
			return res.v, res.err == nil
		}
		v, _ := book.Cell(sheet, r, c)
		if v.Kind == engine.Error && v.Str == engine.ErrUnsupported {
			// An unknown is not an Excel error to skip in COUNT. Only a
			// picture is known to be filled, so let COUNTA see its kind.
			raw := wb.Sheet(sheet).Get(r, c)
			return raw, raw.Kind == grid.Picture
		}
		return calcToCell(v), true
	})
	return book, plan, nil
}

// wrote tells whether the command wrote the cell: changed, and not only
// a formula whose references were regrown as Excel would.
func (st calcState) wrote(k cellKey) bool {
	return st.changed.has(k) && !st.regrown[k]
}

// store gives a formula's cell its result.
func (r *calcResult) store(f *formulaAt, v grid.Cell) {
	s := strings.ToLower(f.sheet)
	if r.results[s] == nil {
		r.results[s] = map[string]grid.Cell{}
	}
	r.results[s][grid.CellName(f.row, f.col)] = v
}

// storeAgain stores again the results of the formulas not computed, where
// the edit took them off (see calcState.restore and unshared).
func (st calcState) storeAgain(out *calcResult, all *formulas, computing map[*formulaAt]bool) {
	if !st.restore && len(st.unshared) == 0 {
		return
	}
	for _, f := range all.list {
		k := keyOf(f.sheet, f.row, f.col)
		unshared := st.unshared[k]
		if computing[f] || !st.restore && !unshared {
			continue
		}
		v := f.stored
		if f.pending {
			v = grid.Cell{}
		}
		// An unshared formula without a result loses the text mark too.
		if v.Kind == grid.Empty && !unshared {
			continue
		}
		if _, done := out.results[k.sheet][grid.CellName(f.row, f.col)]; !done {
			v.Computed = true // as stored: an array keeps the rest of its result
			out.store(f, v)
		}
	}
}

// unchanged tells whether the session changed nothing that a formula reads, nor
// any formula, in a workbook known to have all its results and no circular
// reference: then there is nothing to work out, or say.
func (st calcState) unchanged(fs []*formulaAt) bool {
	if st.was == nil || st.changed.Len()+len(st.recompute)+len(st.shown) > 0 || st.edited || st.was.linked || st.was.outside || !st.was.acyclic {
		return false
	}
	return !slices.ContainsFunc(fs, func(f *formulaAt) bool { return f.pending }) && st.was.tells(fs, st.rs)
}

// limitOf is how long a calculation may take: what is usual, or what a program gave.
func limitOf(usual time.Duration) time.Duration {
	if w := work.Now(); w != nil && w.Time > 0 {
		return w.Time
	}
	return usual * patience
}

// moreTime tells whether a program gave the time itself: what was left out before is tried
// again then.
func moreTime() bool {
	w := work.Now()
	return w != nil && w.More
}

// lateAt tells whether the workbook held at a path has formulas left out for want of time.
func lateAt(path string) bool {
	st, ok := HeldState(path)
	return ok && st != nil && st.late
}

// firstWithin is the first formula but f that stands in a range of f's sheet, nil for none.
func firstWithin(all *formulas, f *formulaAt, rg grid.Range) (first *formulaAt) {
	if rg.Rows() > len(all.list) || rg.Rows()*rg.Cols() > len(all.list) {
		for _, g := range all.list {
			if strings.EqualFold(g.sheet, f.sheet) && g != f && rg.Contains(g.row, g.col) &&
				(first == nil || g.row < first.row || g.row == first.row && g.col < first.col) {
				first = g
			}
		}
		return first
	}
	for r := rg.R1; r <= rg.R2; r++ {
		for c := rg.C1; c <= rg.C2; c++ {
			if g := all.at.get(f.sheet, r, c); g != nil && g != f {
				return g
			}
		}
	}
	return nil
}

// shapeOnly tells whether a reader found by the index reads no values,
// as in COLUMNS(1:1). A sort or write there changes no input; an edit
// changing the shape reaches the formula directly (recompute). Keep table
// references: the table itself may have grown. A held workbook's index
// no longer has the individual readings, so ask only where necessary.
func (rs *resolver) shapeOnly(f *formulaAt, read *readFormula) bool {
	if f.text != calcOf(f) {
		return false
	}
	if read != nil {
		return read.whole && len(read.values) == 0
	}
	if !formula.AsksShape(f.text) {
		return false
	}
	values, whole := rs.valueReads(f)
	return whole && len(values) == 0
}

// computeResults works out the results to store for a session's state.
func computeResults(st calcState) (calcResult, error) {
	out := calcResult{results: map[string]map[string]grid.Cell{}, dropped: map[cellKey]string{}}
	all, rs, budget := st.formulas, st.rs, limitOf(cmp.Or(st.budget, recalcBudget))
	if st.known == nil {
		rs.moved = st.edited
	}

	// The formulas to recompute: those written or moved by an edit, and
	// everything that reads what changed, transitively.
	// Dependencies are read off the text the calculator computes, where
	// table references stand translated into their cells.
	var list []*formulaAt
	var reads *reading
	ready := func() {}
	if st.known == nil {
		list = all.list
		setCalc(list, rs)
		if len(st.models) == 0 && st.unchanged(list) {
			// Every result stands, and is there.
			out.untouched = true
			out.reads = st.was
			st.storeAgain(&out, all, nil)
			return out, nil
		}
		if st.ahead != nil && st.changed.Len()+len(st.recompute) > 0 {
			var made fault.Group
			made.Go("what is needed ahead of a calculation", st.ahead)
			defer made.Wait()
			ready = made.Wait
		}
		kept := anyHeld()
		if reads = readFor(list, rs, kept); kept {
			out.reads = reads
		}
	}
	values := func(i int, f *formulaAt) ([]formula.Ref, bool) {
		if st.known != nil {
			return rs.valueReads(f) // which keeps what it told
		}
		return reads.values(i, f)
	}
	must := map[*formulaAt]bool{}
	// A fix sets a budget even when it asks for the usual time. A plain
	// edit leaves the previous attempt's missing results for that fix.
	leave := st.late && st.budget == 0 && !moreTime()
	missing := 0
	if st.known != nil {
		// Of all formulas, those this reaches or has to compute alone.
		all = &formulas{}
		if st.changed.Len() > 0 { // else not even what reads who knows what is reached
			for k := range st.known.reached(st.changed) {
				f := st.known.at(k)
				all.add(f)
				must[f] = true
			}
		}
		missing = st.known.addPending(all, leave)
	} else if st.changed.Len() > 0 || len(st.recompute) > 0 || len(st.shown) > 0 || st.edited || slices.ContainsFunc(st.models, func(m tableModel) bool { return m.stale }) {
		var rowsRead []*formulaAt // those that leave hidden rows out, over sheets where they changed
		for id, f := range list {
			r := &reads.reads[id]
			if reads.linked && (f.stored.Kind != grid.Empty || f.staleRes != nil) && rs.linked(calcOf(f), f.sheet) {
				if _, ok := rs.ranges(f.sheet, f.row, f.col, formula.DepsOf(calcOf(f)), 0); !ok {
					if _, refs, ok := rs.linkedReads(f); ok {
						r.refs, r.always = refs, false
					}
				}
			}
			if !r.always && st.shown != nil && slices.ContainsFunc(r.refs, func(r formula.Ref) bool { return st.shown[strings.ToLower(cmp.Or(r.Sheet, f.sheet))] }) && rs.subtotals(f) {
				rowsRead = append(rowsRead, f)
			}
		}
		reads.index()
		var queue []cellKey
		reach := func(f *formulaAt) {
			if !must[f] {
				must[f] = true
				queue = append(queue, keyOf(f.sheet, f.row, f.col))
			}
		}
		hot := reads.x.hot(list) // of a column without formulas that none reads, no cell reaches one
		for key, cells := range st.changed.Sheets() {
			cols := hot[key]
			for row, col := range cells.All() {
				if col >= len(cols) || !cols[col] {
					continue
				}
				if f := all.at.get(key, row, col); f != nil {
					reach(f)
				} else {
					queue = append(queue, cellKey{key, row, col})
				}
			}
		}
		for k := range st.recompute {
			if f := all.get(k); f != nil {
				reach(f)
			}
		}
		for _, f := range rowsRead {
			reach(f)
		}
		for _, id := range reads.x.always {
			reach(list[id])
		}
		w := &walk{x: reads.x, found: func(id int) {
			if f := list[id]; !rs.shapeOnly(f, &reads.reads[id]) {
				reach(f)
			}
		}}
		// A table may feed a second model, directly or through formulas.
		// Follow both kinds of dependency until no more outputs change.
		var invalid excelModes
		models := st.models
		if len(models) == 0 && len(rs.tablesOf) > 0 {
			// A direct streaming edit has no input metadata.
			for sheet, ranges := range rs.tablesOf {
				for _, rg := range ranges {
					models = append(models, tableModel{sheet: sheet, output: rg})
				}
			}
		}
		for {
			for len(queue) > 0 {
				k := queue[0]
				queue = queue[1:]
				w.readers(k)
			}
			if len(models) == 0 {
				break
			}
			var next excelModes
			left := models[:0]
			for _, m := range models {
				if m.affected(st, must, invalid) {
					next.addWhatIf(m.sheet, m.output)
					invalid.addWhatIf(m.sheet, m.output)
				} else {
					left = append(left, m)
				}
			}
			if len(next.tablesOf) == 0 {
				break
			}
			models = left
			for i, f := range list {
				if next.readsWhatIf(reads.reads[i].values) != "" {
					reach(f)
				}
			}
		}
		rs.tablesOf = invalid.tablesOf
		if len(rs.tablesOf) > 0 {
			out.clearWhatIf(rs)
		}
	}

	ready()

	// Compute in a stable order: the ones that must change first, then
	// the missing ones while time lasts.
	var first, then []*formulaAt
	for _, f := range all.list {
		switch {
		case must[f]:
			first = append(first, f)
		case leave && f.pending && f.staleRes == nil:
			// No result to remove. A stale result, on the other hand,
			// must be judged before renewing the stamp.
			if len(must) > 0 && st.spills != nil && st.spills(f) {
				return out, errUpgrade // a reached formula might read its spill
			}
			missing++
		case f.pending:
			then = append(then, f)
		}
	}
	out.late = missing > 0
	order := func(fs []*formulaAt) {
		sort.Slice(fs, func(i, j int) bool {
			a, b := fs[i], fs[j]
			if a.sheet != b.sheet {
				return st.order(a.sheet) < st.order(b.sheet)
			}
			if a.row != b.row {
				return a.row < b.row
			}
			return a.col < b.col
		})
	}
	if st.spills != nil {
		if slices.ContainsFunc(first, st.spills) {
			return out, errUpgrade
		}
		if slices.ContainsFunc(then, st.spills) {
			return out, errUpgrade
		}
	}
	order(first)
	order(then)

	// The judge decides which of the calculator's answers hold (see
	// judge.go); those that do are typed by what each formula can produce.
	computing := map[*formulaAt]bool{}
	for _, f := range first {
		computing[f] = true
	}
	for _, f := range then {
		computing[f] = true
	}
	if st.known != nil {
		for _, f := range all.list {
			list = append(list, f)
		}
	}
	var eng *engine.Engine
	var plan calcPlan
	var j *judge
	if len(list) > 0 && len(computing) == 0 && st.arrayless != nil && st.arrayless() {
		// Nothing to compute: what is left to tell is which formulas refer to
		// themselves, and that takes no workbook to compute in.
		_, members := newCycleGraph(list, values, func(string) []grid.Range { return nil }).cycles()
		j = &judge{members: members}
	} else {
		book, p, err := st.calcFile(list, rs, computing)
		if err != nil {
			return out, err
		}
		plan = p
		if st.known != nil {
			list = plan.read // which has no link to another workbook
		} else {
			plan.keepLinked(list, rs, must)
		}
		eng = engine.New(book)
		eng.Date1904 = st.date1904
		start := time.Now()
		deadline := start.Add(budget)
		if t := st.timing; t != nil {
			deadline = deadline.Add(-t.Spent)
			defer func() { t.Spent += time.Since(start) }()
		}
		arrays := book.(arraysBook).arraysIn
		j = newJudge(eng, newCycleGraph(list, values, arrays), rs, computing, plan, func(f *formulaAt) (grid.Cell, bool) {
			return f.stored, f.stored.Kind != grid.Empty && !f.pending
		}, deadline)
		j.oneCell = st.oneCell
		j.g.loose = j.g.loose || st.known != nil && st.known.reads.anyLoose()
		j.blocked = st.blocked
		j.dynamic = st.dynamic
		if leave {
			j.leave = func(f *formulaAt) bool { return f.pending && f.staleRes == nil && !must[f] }
		}
		j.work.Begin(len(computing))
	}
	reads = nil // the graph has it: a large workbook's is much to keep while computing

	var unsupported, unprefixed []string
	store := func(f *formulaAt, v grid.Cell) {
		if v.Kind == grid.Empty {
			missing++
		}
		out.store(f, v)
	}
	var linked, kept []string
	for i, f := range append(first, then...) {
		ref := grid.FormatRef(f.sheet, grid.Range{R1: f.row, C1: f.col, R2: f.row, C2: f.col})
		key := keyOf(f.sheet, f.row, f.col)
		written := st.wrote(key)
		ok, why := j.holds(f)
		links := rs.linked(calcOf(f), f.sheet)
		if links && !ok && !plan.keeps(f) && strings.Contains(why, "another workbook") {
			// The file does not keep what it reads there. A result that this
			// change reached goes: what reads it would be computed from it.
			store(f, grid.Cell{})
			out.dropped[key] = why
			if i < len(first) {
				linked = append(linked, ref)
				if rc, keep := effectOf(f, written, st.carried[key], true, grid.Cell{}, false, why); keep {
					out.effects = append(out.effects, rc)
				}
			}
			continue
		}
		var v grid.Cell
		if ok {
			r := j.result(f)
			v = r.v
			if r.note != "" {
				out.dropped[key] = r.note
			} else if links && v.Kind == grid.Error && v.Text == "#REF!" && rs.linkedTable(calcOf(f), f.sheet) {
				out.dropped[key] = tableNote
			}
			if v.Kind == grid.Empty {
				// A formula shows a value; none means the calculator lost
				// its way.
				ok, why = false, noValue
			}
		}
		if ok && st.within != nil && st.within(f.sheet, f.row, f.col) {
			ok, why = false, withinArray
		}
		if ok && st.multi != nil && st.multi(f.sheet, f.row, f.col) {
			// Its other cells hold the rest of its result: laid out, or
			// the formula's result is not stored either.
			rg, can := grid.Range{}, false
			if st.legacy != nil {
				rg, can = st.legacy(f.sheet, f.row, f.col)
			}
			a, done := eng.ArrayOf(f.sheet, f.row, f.col)
			if _, _, agg := aggregateOf(calcOf(f)); !done && ok && agg {
				// An aggregate of references alone, taken natively: one
				// value, which fills the range.
				if r := j.result(f); r.err == nil && !j.isFrozen(f) {
					a, done = &engine.Arr{Rows: 1, Cols: 1, V: []engine.Value{cellToCalc(r.v)}}, true
				}
			}
			inside := ""
			if can {
				if g := firstWithin(all, f, rg); g != nil {
					inside = grid.CellName(g.row, g.col)
				}
			}
			switch {
			case inside != "":
				ok, why = false, holdsFormula(inside)
			case can && done:
				if out.legacy == nil {
					out.legacy = map[cellKey]laidOut{}
				}
				out.legacy[key] = laidOut{f.sheet, rg, a}
			case can:
				ok, why = false, "an array formula over several cells whose whole result sheets could not work out"
			default:
				ok, why = false, arrayNotFilled
			}
		}
		if (ok || why != "" && why == j.tooLarge(f)) && st.dynamic != nil && st.dynamic(f.sheet, f.row, f.col) {
			if j.blocked != nil && j.blocked(f) {
				// Its readers get #SPILL!; whether it still is, its result says.
				eng.Eval(f.sheet, f.row, f.col, calcOf(f))
			}
			if a, done := eng.ArrayOf(f.sheet, f.row, f.col); done {
				if out.arrays == nil {
					out.arrays = map[cellKey]spilled{}
				}
				out.arrays[key] = spilled{f.sheet, a}
			}
		}
		// An untouched result Excel alone can calculate stays in the
		// file (it may even be the starting point of iteration), never
		// in a calculation. An edit that reaches it invalidates it.
		keptMode := !ok && !must[f] && f.staleRes != nil && (rs.precision || rs.iterate && (j.cycle[f] || strings.Contains(why, iterateNote)) || len(rs.tablesOf) > 0 && strings.Contains(why, whatIfNote))
		if keptMode || !ok && plan.keeps(f) && j.outside(f) && !(why == arrayNotFilled && st.deferArrays) {
			// As for links to another workbook, the stamp does not
			// vouch for a result that stays for Excel's sake.
			if out.unsure == nil {
				out.unsure = map[cellKey]bool{}
			}
			out.unsure[key], out.dropped[key] = true, why
			// Where the edit took the formulas off and put them back (rows,
			// columns), or the library drops the result (an empty text), it
			// is stored again.
			var v grid.Cell
			if f.staleRes != nil {
				v = *f.staleRes
			}
			if st.restore || st.unshared[key] || v.Kind == grid.Text && v.Text == "" {
				v.Computed = true // as stored: an array keeps the rest of its result
				store(f, v)
			}
			continue
		}
		if !ok {
			// No stored result rather than a wrong or stale one.
			store(f, grid.Cell{})
			out.dropped[key] = why
			out.late = out.late || outOfTime(why)
			if !(why == arrayNotFilled && st.deferArrays) {
				if rc, keep := effectOf(f, written, st.carried[key], i < len(first), grid.Cell{}, false, why); keep {
					out.effects = append(out.effects, rc)
				}
			}
			switch {
			case i >= len(first) || written:
			case why == arrayNotFilled && st.deferArrays:
				// The full editor computes it (see Auto.full).
			case outOfTime(why): // counted together below
			case f.unprefixed:
				unprefixed = append(unprefixed, ref)
			case why == iterateNote && len(j.members) > 0: // said once for the cycle
			case !strings.HasPrefix(why, "circular reference"):
				unsupported = append(unsupported, fmt.Sprintf("%s (%s)", ref, why))
			}
			continue
		}
		store(f, v)
		if links && i < len(first) {
			kept = append(kept, ref)
		}
		if rc, keep := effectOf(f, written, st.carried[key], i < len(first), v, true, ""); keep {
			out.effects = append(out.effects, rc)
		}
	}
	out.cycle, out.clocked = len(j.members) > 0, j.late
	if cycle := j.members; len(cycle) > 0 {
		var list []string
		for _, f := range cycle[:min(len(cycle), 8)] {
			list = append(list, grid.FormatRef(f.sheet, grid.Range{R1: f.row, C1: f.col, R2: f.row, C2: f.col}))
		}
		if len(cycle) > 8 {
			list = append(list, fmt.Sprintf("and %d more", len(cycle)-8))
		}
		if rs.iterate {
			out.warnings = append(out.warnings, "iterative calculation is on: sheets cannot calculate this circular reference or its dependents; recalculate in Excel: "+strings.Join(list, ", "))
		} else if rs.precision {
			out.warnings = append(out.warnings, precisionNote)
		} else if len(cycle) == 1 {
			out.warnings = append(out.warnings, fmt.Sprintf("circular reference: %s refers to itself, so Excel cannot compute it; it has no stored result", list[0]))
		} else {
			out.warnings = append(out.warnings, fmt.Sprintf("circular reference: %d formulas refer to each other, so Excel cannot compute them; they have no stored result: %s",
				len(cycle), strings.Join(list, ", ")))
		}
	}
	st.storeAgain(&out, all, computing)
	// Cells whose values changed, for charts drawing them.
	out.touched = st.changed.clone()
	for sheet, cells := range out.results {
		for cell := range cells {
			r, c, _ := grid.ParseCell(cell)
			out.touched.Add(strings.ToLower(sheet), sheet, r, c)
		}
	}
	if len(unsupported) > 0 {
		list := unsupported
		if len(list) > 5 {
			list = append(list[:5:5], fmt.Sprintf("and %d more", len(unsupported)-5))
		}
		out.warnings = append(out.warnings, fmt.Sprintf("%s that this change reaches %s no stored result now; Excel computes %s on open: %s",
			countOf(len(unsupported), "formula"), map[bool]string{true: "has", false: "have"}[len(unsupported) == 1],
			map[bool]string{true: "it", false: "them"}[len(unsupported) == 1], strings.Join(list, "; ")))
	}
	if len(unprefixed) > 0 {
		list := unprefixed
		if len(list) > 5 {
			list = append(list[:5:5], fmt.Sprintf("and %d more", len(unprefixed)-5))
		}
		out.warnings = append(out.warnings, fmt.Sprintf("%s that this change reaches %s functions stored without the _xlfn. prefix Excel needs, so Excel shows #NAME? for %s until %s entered again (sheets check --fix adds it): %s",
			countOf(len(unprefixed), "formula"), map[bool]string{true: "calls", false: "call"}[len(unprefixed) == 1],
			map[bool]string{true: "it", false: "them"}[len(unprefixed) == 1], map[bool]string{true: "it is", false: "they are"}[len(unprefixed) == 1], strings.Join(list, ", ")))
	}
	if len(linked) > 0 {
		out.warnings = append(out.warnings, fmt.Sprintf("%s that this change reaches %s to another workbook, which only Excel can update; %s no stored result until it does: %s",
			countOf(len(linked), "formula"), map[bool]string{true: "links", false: "link"}[len(linked) == 1],
			map[bool]string{true: "it has", false: "they have"}[len(linked) == 1],
			strings.Join(linked[:min(len(linked), 5)], ", ")))
	}
	if len(kept) > 0 {
		out.warnings = append(out.warnings, keptWarning(kept))
	}
	if out.late {
		why := "a previous calculation ran out of time"
		if out.clocked {
			why = fmt.Sprintf("stopped computing formula results after %s", budget)
		}
		out.warnings = append(out.warnings, fmt.Sprintf("%s; %s still without a stored result; retry with sheets check --fix", why, countOf(missing, "formula")))
	}
	return out, nil
}

// valueOf is the stored result of a formula cell as read (Empty if none).
// staleOf is the result a formula stored that the file marks for
// recalculation: kept for the change report, never trusted.
func staleOf(c grid.Cell) *grid.Cell {
	if !c.Pending || c.Kind == grid.Empty {
		return nil
	}
	return &grid.Cell{Kind: c.Kind, Bool: c.Bool, Num: c.Num, Text: c.Text}
}

func valueOf(c grid.Cell) grid.Cell {
	if c.Pending {
		return grid.Cell{Pending: c.Formula == ""}
	}
	return grid.Cell{Kind: c.Kind, Bool: c.Bool, Num: c.Num, Text: c.Text}
}

func (e *Editor) sheetIndex(name string) int {
	i, _ := e.f.GetSheetIndex(name)
	return i
}

// stateNow is the workbook as it stands, read as sheets reads files (its
// formulas' stored results do not count: see formulasNow for those), once
// per state.
func (e *Editor) stateNow() (*grid.Workbook, error) {
	if e.calcWB != nil && e.calcAt == e.edits {
		return e.calcWB, nil
	}
	var p *pkg
	if e.thin != nil {
		e.thin.noteLoaded(e)
	}
	e.finishNotes()
	if e.patches.rewrites() {
		pt := *e.patches
		pt.stamp, pt.results, pt.touched, pt.dimensions = false, nil, Marks{}, nil
		list, _, err := patched(e.f.beside(), &pt)
		if err != nil {
			return nil, err
		}
		p = pkgOf(list)
	} else {
		list, err := writeWorkbook(e.f.beside())
		if err != nil {
			return nil, err
		}
		p = pkgOf(list)
	}
	var wb *grid.Workbook
	var err error
	if e.thin != nil {
		if e.patches.touchesRows() {
			e.thin.whole("what is written into the file at the end changes its cells")
			return nil, errThin
		}
		wb, _, _, err = e.thin.workbook(p, e.wb)
	} else {
		wb, _, _, err = p.parse()
	}
	if err != nil {
		return nil, err
	}
	for _, s := range wb.Sheets { // as serialize writes it
		s.FilterMode = e.patches.keepsFilterMode(s.Name, s.FilterChoice)
		s.FilterChoice = s.FilterChoice && !e.patches.noFilter[s.Name]
		for i := range s.Tables {
			for _, t := range e.patches.tables {
				if t.xml != nil && strings.EqualFold(t.name, s.Tables[i].Name) {
					s.Tables[i].Choice = filterChoice.Match(t.xml)
				}
			}
		}
	}
	e.calcWB, e.calcAt = wb, e.edits
	return wb, nil
}

// EvalAt computes a formula as if it were typed into a cell, over the
// workbook as it stands, without writing it: its value, with those it spills
// into the cells below and beside it. ok is false when the calculator cannot;
// why says why.
func (e *Editor) EvalAt(sheet string, row, col int, text string) (v [][]grid.Cell, why string, ok bool) {
	wb, err := e.stateNow()
	if err != nil {
		return nil, err.Error(), false
	}
	if e.wb != nil && e.wb.PrecisionAsDisplayed {
		return nil, precisionNote, false
	}
	rs := wbResolver(wb)
	stored := formula.ToFile(text)
	book := &atBook{gridBook: &gridBook{wb: wb, text: func(sheet string, row, col int, f string) string {
		return rs.calcText(&formulaAt{sheet: sheet, row: row, col: col, text: f})
	}}, sheet: sheet, row: row, col: col, array: dynamicFormula(stored, sheet, e.definedAs)}
	if !book.array {
		stored = withoutAt(stored)
	}
	eng := engine.New(book)
	if e.wb != nil {
		eng.Date1904 = e.wb.Date1904
	}
	text = rs.calcText(&formulaAt{sheet: sheet, row: row, col: col, text: formula.FromFile(stored)})
	r := judgedOf(eng.Eval(sheet, row, col, text))
	if r.err != nil {
		return nil, r.note, false
	}
	a, spills := eng.ArrayOf(sheet, row, col)
	if !book.array || !spills || a.Rows*a.Cols == 1 {
		return [][]grid.Cell{{r.v}}, "", true
	}
	v = make([][]grid.Cell, a.Rows)
	for i := range v {
		for j := range a.Cols {
			x := judgedOf(a.At(i, j))
			if x.err != nil {
				return nil, x.note, false
			}
			if x.v.Kind == grid.Empty {
				x.v = grid.Cell{Kind: grid.Number}
			}
			v[i] = append(v[i], x.v)
		}
	}
	return v, "", true
}

// atBook is a workbook with a formula typed into a cell, as a dynamic array
// or not.
type atBook struct {
	*gridBook
	sheet    string
	row, col int
	array    bool
}

func (b *atBook) ArrayAt(sheet string, row, col int) (int, int, engine.Area, bool) {
	if row == b.row && col == b.col && strings.EqualFold(sheet, b.sheet) {
		return row, col, engine.Area{R1: row, C1: col, R2: row, C2: col}, b.array
	}
	return b.gridBook.ArrayAt(sheet, row, col)
}

// An empty <v/> is a stored result, both with t="str" (Excel) and
// without it (XlsxWriter). A missing <v> is pending. Restore blanks
// before applying any new results, including explicit invalidations.
func (pt *patches) keepBlank(f *formulaAt) {
	if f.pending || f.written || !(f.stored.Kind == grid.Empty || f.stored.Kind == grid.Text && f.stored.Text == "") {
		return
	}
	s := strings.ToLower(f.sheet)
	if pt.blanks == nil {
		pt.blanks = map[string]map[string]grid.Kind{}
	}
	if pt.blanks[s] == nil {
		pt.blanks[s] = map[string]grid.Kind{}
	}
	pt.blanks[s][grid.CellName(f.row, f.col)] = f.stored.Kind
}

// linkNote says why a formula linking to another workbook has no result.
const linkNote = "it links to another workbook, which only Excel can update"

// rowsShown notes that rows of a sheet were hidden or shown, or its filter
// changed.
func (e *Editor) rowsShown(sheet string) {
	if e.shown == nil {
		e.shown = map[string]bool{}
	}
	e.shown[strings.ToLower(sheet)] = true
	e.edits++
}

// legacyAt finds the legacy array formula over several cells anchored at
// a cell (not a dynamic array, nor one this session wrote over).
func (e *Editor) legacyAt(sheet string, row, col int) (grid.Range, bool) {
	rg, ok := e.legacyArrays()[keyOf(sheet, row, col)]
	return rg, ok && rg.Rows()*rg.Cols() > 1
}

// legacyArrays are the legacy array formulas (entered with
// Ctrl+Shift+Enter, single cells too) where they stand now, by anchor:
// as opened, then followed through the session's edits.
func (e *Editor) legacyArrays() map[cellKey]grid.Range {
	if e.legacy != nil {
		return e.legacy
	}
	e.legacy = map[cellKey]grid.Range{}
	if e.wb == nil {
		return e.legacy
	}
	for _, s := range e.wb.Sheets {
		for _, a := range s.Arrays {
			if rg, ok := legacyArray(s, a.R1, a.C1); ok {
				e.legacy[keyOf(s.Name, a.R1, a.C1)] = rg
			}
		}
	}
	return e.legacy
}

// legacyArrayIn finds the legacy array formula whose range holds a cell.
func (e *Editor) legacyArrayIn(sheet string, row, col int) (grid.Range, bool) {
	k := strings.ToLower(sheet)
	for at, rg := range e.legacyArrays() {
		if at.sheet == k && rg.Contains(row, col) {
			return rg, true
		}
	}
	return grid.Range{}, false
}

// multiArrayAt finds the legacy array formula over several cells a sheet
// (as read) anchors at a cell.
func multiArrayAt(s *grid.Sheet, row, col int) (grid.Range, bool) {
	if a, ok := legacyArray(s, row, col); ok && a.Rows()*a.Cols() > 1 {
		return a, true
	}
	return grid.Range{}, false
}

// layLegacy lays the results of legacy array formulas over several cells
// out over their ranges, as Excel fills them: a result smaller than the
// range repeats a single row or column, and leaves #N/A beyond it.
func (e *Editor) layLegacy(res calcResult) error {
	for k, l := range res.legacy {
		s := strings.ToLower(l.sheet)
		for r := l.rg.R1; r <= l.rg.R2; r++ {
			for c := l.rg.C1; c <= l.rg.C2; c++ {
				if r == k.row && c == k.col {
					continue
				}
				v := spillValue(arrayElem(l.arr, r-l.rg.R1, c-l.rg.C1))
				if err := e.putValue(l.sheet, r, c, v); err != nil {
					return err
				}
				e.grow(l.sheet, grid.Range{R1: r, C1: c, R2: r, C2: c})
				if e.patches.results[s] == nil {
					e.patches.results[s] = map[string]grid.Cell{}
				}
				e.patches.results[s][grid.CellName(r, c)] = v
			}
		}
	}
	return nil
}

// arrayElem is the element of an array result a cell of its range shows.
func arrayElem(a *engine.Arr, i, j int) engine.Value {
	if a.Rows == 1 {
		i = 0
	}
	if a.Cols == 1 {
		j = 0
	}
	if i >= a.Rows || j >= a.Cols {
		return engine.Value{Kind: engine.Error, Str: "#N/A"}
	}
	return a.At(i, j)
}

// arrayNotFilled says why a legacy array over several cells has no result
// from the streaming editor, which does not lay arrays out.
const arrayNotFilled = "an array formula over several cells (entered with Ctrl+Shift+Enter), whose other cells this edit does not fill"

// warnedOnce adds warnings to those there are: one session may work results out
// twice, for a filter and as it saves, and finds the same again.
func warnedOnce(have, more []string) []string {
	for _, w := range more {
		if !slices.Contains(have, w) {
			have = append(have, w)
		}
	}
	return have
}
