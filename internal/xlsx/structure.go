package xlsx

import (
	"fmt"
	"maps"
	"path"
	"regexp"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
	"github.com/xuri/excelize/v2"
)

// Structural edits. excelize shifts formulas (on every sheet), names,
// merges, conditional formats, validations, filters and tables when rows
// or columns move; renames and deletions of sheets are completed here.

// InsertRows inserts n empty rows before row at.
func (e *Editor) InsertRows(sheet string, at, n int) error {
	if err := roomFor(e.wb.Sheet(sheet), sheet, e.used(sheet), false, at, n); err != nil {
		return err
	}
	if err := e.cutsArray(sheet, false, at, at-1); err != nil {
		return err
	}
	if err := e.checkLines(sheet, false, at, at, true); err != nil {
		return err
	}
	ins := lineInsert{at: at, n: n}
	for _, t := range e.tablesOn(sheet) {
		if t.headers > 0 && at == t.ref.R1+t.headers {
			ins.top, ins.c1, ins.c2, ins.last = true, t.ref.C1, t.ref.C2, t.ref.R2-t.totals
		}
	}
	err := e.relines(sheet, false, true, &ins,
		func(f, home string) string { return formula.InsertLines(f, home, sheet, false, at, n) },
		func(rg grid.Range) bool { return parted(rg.R1, rg.R2, at, n, grid.MaxRows) },
		func(r, c int) (int, int, bool) {
			if r >= at {
				r += n
			}
			return r, c, true
		},
		func() error {
			e.syncTables()
			return e.f.InsertRows(sheet, at, n)
		})
	if err != nil {
		return err
	}
	if err := e.movePanes(sheet, false, at, at+n-1, true); err != nil {
		return err
	}
	e.shiftExtent(sheet, func(r grid.Range) grid.Range {
		if r.R2 >= at {
			r.R2 += n
			if r.R1 >= at {
				r.R1 += n
			}
		}
		return r
	})
	e.recordOp(LineOp{Sheet: sheet, At: at, N: n})
	if err := e.levelLines(sheet, false, at, n); err != nil {
		return err
	}
	if err := e.lookRows(sheet, at-1, at, n, 0, 0); err != nil {
		return err
	}
	return fillCalculated(e, sheet, at, n)
}

// DeleteRows deletes rows from..to (inclusive).
func (e *Editor) DeleteRows(sheet string, from, to int) error {
	if err := e.checkTableRows(sheet, from, to); err != nil {
		return err
	}
	if err := e.cutsArray(sheet, false, from, to); err != nil {
		return err
	}
	mark, err := e.markAmong(sheet, false, from, to)
	if err != nil {
		return err
	}
	hide, err := e.hiddenAfter(sheet, from, to)
	if err != nil {
		return err
	}
	if err := e.checkLines(sheet, false, from, to, false); err != nil {
		return err
	}
	if err := e.deleteLines(sheet, false, from, to); err != nil {
		return err
	}
	if err := hide(); err != nil {
		return err
	}
	if mark {
		if err := e.passMark(sheet, false, from); err != nil {
			return err
		}
	}
	if err := e.movePanes(sheet, false, from, to, false); err != nil {
		return err
	}
	n := to - from + 1
	e.shiftExtent(sheet, func(r grid.Range) grid.Range {
		switch {
		case r.R1 > to:
			r.R1 -= n
			r.R2 -= n
		case r.R2 >= from:
			// What follows the deleted rows moves up into them.
			r.R1 = min(r.R1, from)
			r.R2 = max(from-1, r.R2-n)
		}
		return r
	})
	e.recordOp(LineOp{Sheet: sheet, At: from, N: -n})
	return nil
}

// hiddenAfter gives what brings the hidden rows right once rows from..to are
// deleted and a filter's header with them: excelize takes the filter off and
// shows most of its rows, whoever hid them. Excel shows those of a filter in
// use, and leaves others hidden.
func (e *Editor) hiddenAfter(sheet string, from, to int) (func() error, error) {
	none := func() error { return nil }
	if s := e.wb.Sheet(sheet); s == nil || len(s.HiddenRows) == 0 && !e.shown[strings.ToLower(sheet)] {
		return none, nil
	}
	wb, err := e.stateNow()
	if err != nil {
		return nil, err
	}
	s := wb.Sheet(sheet)
	if s == nil || s.Filter.R1 < from || s.Filter.R1 > to {
		return none, nil
	}
	return func() error {
		for _, run := range s.HiddenRows {
			for r := run.From; r <= run.To; r++ {
				now := r
				switch {
				case r > to:
					now -= to - from + 1
				case r >= from:
					continue
				}
				shows := s.FilterInUse() && s.Filter.R1 < r && r <= s.Filter.R2
				if err := e.f.SetRowVisible(sheet, now, shows); err != nil {
					return err
				}
			}
		}
		return nil
	}, nil
}

// InsertCols inserts n empty columns before column at.
func (e *Editor) InsertCols(sheet string, at, n int) error {
	if err := roomFor(e.wb.Sheet(sheet), sheet, e.used(sheet), true, at, n); err != nil {
		return err
	}
	tables, err := e.tablesAcross(sheet, at, at, true)
	if err != nil {
		return err
	}
	if err := e.cutsArray(sheet, true, at, at-1); err != nil {
		return err
	}
	if err := e.checkLines(sheet, true, at, at, true); err != nil {
		return err
	}
	err = e.relines(sheet, true, true, &lineInsert{cols: true, at: at, n: n},
		func(f, home string) string { return formula.InsertLines(f, home, sheet, true, at, n) },
		func(rg grid.Range) bool { return parted(rg.C1, rg.C2, at, n, grid.MaxCols) },
		func(r, c int) (int, int, bool) {
			if c >= at {
				c += n
			}
			return r, c, true
		},
		func() error {
			return e.withoutTables(sheet, func() error { return e.f.InsertCols(sheet, grid.ColName(at), n) })
		})
	if err != nil {
		return err
	}
	if err := e.movePanes(sheet, true, at, at+n-1, true); err != nil {
		return err
	}
	e.shiftExtent(sheet, func(r grid.Range) grid.Range {
		if r.C2 >= at {
			r.C2 += n
			if r.C1 >= at {
				r.C1 += n
			}
		}
		return r
	})
	e.recordOp(LineOp{Sheet: sheet, Cols: true, At: at, N: n})
	if err := e.tableLines(sheet, at, n, tables); err != nil {
		return err
	}
	if err := e.lookCols(sheet, at, n); err != nil {
		return err
	}
	return e.levelLines(sheet, true, at, n)
}

// DeleteCols deletes columns from..to (inclusive).
func (e *Editor) DeleteCols(sheet string, from, to int) error {
	tables, err := e.tablesAcross(sheet, from, to, false)
	if err != nil {
		return err
	}
	if err := e.cutsArray(sheet, true, from, to); err != nil {
		return err
	}
	if err := e.checkLines(sheet, true, from, to, false); err != nil {
		return err
	}
	if err := e.rejudge(sheet, "", from, to, true); err != nil {
		return err
	}
	for _, t := range tables {
		if err := e.rejudge(sheet, t.name, from, to, true); err != nil {
			return err
		}
	}
	for _, t := range tables {
		if err := e.dropColumnRefs(t, max(from, t.ref.C1)-t.ref.C1, min(to, t.ref.C2)-t.ref.C1); err != nil {
			return err
		}
	}
	mark, err := e.markAmong(sheet, true, from, to)
	if err != nil {
		return err
	}
	if err := e.deleteLines(sheet, true, from, to); err != nil {
		return err
	}
	if mark {
		if err := e.passMark(sheet, true, from); err != nil {
			return err
		}
	}
	if err := e.movePanes(sheet, true, from, to, false); err != nil {
		return err
	}
	n := to - from + 1
	e.shiftExtent(sheet, func(r grid.Range) grid.Range {
		switch {
		case r.C1 > to:
			r.C1 -= n
			r.C2 -= n
		case r.C2 >= from:
			r.C1 = min(r.C1, from)
			r.C2 = max(from-1, r.C2-n)
		}
		return r
	})
	e.recordOp(LineOp{Sheet: sheet, Cols: true, At: from, N: -n})
	return e.tableLines(sheet, from, -n, tables)
}

// movePanes keeps frozen rows and columns frozen across lines from..to
// inserted or deleted, as Excel does: lines among the frozen ones move the
// split.
func (e *Editor) movePanes(sheet string, cols bool, from, to int, insert bool) error {
	last := grid.MaxRows
	if cols {
		last = grid.MaxCols
	}
	return e.moveSplit(sheet, cols, func(split int) int { return splitAfter(split, from, to, insert, last) })
}

func (e *Editor) moveSplit(sheet string, cols bool, move func(int) int) error {
	// The recorded freeze (sheets view) moves as the pane does: it is
	// where the pane splits, not a cell whose content it follows.
	for _, rec := range e.Records() {
		if rec.Kind != "view" || len(rec.Args) == 0 || rec.Args[0] != "freeze" || !strings.EqualFold(rec.Sheet, sheet) {
			continue
		}
		at := rec.Range()
		y, x := at.R1-1, at.C1-1
		if cols {
			x = move(x)
		} else {
			y = move(y)
		}
		if moved := (grid.Range{R1: y + 1, C1: x + 1, R2: y + 1, C2: x + 1}); moved != at {
			if err := e.setAreas(rec, []grid.Range{moved}); err != nil {
				return err
			}
		}
	}
	p, err := e.f.beside().GetPanes(sheet)
	if err != nil || !p.Freeze {
		return err
	}
	split := &p.YSplit
	if cols {
		split = &p.XSplit
	}
	moved := move(*split)
	if moved == *split {
		return nil
	}
	*split = moved
	var kept []excelize.Selection
	for _, s := range p.Selection {
		if paneThere(s.Pane, p.XSplit, p.YSplit) {
			kept = append(kept, s)
		}
	}
	return freeze(e.f.beside(), sheet, grid.Range{R1: p.YSplit + 1, C1: p.XSplit + 1, R2: p.YSplit + 1, C2: p.XSplit + 1}, kept...)
}

// paneThere tells whether a sheet frozen after x columns and y rows has the
// pane a selection names.
func paneThere(pane string, x, y int) bool {
	switch pane {
	case "topRight":
		return x > 0
	case "bottomLeft":
		return y > 0
	case "bottomRight":
		return x > 0 && y > 0
	}
	return true
}

// splitAfter is where a frozen pane splits (the rows or columns kept in
// view) after lines from..to are inserted or deleted, as Excel moves it:
// lines inserted or deleted among the frozen ones move it, others not, and one line at the
// sheet's end is left below it.
func splitAfter(split, from, to int, insert bool, last int) int {
	if split == 0 || from > split {
		return split
	}
	if insert {
		return max(split, min(split+to-from+1, last-1))
	}
	return split - (min(to, split) - from + 1)
}

// deleteLines removes rows or columns from..to.
func (e *Editor) deleteLines(target string, cols bool, from, to int) error {
	n := to - from + 1
	return e.relines(target, cols, true, nil,
		func(f, home string) string { return formula.DeleteLines(f, home, target, cols, from, to) },
		func(rg grid.Range) bool {
			if cols {
				return rg.C1 <= to && rg.C2 >= from
			}
			return rg.R1 <= to && rg.R2 >= from
		},
		func(r, c int) (int, int, bool) {
			line := r
			if cols {
				line = c
			}
			switch {
			case line >= from && line <= to:
				return 0, 0, false // deleted with its line
			case line > to && cols:
				c -= n
			case line > to:
				r -= n
			}
			return r, c, true
		},
		func() error {
			if !cols {
				e.syncTables()
				return e.f.removeRows(target, from, to, len(e.whatIfOn(target)) != 0)
			}
			for i := to; i >= from; i-- {
				if err := e.withoutTables(target, func() error { return e.f.RemoveCol(target, grid.ColName(i)) }); err != nil {
					return err
				}
			}
			return nil
		})
}

// relines inserts or deletes rows or columns of target through op, keeping
// formulas right. excelize's own formula adjustment points references into
// deleted lines at their neighbours instead of #REF!, fails on LET and
// LAMBDA names, and re-parses every formula once per deleted line (minutes
// for a block of rows in a big sheet). So formulas are taken off first,
// rewritten in one pass (rewrite gets the formula and the sheet holding it),
// and put back where move says their cell went once op has moved cells,
// names, merges, conditional formats, validations, filters and tables.
//
// whole is whether the lines are whole rows or columns, not cells of a table.
//
// hit tells whether a range on the target sheet takes in, or spans, the
// lines that come or go: the result of a formula reading such a range can
// change, and is recomputed when saving.
func (e *Editor) relines(target string, cols, whole bool, ins *lineInsert, rewrite func(f, home string) string, hit func(grid.Range) bool, move func(r, c int) (int, int, bool), op func() error) error {
	var rules insertRules
	if ins != nil {
		rules = ins
	}
	return e.relineWith(target, cols, whole, rules, rewrite, hit, move, op)
}

// insertRules says what an insertion adds to a range, beyond moving its cells.
type insertRules interface {
	grown(f, home, sheet string) string
	into(lineEdit) lineEdit
	record(was, ref string) string
}

func (e *Editor) relineWith(target string, cols, whole bool, ins insertRules, rewrite func(f, home string) string, hit func(grid.Range) bool, move func(r, c int) (int, int, bool), op func() error, cuts ...grid.Run) error {
	grown := func(f, home string) string { // see lineInsert.grown
		f = rewrite(f, home)
		if ins != nil {
			f = ins.grown(f, home, target)
		}
		return f
	}
	e.ready(e.f.GetSheetList()...)
	rs := e.resolver()
	spills := map[string]map[[2]int]grid.Range{}
	for sheet, lay := range e.layouts {
		if lay != nil && len(lay.spills) > 0 {
			spills[sheet] = maps.Clone(lay.spills)
		}
	}
	now, err := e.formulasNow()
	if err != nil {
		return err
	}
	var all []*formulaAt
	for _, f := range now {
		all = append(all, f)
	}
	// Bottom-right first, so a shared formula's anchor goes last.
	sort.Slice(all, func(i, j int) bool {
		a, b := all[i], all[j]
		if a.sheet != b.sheet {
			return a.sheet < b.sheet
		}
		if a.row != b.row {
			return a.row > b.row
		}
		return a.col > b.col
	})
	// Not nil, even with no formula left: lines set means the formulas
	// opened with have moved (see formulasNow).
	keep := []formulaAt{}
	recompute := map[cellKey]bool{}
	// Legacy array formulas (Ctrl+Shift+Enter) are put back as such, over
	// their ranges where they now stand; one whose range the edit cuts
	// keeps its first cell alone, and its result is unknown.
	arrays := e.legacyArrays()
	moved := map[cellKey]grid.Range{}
	// Each formula goes back as it was: a dynamic array as one, any other
	// as a plain formula, however its text reads.
	dynamic := map[cellKey]bool{}
	// What the lines do to each formula takes longest, and none waits for
	// another's.
	change := lineImpact{target: target, hit: hit, move: move}
	if whole && len(all) > 0 {
		change.beyond(e.used(target))
	}
	texts, reach := make([]string, len(all)), make([]bool, len(all))
	sideBySide(len(all), func(from, to int) {
		for i := from; i < to; i++ {
			if i&255 == 0 {
				work.Poll()
			}
			f := all[i]
			moved := rewrite(f.text, f.sheet)
			texts[i] = moved
			if ins != nil {
				texts[i] = ins.grown(moved, f.sheet, target)
			}
			_, dynamic := spills[f.sheet][[2]int{f.row, f.col}]
			_, legacy := arrays[keyOf(f.sheet, f.row, f.col)]
			reach[i] = texts[i] != moved || change.reaches(rs, f, dynamic || legacy, texts[i] == f.text)
		}
	})
	for i, f := range all {
		if i&255 == 0 {
			work.Poll()
		}
		wasDynamic := e.wasDynamic(f.sheet, grid.CellName(f.row, f.col))
		if err := e.f.SetCellFormula(f.sheet, grid.CellName(f.row, f.col), ""); err != nil {
			return err
		}
		m := formulaAt{sheet: f.sheet, row: f.row, col: f.col, text: texts[i], pending: f.pending, stored: f.stored, staleRes: f.staleRes, unprefixed: f.unprefixed,
			written: f.written, prior: f.prior, priorKnown: f.priorKnown, priorBlank: f.priorBlank}
		rg, isArray := arrays[keyOf(f.sheet, f.row, f.col)]
		if strings.EqualFold(f.sheet, target) {
			var ok bool
			if m.row, m.col, ok = move(f.row, f.col); !ok {
				continue
			}
			if isArray {
				r2, c2, ok := move(rg.R2, rg.C2)
				now := grid.Range{R1: m.row, C1: m.col, R2: r2, C2: c2}
				if !ok || now.Rows() != rg.Rows() || now.Cols() != rg.Cols() {
					e.warnings = append(e.warnings, fmt.Sprintf("the array formula %s (entered with Ctrl+Shift+Enter) lost part of its range to this edit; it keeps its first cell, and its result is not stored",
						grid.FormatRef(f.sheet, rg)))
					e.brokenArrays = append(e.brokenArrays, keyOf(m.sheet, m.row, m.col))
					recompute[keyOf(m.sheet, m.row, m.col)] = true
					now = grid.Range{R1: m.row, C1: m.col, R2: m.row, C2: m.col}
				}
				rg = now
			}
		}
		if isArray {
			moved[keyOf(m.sheet, m.row, m.col)] = rg
		} else if wasDynamic {
			dynamic[keyOf(m.sheet, m.row, m.col)] = true
		}
		keep = append(keep, m)
		// Lines that come or go below or right of a blocked array may take
		// away what blocks it.
		freed := wasDynamic && strings.EqualFold(f.sheet, target) && e.isBlocked(f) && hit(grid.Range{R1: f.row, C1: f.col, R2: grid.MaxRows, C2: grid.MaxCols})
		if freed || e.recompute[keyOf(f.sheet, f.row, f.col)] || reach[i] {
			recompute[keyOf(m.sheet, m.row, m.col)] = true
		}
	}
	// Cells written earlier in the session move with their rows too.
	var changed, fresh Marks
	for k, sheet := range e.changed.all() {
		was := e.wasEmpty.has(k)
		if k.sheet == strings.ToLower(target) {
			r, c, ok := move(k.row, k.col)
			if !ok {
				continue
			}
			k.row, k.col = r, c
		}
		changed.add(k, sheet)
		if was {
			fresh.add(k, sheet)
		}
	}
	e.moveArrays(func(k cellKey) (cellKey, bool) {
		if k.sheet != strings.ToLower(target) {
			return k, true
		}
		r, c, ok := move(k.row, k.col)
		k.row, k.col = r, c
		return k, ok
	})
	e.patches.moveCells(target, move)
	// Names: excelize shifts them, but cannot parse LET names either; and
	// it would point names into deleted lines at their neighbours, or at
	// row 0, which it then refuses (a filter's name, when the rows deleted
	// begin at its header). So all names are taken off and put back
	// moved. A filter goes with its header row (excelize drops it), and so
	// does its name; serialize hides the name again (see hideRecords).
	var names []excelize.DefinedName
	putName := keepNames(e.f.beside())
	for _, n := range e.f.GetDefinedName() {
		names = append(names, n)
		if err := e.f.beside().DeleteDefinedName(&excelize.DefinedName{Name: n.Name, Scope: n.Scope}); err != nil {
			return err
		}
	}
	// Validations and conditional formats move as Excel moves them, not
	// as excelize does (see linefix.go): every sheet's, whose formulas can
	// read the target.
	held := map[string]heldValidations{}
	for _, name := range e.f.GetSheetList() {
		h, err := e.holdValidations(name)
		if err != nil {
			if e.wb.Sheet(name) == nil {
				continue // a chart sheet
			}
			return err
		}
		if len(h) > 0 {
			held[name] = h
		}
	}
	step := followStep{refs: func(f string) string { return grown(f, "") }, cells: func(f string) string { return rewrite(f, "") }, lines: whole}
	if err := e.unseen(target, step, op); err != nil {
		return err
	}
	e.follow(step)
	e.dropMerges()
	edits := func(home string) []lineEdit {
		if !strings.EqualFold(home, target) {
			le := stay(func(f string) string { return rewrite(f, home) })
			if ins != nil {
				le.grow = func(f string) string { return ins.grown(f, home, target) }
			}
			return []lineEdit{le}
		}
		if len(cuts) > 0 {
			steps := make([]lineEdit, 0, len(cuts))
			for _, cut := range cuts {
				work.Poll()
				steps = append(steps, deleteRule(target, cut.From, cut.To))
			}
			return steps
		}
		le := lineEdit{
			place: func(r grid.Range) (grid.Range, bool) {
				text := rewrite(r.String(), target)
				if strings.Contains(text, "#REF!") {
					return grid.Range{}, false
				}
				m, err := grid.ParseRange(strings.ReplaceAll(text, "$", ""))
				return m, err == nil
			},
			first: func(r grid.Range) (int, int) {
				for row, col := r.R1, r.C1; row <= r.R2 && col <= r.C2; {
					if _, _, ok := move(row, col); ok {
						return row, col
					}
					if cols {
						col++
					} else {
						row++
					}
				}
				return r.R1, r.C1
			},
			rewrite: func(f string) string { return rewrite(f, target) },
		}
		if ins != nil {
			le.grow = func(f string) string { return ins.grown(f, target, target) }
			le = ins.into(le)
		}
		return []lineEdit{le}
	}
	for name, h := range held {
		// Their formulas name sheets as excelize holds them, renamed when
		// saving (see namesNow).
		for _, dv := range h {
			for _, f := range []*string{&dv.Formula1, &dv.Formula2} {
				if *f != "" {
					*f = escapeXML(e.namesNow(unescapeXML(*f)))
				}
			}
		}
		if err := h.putBack(e, name, edits(name)...); err != nil {
			return err
		}
	}
	recorded := map[string]Record{}                                // of the conditional formats, where they are now
	recs, _ := recordsOf(names, func(string) bool { return true }) // the names are off the workbook as its cells move
	for home, sec := range e.patches.conds {
		here := slices.DeleteFunc(slices.Clone(recs), func(rec Record) bool {
			return rec.Kind != "cond" || !strings.EqualFold(rec.Sheet, home)
		})
		var moved map[string]Record
		for _, le := range edits(home) {
			work.Poll()
			moved = le.moveConds(sec, here)
			here = slices.DeleteFunc(here, func(r Record) bool {
				_, ok := moved[r.name]
				return !ok
			})
			for i, r := range here {
				here[i] = moved[r.name]
			}
		}
		maps.Copy(recorded, moved)
		sec.dropGone()
	}
	e.x14Rule(func(home string) func([]byte) []byte {
		return func(el []byte) []byte {
			for _, le := range edits(home) {
				work.Poll()
				if el = le.moveRule(el); el == nil {
					break
				}
			}
			return el
		}
	})
	if err := e.moveNotes(target, move); err != nil {
		return err
	}
	// Chart ranges are always sheet-qualified.
	e.patches.rangeRewrites = append(e.patches.rangeRewrites, func(f string) string { return grown(f, "") })
	for _, n := range names {
		if strings.HasPrefix(n.Name, "_xlnm.") {
			if n.Name == "_xlnm._FilterDatabase" && headerGone(n.RefersTo, target, hit, cols) {
				continue
			}
			if moved := rewrite(n.RefersTo, ""); !strings.Contains(moved, "#REF!") {
				n.RefersTo = moved
				if err := putName(&n); err != nil {
					return err
				}
			}
			continue
		}
		was := n.RefersTo
		if recs, _ := recordsOf([]excelize.DefinedName{n}, func(string) bool { return true }); len(recs) == 1 {
			switch rec := recs[0]; {
			case ins != nil && strings.EqualFold(rec.Sheet, target) && rec.Kind == "style":
				var there bool
				if _, rec.Areas, there = parseAreas(ins.record(was, rewrite(was, ""))); there { // else it went past the sheet's end
					if err := e.putRecord(rec); err != nil {
						return err
					}
					continue
				}
			case rec.Kind == "cond":
				now, ok := recorded[rec.name]
				if !ok {
					now = rec
					for _, le := range edits(rec.Sheet) {
						work.Poll()
						if now, ok = le.moveCond(now); !ok {
							break
						}
					}
				}
				if ok {
					if err := e.putRecord(now); err != nil {
						return err
					}
					continue
				}
			case rec.Kind == "view" && !viewMoves(rec.Args):
				// A freeze moves with the pane (see movePanes); gridlines
				// and the like are not cells.
				if err := putName(&n); err != nil {
					return err
				}
				continue
			}
		}
		n.RefersTo = rewrite(n.RefersTo, "")
		if recs, _ := recordsOf([]excelize.DefinedName{n}, func(string) bool { return true }); len(recs) == 1 && recs[0].tooLong() != "" {
			if err := e.putRecord(recs[0]); err != nil { // which says so
				return err
			}
			continue
		}
		if err := putName(&n); err != nil {
			return err
		}
	}
	for i, m := range keep {
		if i&255 == 0 {
			work.Poll()
		}
		cell := grid.CellName(m.row, m.col)
		if rg, ok := moved[keyOf(m.sheet, m.row, m.col)]; ok {
			if err := e.f.SetCellFormula(m.sheet, cell, formula.ToFile(m.text), arrayOver(rg.String())...); err != nil {
				return err
			}
			continue
		}
		if err := e.putBack(m.sheet, cell, m.text, dynamic[keyOf(m.sheet, m.row, m.col)]); err != nil {
			return err
		}
	}
	e.legacy = moved
	e.lines, e.recompute, e.changed, e.wasEmpty = keep, recompute, changed, fresh
	e.remapNotes(func(k cellKey) (cellKey, bool) {
		if k.sheet != strings.ToLower(target) {
			return k, true
		}
		r, c, ok := move(k.row, k.col)
		k.row, k.col = r, c
		return k, ok
	})
	e.moveLooks(target, cols, move)
	e.structural = true
	if s := e.wb.Sheet(target); s == nil || len(s.HiddenRows) > 0 {
		e.rowsShown(target)
	} else {
		e.edits++
	}
	e.forgetPositions()
	return e.moveSpills(spills, target, cols, hit, move)
}

// moveSpills keeps the ranges dynamic arrays fill through an edit of lines
// on target (forgetPositions drops the positions read at open), as Excel
// keeps them: an array the edit moves fills the same cells where they now
// stand; one whose range it cuts through or widens is computed again, and
// spills its result again over the cells it now needs (a row deleted inside
// =A1:A4 leaves the result of =A1:A3, not the old values); one whose formula
// goes with its line leaves no result behind. Every formula was put back
// over its own cell alone, so the ranges are stored again.
func (e *Editor) moveSpills(before map[string]map[[2]int]grid.Range, target string, cols bool, hit func(grid.Range) bool, move func(r, c int) (int, int, bool)) error {
	for sheet, spills := range before {
		lay := e.layouts[sheet]
		mine := strings.EqualFold(sheet, target)
		for a, rg := range spills {
			now := rg
			if mine {
				r, c, ok := move(a[0], a[1])
				if !ok {
					if err := e.dropResult(sheet, a, rg, move); err != nil {
						return err
					}
					continue
				}
				// The last line of its range still there.
				r2, c2 := r, c
				if cols {
					for col := rg.C2; col > rg.C1; col-- {
						if _, cc, ok := move(rg.R1, col); ok {
							c2 = cc
							break
						}
					}
					r2 = r + rg.Rows() - 1
				} else {
					for row := rg.R2; row > rg.R1; row-- {
						if rr, _, ok := move(row, rg.C1); ok {
							r2 = rr
							break
						}
					}
					c2 = c + rg.Cols() - 1
				}
				now = grid.Range{R1: r, C1: c, R2: r2, C2: c2}
				if hit(rg) || now.Rows() != rg.Rows() || now.Cols() != rg.Cols() {
					e.mustRecompute(sheet, r, c)
				}
			}
			lay.setSpill([2]int{now.R1, now.C1}, now)
			if now.Rows()*now.Cols() == 1 {
				continue
			}
			cell := grid.CellName(now.R1, now.C1)
			f, err := e.f.GetCellFormula(sheet, cell)
			if err != nil {
				return err
			}
			if f == "" {
				continue
			}
			if err := e.f.SetCellFormula(sheet, cell, f, arrayOver(now.String())...); err != nil {
				return err
			}
		}
	}
	return nil
}

// dropResult empties what is left of the result of a dynamic array whose
// formula an edit of lines deleted, as Excel's goes with it; cells written
// in this session are kept.
func (e *Editor) dropResult(sheet string, anchor [2]int, rg grid.Range, move func(r, c int) (int, int, bool)) error {
	for row := rg.R1; row <= rg.R2; row++ {
		for col := rg.C1; col <= rg.C2; col++ {
			if row == anchor[0] && col == anchor[1] {
				continue
			}
			r, c, ok := move(row, col)
			if !ok {
				continue
			}
			if e.changed.has(keyOf(sheet, r, c)) {
				continue
			}
			cell := grid.CellName(r, c)
			if f, err := e.f.GetCellFormula(sheet, cell); err != nil || f != "" {
				continue
			}
			if err := e.f.SetCellDefault(sheet, cell, ""); err != nil {
				return err
			}
			delete(e.patches.errorCells[sheet], cell)
			e.touch(sheet, r, c)
		}
	}
	return nil
}

// sheetEdit notes a sheet renamed (to is the new name), deleted (to is
// ""), or copied (copy is set), keeping what the session tracks for
// recomputing results in step: the formulas where they stand, and the
// cells written.
func (e *Editor) sheetEdit(from, to string, copy bool, rewrite func(string) string) {
	e.sheetsChanged, e.appendedSheet = true, false
	e.edits++
	e.dropMerges()
	if e.lines != nil {
		lines := []formulaAt{}
		for _, l := range e.lines {
			mine := strings.EqualFold(l.sheet, from)
			if copy && mine {
				c := l
				c.sheet = to
				lines = append(lines, c)
			}
			if mine && !copy {
				if to == "" {
					continue
				}
				l.sheet = to
			}
			if rewrite != nil {
				l.text = rewrite(l.text)
			}
			lines = append(lines, l)
		}
		e.lines = lines
	}
	if e.legacy != nil {
		arrays := map[cellKey]grid.Range{}
		for k, rg := range e.legacy {
			if k.sheet == strings.ToLower(from) {
				if copy {
					arrays[cellKey{strings.ToLower(to), k.row, k.col}] = rg
				} else if to == "" {
					continue
				} else {
					k.sheet = strings.ToLower(to)
				}
			}
			arrays[k] = rg
		}
		e.legacy = arrays
	}
	if copy {
		return
	}
	// Conditional formats, which excelize does not hold, follow now.
	if to == "" {
		delete(e.patches.conds, from)
		delete(e.patches.x14Rules, from)
	}
	if rewrite != nil {
		for _, sec := range e.patches.conds {
			sec.formulas(rewrite)
		}
		e.x14Rule(func(string) func([]byte) []byte {
			return func(el []byte) []byte { return ruleFormulas(el, rewrite) }
		})
	}
	move := func(k cellKey) (cellKey, bool) {
		if k.sheet != strings.ToLower(from) {
			return k, true
		}
		k.sheet = strings.ToLower(to)
		return k, to != ""
	}
	var changed, wasEmpty Marks
	for k, sheet := range e.changed.all() {
		if k2, ok := move(k); ok {
			if k2 != k {
				sheet = to
			}
			changed.add(k2, sheet)
			if e.wasEmpty.has(k) {
				wasEmpty.add(k2, sheet)
			}
		}
	}
	e.wasEmpty = wasEmpty
	e.moveArrays(move)
	e.remapNotes(move)
	recompute := map[cellKey]bool{}
	for k := range e.recompute {
		if k2, ok := move(k); ok {
			recompute[k2] = true
		}
	}
	e.changed, e.recompute = changed, recompute
}

// parted tells whether n lines put in before line at change what lines from..to are: they come
// among them, or push some past the last a sheet has.
func parted(from, to, at, n, last int) bool {
	return at <= to && (from < at || to+n > last)
}

// lineImpact distinguishes a range cut by the edit (hit) from one that
// moves intact, and a position that changes from one on the same sheet.
type lineImpact struct {
	target string
	hit    func(grid.Range) bool
	move   func(int, int) (int, int, bool)
	past   bool
}

func (l lineImpact) moves(row, col int) bool {
	if l.move == nil { // the sheet itself goes
		return true
	}
	r, c, ok := l.move(row, col)
	return !ok || r != row || c != col
}

// beyond is for whole lines only. If the last used row and column stay
// put, the edit moved only blanks.
func (l *lineImpact) beyond(used grid.Range) {
	l.past = !l.moves(used.R2, used.C2)
}

// reaches tells whether moving lines can change a formula's result.
// Volatile formulas are recomputed anyway.
func (l lineImpact) reaches(rs *resolver, f *formulaAt, array, sameText bool) bool {
	d := formula.DepsOf(f.text)
	refs, ok := rs.ranges(f.sheet, f.row, f.col, d, 0)
	if !ok && rs.linked(f.text, f.sheet) {
		d, refs, ok = rs.linkedReads(&formulaAt{sheet: f.sheet, row: f.row, col: f.col, text: f.text})
	}
	if !ok {
		return true
	}
	// An empty row below the data cuts A:A, yet neither the values
	// nor the size of A:A change. An explicit A1:A99 that grows, or a
	// reference hidden behind a name, needs the usual test.
	if l.past && sameText && len(d.Names)+len(d.Tables) == 0 && !d.Multi {
		return false
	}
	moved := strings.EqualFold(f.sheet, l.target) && l.moves(f.row, f.col)
	for _, r := range refs {
		if strings.EqualFold(r.Sheet, l.target) {
			if l.hit(r.Range) {
				return true
			}
			moved = moved || l.moves(r.Range.R1, r.Range.C1)
		}
	}
	if !moved {
		return false
	}
	if d.Position {
		return true
	}
	// A formula stored as an array takes a range whole, unless it
	// explicitly asks for an intersection (@, stored as SINGLE).
	if array && len(d.Names) == 0 && !strings.Contains(f.text, "@") && !strings.Contains(strings.ToUpper(f.text), "SINGLE") {
		return false
	}
	return intersects(f.text, d, refs)
}

// intersects tells whether a formula reads one cell of a range, the one in
// its own row or column (=B2:B9*10 as Excel stores it for older versions, or
// through a name): moving either against the other changes which.
func intersects(text string, d formula.Deps, refs []formula.Ref) bool {
	for _, r := range refs {
		if r.Range.Rows() > 1 || r.Range.Cols() > 1 {
			if len(d.Names) > 0 {
				return true // where the name stands is not told
			}
			text = formula.TableShapes(formula.ToFile(text))
			dynamic, ok := engine.StoredDynamic(text, nil)
			return dynamic || !ok || strings.Contains(strings.ToUpper(text), "SINGLE(")
		}
	}
	return false
}

// forgetPositions drops cell positions recorded at open, which have moved;
// later edits in the same session work from what excelize holds.
func (e *Editor) forgetPositions() {
	for _, l := range e.layouts {
		l.spills, l.wide = map[[2]int]grid.Range{}, nil
	}
	e.unshare = map[string]bool{}
	for _, s := range e.wb.Sheets {
		e.ownShared(s)
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			if c.Shared {
				c.Shared = false
			}
		})
	}
}

// ownShared has the editor alone hold the rows with a filled-down formula of a sheet as
// opened, which may be changed then: a held workbook's are its version's, and other
// versions have them too.
func (e *Editor) ownShared(s *grid.Sheet) {
	if e.thin == nil {
		return
	}
	last := 0
	s.Each(s.Used(), func(row, _ int, c *grid.Cell) {
		if c.Shared && row != last {
			s.OwnRow(row)
			last = row
		}
	})
}

// asRewritten changes the formulas of a sheet as opened.
func (e *Editor) asRewritten(s *grid.Sheet, fn func(f string, row, col int) string) {
	last := 0
	s.Each(s.Used(), func(row, col int, c *grid.Cell) {
		if c.Formula == "" {
			return
		}
		f := fn(c.Formula, row, col)
		if f == c.Formula {
			return
		}
		if e.thin != nil && row != last { // the version's (see ownShared)
			s.OwnRow(row)
			last = row
		}
		s.At(row, col).Formula = f
	})
}

func (e *Editor) shiftExtent(sheet string, fn func(grid.Range) grid.Range) {
	ext, ok := e.extent[sheet]
	if !ok {
		ext = grid.Range{R1: 1, C1: 1}
		if s := e.wb.Sheet(sheet); s != nil {
			ext = s.Used()
		}
	}
	if !ext.Empty() {
		ext = fn(ext)
	}
	e.extent[sheet] = ext
}

// AddSheet adds an empty sheet, placed before or after another one when
// given.
func (e *Editor) AddSheet(name, before, after string) error {
	if e.wb.HasSheet(name) {
		return fmt.Errorf("sheet %q already exists", name)
	}
	if _, _, err := e.EnsureSheet(name); err != nil {
		return err
	}
	return e.place(name, before, after)
}

// place moves a sheet before or after another; with neither it stays.
func (e *Editor) place(name, before, after string) error {
	switch {
	case before != "":
		target, err := e.sheetName(before)
		if err != nil {
			return err
		}
		return e.moveBefore(name, target)
	case after != "":
		target, err := e.sheetName(after)
		if err != nil {
			return err
		}
		list := e.f.GetSheetList()
		i := indexOf(list, target)
		if i == len(list)-1 {
			// MoveSheet places before its target: ours goes before the
			// last sheet, and that one before ours.
			if list[i] == name {
				return nil
			}
			if err := e.moveBefore(name, list[i]); err != nil {
				return err
			}
			return e.moveBefore(list[i], name)
		}
		next := list[i+1]
		if next == name {
			return nil
		}
		return e.moveBefore(name, next)
	}
	return nil
}

func (e *Editor) moveBefore(name, target string) error {
	e.makeViews()
	e.sheetsChanged, e.appendedSheet = true, false // what Jan:Mar!B2 reads, by which sheets stand between
	e.edits++
	return moveSheet(e.f.beside(), name, target)
}

// makeViews gives every sheet the <sheetViews> some programs leave out:
// excelize panics without them where it copies or moves a sheet, and makes
// them when asked for one.
func (e *Editor) makeViews() {
	for _, name := range e.f.GetSheetList() {
		e.f.beside().GetSheetView(name, 0) // a chart's sheet has none to make
	}
}

// MoveSheet changes a sheet's position: before or after another sheet, or
// to the first or last place.
func (e *Editor) MoveSheet(name, before, after string, first, last bool) error {
	name, err := e.sheetName(name)
	if err != nil {
		return err
	}
	list := e.f.GetSheetList()
	if first && list[0] == name || last && list[len(list)-1] == name {
		return nil
	}
	if err := e.checkSpanEnd(name, "move", nil); err != nil {
		return err
	}
	switch {
	case first:
		return e.moveBefore(name, list[0])
	case last:
		return e.place(name, "", list[len(list)-1])
	}
	return e.place(name, before, after)
}

func indexOf(list []string, s string) int {
	for i, v := range list {
		if v == s {
			return i
		}
	}
	return -1
}

func (e *Editor) sheetName(name string) (string, error) {
	if n, hasPart := e.tabName(name); n != "" {
		if !hasPart {
			return "", fmt.Errorf("sheet %q has no worksheet part to edit", n)
		}
		return n, nil
	}
	return "", fmt.Errorf("sheet %q not found (sheets: %s)", name, strings.Join(e.f.GetSheetList(), ", "))
}

// RenameSheet renames a sheet and every reference to it: formulas on all
// sheets, names, conditional formats, validations, charts and pivot
// sources. excelize itself only updates names.
func (e *Editor) RenameSheet(from, to string) error {
	from, err := e.sheetName(from)
	if err != nil {
		return err
	}
	if existing, _ := e.tabName(to); existing != "" && existing != from {
		return fmt.Errorf("sheet %q already exists", existing)
	}
	var waited []cellKey
	if e.wb.Sheet(to) == nil {
		waited = e.waiting(to)
		for i, k := range waited {
			if k.sheet == strings.ToLower(from) {
				waited[i].sheet = strings.ToLower(to)
			}
		}
	}
	e.finishNotes()
	// Excelize splits a defined name at every colon and exclamation mark,
	// even inside quotes. Keep such formulas together for our own rewrite.
	names := e.f.beside().WorkBook.DefinedNames
	ranges := map[int]string{}
	if names != nil {
		for i, n := range names.DefinedName {
			if strings.Contains(n.Data, ":") && strings.Contains(n.Data, "!") {
				ranges[i] = n.Data
			}
		}
	}
	if err := e.f.SetSheetName(from, to); err != nil {
		return fmt.Errorf("sheet name %q: %w", to, err)
	}
	for i, f := range ranges {
		names.DefinedName[i].Data = formula.RenameSheet(f, from, to)
	}
	e.patches.rename(from, to)
	if v, ok := e.hasDrawings[from]; ok {
		delete(e.hasDrawings, from)
		e.hasDrawings[to] = v
	}
	if err := e.rewriteCondRecords(func(f string, _ Record) string { return formula.RenameSheet(f, from, to) }); err != nil {
		return err
	}
	e.patches.sheetEdits = append(e.patches.sheetEdits, sheetEdit{from: from, to: to})
	renamed := func(f string) string { return formula.RenameSheet(f, from, to) }
	e.patches.rangeRewrites = append(e.patches.rangeRewrites, renamed)
	e.follow(followStep{refs: renamed, cells: renamed, renamed: true})
	e.renameState(from, to)
	e.rewriteSnapshot(func(f string) string { return formula.RenameSheet(f, from, to) })
	e.sheetEdit(from, to, false, func(f string) string { return formula.RenameSheet(f, from, to) })
	e.recordOp(LineOp{Sheet: from, Rename: to})
	e.arrived(waited)
	for _, rec := range e.Records() { // a longer name makes the ranges longer
		if rec.tooLong() != "" {
			if err := e.putRecord(rec); err != nil {
				return err
			}
		}
	}
	return nil
}

// rewriteSnapshot applies a change of sheet references to the formulas
// recorded at open, so later edits in the session see current names.
func (e *Editor) rewriteSnapshot(fn func(string) string) {
	for _, s := range e.wb.Sheets {
		e.asRewritten(s, func(f string, _, _ int) string { return fn(f) })
	}
	for i, n := range e.wb.Names {
		e.wb.Names[i].Ref = fn(n.Ref)
	}
}

func (e *Editor) renameState(from, to string) {
	if s := e.wb.Sheet(from); s != nil {
		s.Name = to
	} else if i := slices.Index(e.wb.ChartSheets, from); i >= 0 {
		e.wb.ChartSheets = slices.Clone(e.wb.ChartSheets)
		e.wb.ChartSheets[i] = to
	}
	if l, ok := e.layouts[from]; ok {
		e.layouts[to] = l
		delete(e.layouts, from)
	}
	if x, ok := e.extent[from]; ok {
		e.extent[to] = x
		delete(e.extent, from)
	}
}

// References lists the formula cells on other sheets that refer to sheet.
func (e *Editor) References(sheet string) []string {
	// Formulas reach a sheet by its name, or by the names of its Excel
	// tables (Sales[Units]).
	var tables []*regexp.Regexp
	if s := e.wb.Sheet(sheet); s != nil {
		for _, t := range s.Tables {
			tables = append(tables, regexp.MustCompile(`(?i)(^|[^`+formula.NameChars+`])`+regexp.QuoteMeta(t.Name)+`($|[^(`+formula.NameChars+`])`))
		}
	}
	refers := func(f string) bool {
		if formula.RefersToSheet(f, sheet) {
			return true
		}
		for _, re := range tables {
			if re.MatchString(f) {
				return true
			}
		}
		return false
	}
	var refs []string
	for _, s := range e.wb.Sheets {
		if strings.EqualFold(s.Name, sheet) {
			continue
		}
		s.Each(s.Used(), func(r, c int, cell *grid.Cell) {
			if cell.Formula != "" && refers(cell.Formula) {
				refs = append(refs, grid.FormatRef(s.Name, grid.Range{R1: r, C1: c, R2: r, C2: c}))
			}
		})
	}
	for _, n := range e.wb.Names {
		if refers(n.Ref) {
			refs = append(refs, "name "+n.Name)
		}
	}
	return refs
}

// CheckSpanEnd tells whether a cell or defined name has this sheet at the end
// of a 3-D reference. In particular, do not suggest --force for these.
func CheckSpanEnd(wb *grid.Workbook, name, action string) error {
	for _, n := range wb.Names {
		if formula.EndsSpan(n.Ref, name) {
			return spanEndError(name, action)
		}
	}
	for _, s := range wb.Sheets {
		for _, at := range s.Formulas(lots) {
			if formula.EndsSpan(s.At(at[0], at[1]).Formula, name) {
				return spanEndError(name, action)
			}
		}
	}
	return nil
}

func spanEndError(name, action string) error {
	return fmt.Errorf("cannot %s %q: it is an end of a 3-D reference across sheets; change the reference first or make this edit in Excel", action, name)
}

// Moving an end past its partner or deleting it can change which sheets
// are the ends. Dropping just its name (even with --force) would leave an
// invalid formula. Moving a sheet between the ends is fine.
func (e *Editor) checkSpanEnd(name, action string, now map[cellKey]*formulaAt) error {
	if now == nil && (e.lines != nil || e.changed.Len() != 0) {
		var err error
		if now, err = e.formulasNow(); err != nil {
			return err
		}
	}
	if now == nil && (e.reads == nil || e.reads.spans || !e.sameCells()) {
		if err := CheckSpanEnd(e.wb, name, action); err != nil {
			return err
		}
	}
	// Some formulas, including a chart's and ones typed earlier in a
	// script, see the session's sheet renames only when saved.
	ends := func(f string) bool {
		if !strings.Contains(f, ":") || !strings.Contains(f, "!") {
			return false
		}
		for _, edit := range e.patches.sheetEdits {
			if edit.to != "" {
				f = edit.in(f)
			}
		}
		return formula.EndsSpan(f, name)
	}
	for _, f := range now {
		if ends(f.text) {
			return spanEndError(name, action)
		}
	}
	for _, n := range e.namesList() {
		if formula.EndsSpan(n.text, name) {
			return spanEndError(name, action)
		}
	}
	// Rules, tables (including those with no data rows) and charts
	// can hold formulas not found in any cell.
	found := false
	check := func(f string) string {
		found = found || ends(f)
		return f
	}
	for _, sec := range e.patches.conds {
		for _, blocks := range [][][]byte{sec.blocks, sec.ext} {
			for _, el := range blocks {
				ruleFormulas(el, check)
			}
		}
	}
	for _, s := range e.wb.Sheets {
		dvs, err := e.f.beside().GetDataValidations(s.Name)
		if err != nil {
			return err
		}
		for _, dv := range dvs {
			check(unescapeXML(dv.Formula1))
			check(unescapeXML(dv.Formula2))
		}
	}
	for _, t := range e.patches.tables {
		for _, m := range tableFormula.FindAllSubmatch(t.xml, -1) {
			check(unescapeXML(string(m[2])))
		}
	}
	e.f.beside().Pkg.Range(func(k, v any) bool {
		if part := k.(string); strings.HasPrefix(part, "xl/charts/") {
			b, _ := v.([]byte)
			for _, m := range chartFormula.FindAllSubmatch(b, -1) {
				check(unescapeXML(string(m[2])))
			}
		}
		return !found
	})
	if found {
		return spanEndError(name, action)
	}
	return nil
}

// DeleteSheet deletes a sheet. References to it from elsewhere become
// #REF!, as in Excel; callers check References first.
func (e *Editor) DeleteSheet(name string) error {
	name, err := e.sheetName(name)
	if err != nil {
		return err
	}
	if e.wb.ChartSheet(name) {
		return e.wb.NoWorksheet(name)
	}
	if len(e.f.GetSheetList()) == 1 {
		return fmt.Errorf("cannot delete %q: a workbook needs at least one sheet", name)
	}
	at := slices.Index(e.f.GetSheetList(), name)
	next := e.anotherVisible(at)
	if next < 0 {
		return fmt.Errorf("cannot delete %q: a workbook needs a visible sheet; show another first", name)
	}
	// Formulas reading the sheet become #REF!: new results to store.
	rs := e.resolver()
	now, err := e.formulasNow()
	if err != nil {
		return err
	}
	if err := e.checkSpanEnd(name, "delete", now); err != nil {
		return err
	}
	goneSheet := lineImpact{target: name, hit: func(grid.Range) bool { return true }}
	for _, f := range now {
		if !strings.EqualFold(f.sheet, name) && goneSheet.reaches(rs, f, false, false) {
			e.mustRecompute(f.sheet, f.row, f.col)
		}
	}
	for _, rec := range e.Records() {
		if strings.EqualFold(rec.Sheet, name) {
			if err := dropRecords(e.f.beside(), rec.name); err != nil {
				return err
			}
		}
	}
	gone := sheetEdit{from: name}
	for _, t := range e.tablesOn(name) {
		gone.tables = append(gone.tables, t.name)
	}
	e.finishNotes()
	if e.f.beside().GetActiveSheetIndex() == at {
		e.f.beside().SetActiveSheet(next)
		e.patches.selectTab = true
	}
	if err := e.f.DeleteSheet(name); err != nil {
		return err
	}
	dropped := gone.in
	// What the other tables fill new rows and total rows with.
	for i, t := range e.patches.tables {
		e.patches.tables[i].xml = tableFormula.ReplaceAllFunc(t.xml, func(m []byte) []byte {
			return rewriteGroup(tableFormula, m, func(f string) string { return formula.DropTables(f, gone.tables) })
		})
	}
	e.sheetEdit(name, "", false, dropped)
	e.patches.sheetEdits = append(e.patches.sheetEdits, gone)
	e.patches.rangeRewrites = append(e.patches.rangeRewrites, dropped)
	delete(e.patches.follow, name)
	e.follow(followStep{refs: dropped, cells: dropped})
	e.rewriteSnapshot(dropped)
	for i, s := range e.wb.Sheets {
		if s.Name == name {
			e.wb.Sheets = append(e.wb.Sheets[:i], e.wb.Sheets[i+1:]...)
			break
		}
	}
	delete(e.extent, name)
	delete(e.layouts, name)
	for _, m := range e.patches.cellMarks() {
		delete(m, name)
	}
	e.recordOp(LineOp{Sheet: name, Gone: true})
	return nil
}

// attachedTo reads what is attached to a sheet about to be copied (its
// relationships, notes, drawings of notes and comment threads) and returns
// what attaches it to the copy, notes parts as copies of its own: excelize
// lets both sheets keep the one part, so an edit of one's notes would be the
// other's too, or be lost. nil when nothing is attached to any sheet.
func (e *Editor) attachedTo(from string) (func(to string) error, error) {
	some := false
	see := func(k, _ any) bool {
		some = some || strings.HasPrefix(k.(string), "xl/worksheets/_rels/")
		return !some
	}
	e.f.beside().Pkg.Range(see)
	e.f.beside().Relationships.Range(see)
	if !some {
		return nil, nil
	}
	// Written out, the package holds the session's notes too.
	e.finishNotes()
	list, err := writeWorkbook(e.f.beside())
	if err != nil {
		return nil, err
	}
	p := pkgOf(list)
	comments := 0
	for _, zp := range list {
		if strings.HasPrefix(zp.name, "xl/comments") {
			comments++
		}
	}
	_, _, sheets, err := p.workbookParts()
	if err != nil {
		return nil, err
	}
	part := sheets[from]
	rels, err := p.read(path.Join(path.Dir(part), "_rels", path.Base(part)+".rels"))
	if err != nil {
		return nil, nil // nothing attached to this one
	}
	sheetXML, err := p.read(part)
	if err != nil {
		return nil, err
	}
	// Pivot definitions (unlike their caches) cannot be shared. The copy
	// keeps the displayed cells, not a link back to the original's pivot.
	if sh := e.wb.Sheet(from); sh != nil && len(sh.Pivots) > 0 {
		root, err := readNode(rels)
		if err != nil {
			return nil, err
		}
		root.keep(func(n *node) bool { return !strings.HasSuffix(n.get("Type"), "/pivotTable") })
		rels = root.part()
	}
	// Numbered as excelize numbers the next sheet's notes (see
	// notes_parts.go).
	rels, parts, copyOf := ownNotes(part, sheetXML, rels, func(string) bool { return false }, func(name string) ([]byte, bool) {
		b, err := p.read(name)
		return b, err == nil
	}, comments+1)
	return func(to string) error {
		for id, name := range e.f.beside().GetSheetMap() {
			if name == to {
				e.f.beside().Pkg.Store(fmt.Sprintf("xl/worksheets/_rels/sheet%d.xml.rels", id), rels)
			}
		}
		for _, zp := range parts {
			e.f.beside().Pkg.Store(zp.name, zp.data)
		}
		for _, name := range slices.Sorted(maps.Keys(copyOf)) {
			for _, o := range e.f.beside().ContentTypes.Overrides {
				if strings.EqualFold(o.PartName, "/"+copyOf[name]) {
					o.PartName = "/" + name
					e.f.beside().ContentTypes.Overrides = append(e.f.beside().ContentTypes.Overrides, o)
					break
				}
			}
		}
		return nil
	}, nil
}

// CopySheet duplicates a sheet's cells and formatting under a new name,
// placed right after the original.
func (e *Editor) CopySheet(from, to string) ([]string, error) {
	from, err := e.sheetName(from)
	if err != nil {
		return nil, err
	}
	if e.wb.ChartSheet(from) {
		return nil, e.wb.NoWorksheet(from)
	}
	for _, t := range e.tablesOn(from) {
		if oddTable.Match(t.xml) {
			return nil, fmt.Errorf("cannot copy %q: its Excel table %s is filled from a query or an XML map, which the copy would lose", from, t)
		}
		if err := e.unslicedTable(t); err != nil {
			return nil, fmt.Errorf("cannot copy %q: %w", from, err)
		}
	}
	if existing, _ := e.tabName(to); existing != "" {
		return nil, fmt.Errorf("sheet %q already exists", to)
	}
	src, _ := e.f.GetSheetIndex(from)
	attached, err := e.attachedTo(from)
	if err != nil {
		return nil, err
	}
	idx, err := e.f.NewSheet(to)
	if err != nil {
		return nil, fmt.Errorf("sheet name %q: %w", to, err)
	}
	e.makeViews()
	if err := e.f.CopySheet(src, idx); err != nil {
		return nil, err
	}
	var notes []string
	// The VBA project is not edited. Its module stays with the original;
	// the copy, like a sheet brought from another workbook, has none.
	props, err := e.f.beside().GetSheetProps(to)
	if err != nil {
		return nil, err
	}
	if props.CodeName != nil && *props.CodeName != "" {
		if err := e.f.beside().SetSheetProps(to, &excelize.SheetPropsOptions{CodeName: new(string)}); err != nil {
			return nil, err
		}
		notes = append(notes, noSheetModule)
	}
	if attached != nil {
		if err := attached(to); err != nil {
			return nil, err
		}
	}
	for _, m := range e.patches.cellMarks() {
		if m[from] != nil {
			m[to] = maps.Clone(m[from])
		}
	}
	if order := e.patches.dvOrder[from]; order != nil {
		e.patches.dvOrder[to] = maps.Clone(order)
	}
	if e.patches.notesChanged[from] {
		e.patches.notesChanged[to] = true
	}
	for _, m := range e.patches.threadMoves {
		if strings.EqualFold(m.sheet, from) {
			m.sheet = to
			e.patches.threadMoves = append(e.patches.threadMoves, m)
		}
	}
	if err := e.place(to, "", from); err != nil {
		return nil, err
	}
	// Its conditional formats, held aside (see linefix.go), go with it.
	if sec := e.patches.conds[from]; sec != nil {
		copied := sec.copy()
		if s := e.wb.Sheet(from); s != nil && len(s.Pivots) > 0 {
			for _, blocks := range [][][]byte{copied.blocks, copied.ext} {
				for i, block := range blocks {
					if pivotRule.Match(block) {
						blocks[i] = setAttrOf(block, "pivot", "0")
					}
				}
			}
		}
		e.patches.conds[to] = copied
	}
	if was, ok := e.patches.sorted[from]; ok {
		e.patches.sorted[to] = was
	}
	if w := e.patches.follow[from]; w != nil {
		// What is copied with the sheet reads the copy, as Excel's does.
		own := follower{home: w.home, steps: slices.Clone(w.steps), copied: true}
		mine := func(f string) string { return formula.RenameSheet(f, from, to) }
		own.add(followStep{refs: mine, cells: mine, renamed: true})
		e.patches.follow[to] = &own
	}
	if fns := e.patches.x14Rules[from]; len(fns) > 0 {
		e.patches.x14Rules[to] = append([]func([]byte) []byte{}, fns...)
	}
	// The copy's styling is kept by fmt as the original's is.
	for _, rec := range e.Records() {
		if strings.EqualFold(rec.Sheet, from) {
			rec.Sheet = to
			if err := e.addRecord(rec); err != nil {
				return nil, err
			}
		}
	}
	if e.hasDrawings[from] {
		left, err := e.copyShapes(from, to)
		if err != nil {
			return nil, err
		}
		if left != "" {
			notes = append(notes, left)
		}
	}
	if s := e.wb.Sheet(from); s != nil {
		cp := s.Clone()
		cp.Name, cp.Tables, cp.Pivots = to, nil, nil
		for _, p := range e.pivotsOn(from) {
			notes = append(notes, fmt.Sprintf("%s was not copied; %s keeps the stored figures as ordinary cells", p, grid.QuoteSheet(to)))
		}
		e.wb.Sheets = append(e.wb.Sheets, cp)
		e.recordSheet(to, from)
		e.arrived(e.waiting(to))
		e.extent[to] = s.Used()
	}
	// What its arrays fill is theirs, as on the original: not in their way.
	if l := e.layouts[from]; l != nil {
		cp := *l
		cp.spills, cp.wide = maps.Clone(l.spills), nil
		cp.drawing = false
		e.layouts[to] = &cp
	}
	e.sheetEdit(from, to, true, nil)
	of, rewrite, err := e.copySheetTables(from, to)
	if err != nil {
		return nil, err
	}
	if named := e.copyNames(from, to, rewrite); len(named) > 0 {
		of = append(of, fmt.Sprintf("names that read %s came along as %s's own, reading the copy, as in Excel: %s", grid.QuoteSheet(from), grid.QuoteSheet(to), firstFew(named)))
	}
	return append(of, notes...), e.copiedValidations(to, rewrite)
}

// SetVisible hides or shows a sheet.
func (e *Editor) SetVisible(name string, visible bool) error {
	defer func() { e.hid = true }()
	name, err := e.sheetName(name)
	if err != nil {
		return err
	}
	if visible {
		return e.f.beside().SetSheetVisible(name, true)
	}
	if v, err := e.f.GetSheetVisible(name); err != nil || !v {
		return err // leave a very hidden sheet that way
	}
	// To hide a sheet excelize asks every tab for its worksheet, which
	// a chart sheet has none of. Visibility belongs to the workbook.
	at := slices.Index(e.f.GetSheetList(), name)
	next := e.anotherVisible(at)
	if next < 0 {
		return fmt.Errorf("cannot hide %q: a workbook needs a visible sheet", name)
	}
	if e.f.beside().GetActiveSheetIndex() == at {
		e.f.beside().SetActiveSheet(next)
		e.patches.selectTab = true
	}
	e.f.beside().WorkBook.Sheets.Sheet[at].State = "hidden"
	e.patches.hidTab = true
	return nil
}

// anotherVisible gives the tab to show in place of the one hidden or
// deleted: the next visible one, or the previous one if none follows.
func (e *Editor) anotherVisible(at int) int {
	tabs := e.f.beside().WorkBook.Sheets.Sheet
	before := -1
	for i, tab := range tabs {
		if tab.State != "" && tab.State != "visible" {
			continue
		}
		if i > at {
			return i
		}
		if i < at {
			before = i
		}
	}
	return before
}

// newRefErrors compares formulas before and after structural edits and
// lists cells that gained a #REF!.
func newRefErrors(before, after *grid.Workbook) []string {
	had := map[string]bool{}
	for _, s := range before.Sheets {
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			if strings.Contains(c.Formula, "#REF!") {
				had[s.Name+"\x00"+c.Formula] = true
			}
		})
	}
	var out []string
	for _, s := range after.Sheets {
		s.Each(s.Used(), func(r, c int, cell *grid.Cell) {
			if strings.Contains(cell.Formula, "#REF!") && !had[s.Name+"\x00"+cell.Formula] {
				out = append(out, grid.FormatRef(s.Name, grid.Range{R1: r, C1: c, R2: r, C2: c}))
			}
		})
	}
	sort.Strings(out)
	return out
}

// SheetList is the current sheet order, hidden sheets marked.
func (e *Editor) SheetList() []string {
	var out []string
	for _, s := range e.f.GetSheetList() {
		if v, _ := e.f.GetSheetVisible(s); !v {
			s += " (hidden)"
		}
		out = append(out, s)
	}
	return out
}

// headerGone tells whether rows deleted take a filter's header row with them,
// and so the filter (see unseen) and its name. (One whose columns are all
// deleted has a name for no cells.) hit tells whether a range on target takes
// in deleted lines; nothing does when lines are inserted.
func headerGone(ref, target string, hit func(grid.Range) bool, cols bool) bool {
	sheet, r, ok := parseAbsRef(ref)
	if !ok || !strings.EqualFold(sheet, target) {
		return false
	}
	return !cols && hit(grid.Range{R1: r.R1, C1: r.C1, R2: r.R1, C2: r.C2})
}

// putBack writes a formula an edit of rows or columns moved: a dynamic
// array as one, any other as a plain formula, as it was.
func (e *Editor) putBack(sheet, cell, text string, dynamic bool) error {
	if dynamic {
		return e.setFormulaAs(sheet, cell, text, true)
	}
	if err := e.f.SetCellDefault(sheet, cell, ""); err != nil {
		return err
	}
	if err := e.f.SetCellFormula(sheet, cell, formula.ToFile(text)); err != nil {
		return err
	}
	if e.wasDynamic(sheet, cell) {
		e.patches.markCell(sheet, cell, false)
	}
	return nil
}
