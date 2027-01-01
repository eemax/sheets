package xlsx

import (
	"maps"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// rereadTables reaches the readers of a table itself, before references are
// expanded to cells. Neither the old nor the new ranges suffice: a heading
// typed beside a table changes COLUMNS(Sales) without writing to its data,
// and resizing can change ROWS(Sales) without writing to any cell at all.
// Both editors compare what was opened with what will be saved, however
// the table changed. The ordinary dependency walk takes it from there.
func (st *calcState) rereadTables(wb *grid.Workbook) {
	if wb == nil || len(st.formulas.list) == 0 {
		return
	}
	before := map[string]tableNow{}
	for _, sh := range wb.Sheets {
		for _, t := range sh.Tables {
			before[t.Name] = tableReadFrom(sh.Name, t)
		}
	}
	changed := map[string]bool{}
	var shared []tableOverlap
	for _, t := range st.rs.tables {
		old, had := before[t.name]
		delete(before, t.name)
		if !had || old.sheet != t.sheet || old.ref != t.ref || old.headers != t.headers || old.totals != t.totals || !slices.Equal(old.columns, t.columns) {
			changed[strings.ToLower(t.name)] = true
			if had && old.sheet == t.sheet && st.rs.renames == nil {
				shared = append(shared, tableOverlap{old.formulaTable(), t.formulaTable(), tableBody(old).Intersect(tableBody(t))})
			}
		}
	}
	for name := range before {
		changed[strings.ToLower(name)] = true // gone, or the old name of a renamed table
	}
	if len(changed) == 0 {
		return
	}

	named := tableReaders(changed, wb.Names)
	must := maps.Clone(st.recompute)
	if must == nil {
		must = map[cellKey]bool{}
	}
	var old *resolver
	// A calculated column usually repeats the very same text. Prove
	// once that it reads the same cells throughout the shared rows.
	type column struct {
		sheet, text string
		rows        grid.Range
	}
	kept := map[int]column{}
	for i, f := range st.formulas.list {
		if i&255 == 0 {
			work.Poll()
		}
		if c := kept[f.col]; c.sheet == f.sheet && c.text == f.text && c.rows.Contains(f.row, f.col) {
			continue
		}
		d := formula.DepsOf(f.text)
		// INDIRECT has no fixed target, even on a rename with no writes.
		byName := slices.ContainsFunc(d.Names, named) || d.Volatile && hasFn(f.text, "INDIRECT")
		direct := slices.ContainsFunc(d.Tables, named) || slices.Contains(d.Tables, "") && tableHereOn(st.rs.tables, f, named)
		if !byName && !direct {
			continue
		}
		if !byName && !d.Volatile && !d.External {
			if rows, ok := sameTableRows(shared, f); ok {
				kept[f.col] = column{f.sheet, f.text, rows}
				continue
			}
		}
		// A closed workbook's table cannot be recalculated. Keep
		// Excel's result if the local slices it reads still have
		// the same shape. Cell writes and lineImpact independently
		// invalidate it when their contents or positions matter.
		if st.rs.linkedTable(f.text, f.sheet) {
			if old == nil {
				old = wbResolver(wb)
			}
			if sameLinkedSlices(wb, old, st.rs, f) {
				continue
			}
		}
		must[keyOf(f.sheet, f.row, f.col)] = true
	}
	st.recompute = must
}

// tableReaders adds to changed the names that read one of its tables
// or names, however deep. Use the definitions as written, not the
// expanded ones in the resolver.
func tableReaders(changed map[string]bool, names []grid.DefinedName) func(string) bool {
	users := map[string][]string{}
	for _, n := range names {
		d := formula.DepsOf(n.Ref)
		if d.Volatile && hasFn(n.Ref, "INDIRECT") {
			changed[strings.ToLower(n.Name)] = true
		}
		for _, dep := range append(d.Names, d.Tables...) {
			k := strings.ToLower(dep)
			users[k] = append(users[k], strings.ToLower(n.Name))
		}
	}
	queue := slices.Collect(maps.Keys(changed))
	for len(queue) > 0 {
		for _, name := range users[queue[0]] {
			if !changed[name] {
				changed[name] = true
				queue = append(queue, name)
			}
		}
		queue = queue[1:]
	}
	return func(name string) bool { return changed[strings.ToLower(name)] }
}

type tableOverlap struct {
	before, after formula.Table
	rows          grid.Range
}

func tableBody(t tableNow) grid.Range {
	r := t.ref
	r.R1 += t.headers
	r.R2 -= t.totals
	return r
}

// Within both bodies, [@Qty] varies with the row in exactly the same
// way before and after. Other slices (including whole columns) are fixed
// across rows. Compare the expansions with just this table: a reference
// to a second table, or one we cannot resolve, needs the ordinary walk.
func sameTableRows(shared []tableOverlap, f *formulaAt) (grid.Range, bool) {
	if !strings.Contains(f.text, "[@") && !strings.Contains(f.text, "[#") {
		return grid.Range{}, false // neither [@Qty] nor [[#This Row],[Qty]]
	}
	for _, t := range shared {
		if t.after.Sheet != f.sheet || !t.rows.Contains(f.row, f.col) {
			continue
		}
		a, ok := formula.ExpandTables(f.text, f.sheet, f.row, f.col, []formula.Table{t.before}, false)
		if !ok {
			break
		}
		b, ok := formula.ExpandTables(f.text, f.sheet, f.row, f.col, []formula.Table{t.after}, false)
		return t.rows, ok && a == b
	}
	return grid.Range{}, false
}

func tableHereOn(tables []tableNow, f *formulaAt, named func(string) bool) bool {
	for _, t := range tables {
		if strings.EqualFold(t.sheet, f.sheet) && t.ref.Contains(f.row, f.col) {
			return named(t.name)
		}
	}
	return false
}

func sameLinkedSlices(wb *grid.Workbook, old, now *resolver, f *formulaAt) bool {
	sh := wb.Sheet(f.sheet)
	if sh == nil {
		return false
	}
	prev := &formulaAt{sheet: f.sheet, row: f.row, col: f.col, text: sh.Get(f.row, f.col).Formula}
	if prev.text == "" {
		return false
	}
	_, a, ok := old.linkedReads(prev)
	if !ok {
		return false
	}
	d, b, ok := now.linkedReads(f)
	if !ok || len(a) != len(b) || d.Volatile {
		return false
	}
	for i, r := range a {
		s := b[i]
		if r.Sheet != s.Sheet || r.Range.Rows() != s.Range.Rows() || r.Range.Cols() != s.Range.Cols() ||
			(d.Position || r.Range.Cols() > 1) && r.Range != s.Range {
			return false
		}
	}
	return true
}
