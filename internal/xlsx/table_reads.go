package xlsx

import (
	"maps"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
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
	for _, t := range st.rs.tables {
		old, had := before[t.name]
		delete(before, t.name)
		if !had || old.sheet != t.sheet || old.ref != t.ref || old.headers != t.headers || old.totals != t.totals || !slices.Equal(old.columns, t.columns) {
			changed[strings.ToLower(t.name)] = true
		}
	}
	for name := range before {
		changed[strings.ToLower(name)] = true // gone, or the old name of a renamed table
	}
	if len(changed) == 0 {
		return
	}

	// A defined name can stand for a table, or another such name. Use
	// the definitions as written, not the expanded ones in the resolver.
	users := map[string][]string{}
	for _, n := range wb.Names {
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

	// INDIRECT has no fixed target. Include it (also through names) even
	// when this was a rename and there are no ordinary writes to follow.
	named := func(name string) bool { return changed[strings.ToLower(name)] }
	must := maps.Clone(st.recompute)
	if must == nil {
		must = map[cellKey]bool{}
	}
	var old *resolver
	for _, f := range st.formulas.list {
		d := formula.DepsOf(f.text)
		if slices.ContainsFunc(d.Tables, named) || slices.ContainsFunc(d.Names, named) ||
			slices.Contains(d.Tables, "") && tableHereOn(st.rs.tables, f, named) ||
			d.Volatile && hasFn(f.text, "INDIRECT") {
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
	}
	st.recompute = must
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
