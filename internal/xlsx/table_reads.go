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
	for _, f := range st.formulas.list {
		d := formula.DepsOf(f.text)
		if slices.ContainsFunc(d.Tables, named) || slices.ContainsFunc(d.Names, named) ||
			slices.Contains(d.Tables, "") && tableHereOn(st.rs.tables, f, named) ||
			d.Volatile && hasFn(f.text, "INDIRECT") {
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
