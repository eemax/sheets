package cli

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/diff"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// Columns added to an Excel table and removed from it, as check --against
// tells them. Excel moves the cells of the table's rows alone, sideways, and
// what refers to cells wholly within those rows follows; every other
// reference (one longer than the table, a whole column, a name over them)
// stays, and reads other cells for it. No pairing of whole rows and whole
// columns says that, so the edit is made first on the earlier version, and
// the comparison starts from there: what is left differs for another reason.
// The earlier version as it was stays at hand (tableEdits), for what is shown
// of it, and to tell which formulas read other cells for the edit.
//
// A whole sheet column added through a table gives it a column too. Which it
// was is told by the cells above and below the table's rows (and beside it,
// for a table that only took in a column typed next to it), and with nothing
// there, by the references the two rewrite unlike. Where those tell nothing
// either, it is not known, and said so.

// tableEdit is a column added to an Excel table or removed from it.
type tableEdit struct {
	sheet string // as the earlier version names it
	table string // as the table is named there
	name  string // the column's
	add   bool
	// at is the sheet column, and r1 to r2 the table's rows, as the earlier
	// version numbers them, with the edits before this one made.
	at, r1, r2 int
	idx        int    // the column's place in the table: as now when added, as before when removed
	label      string // the column and its cells, for the report
	// whole: it may as well have been the whole sheet column (nothing tells).
	// taken: the table may as well have taken in a column typed next to it, or
	// left one out, with no cell moved.
	whole, taken bool
}

// tableEdits are the edits told, and the earlier version without them.
type tableEdits struct {
	edits []tableEdit
	// orig is the earlier version as it is (report.A has the edits made), and
	// fa its features.
	orig *sideOf
	fa   []xlsx.Feature
	// mask are the new version's sheets without the cells of the columns
	// added, which are no change of a cell each.
	mask map[*grid.Sheet]*grid.Sheet
	tr   *xlsx.Tracer // follows what orig's formulas read
	// differs remembers whether a range that stayed holds other cells
	// (movedUnder), by sheet and range.
	differs map[formula.Ref]bool
	noted   bool
}

// text rewrites a formula of the earlier version (in a cell of sheet home, of
// the table inTable, "" for none) as Excel does for one edit; whole asks for
// the whole sheet column's.
func (e *tableEdit) text(f, home, inTable string, whole bool) string {
	switch {
	case e.add && whole:
		return formula.InsertLines(f, home, e.sheet, true, e.at, 1)
	case e.add:
		return formula.InsertCells(f, home, e.sheet, e.r1, e.r2, e.at, 1)
	}
	f = formula.DropTableColumns(f, e.table, strings.EqualFold(inTable, e.table), map[string]bool{strings.ToLower(e.name): true})
	if whole {
		return formula.DeleteLines(f, home, e.sheet, true, e.at, e.at)
	}
	return formula.DeleteCells(f, home, e.sheet, e.r1, e.r2, e.at, e.at)
}

// place gives where the edit puts a cell of its sheet: column 0 when it took
// it out.
func (e *tableEdit) place(row, col int, whole bool) int {
	switch {
	case !whole && (row < e.r1 || row > e.r2) || col < e.at:
	case e.add:
		col++
	case col == e.at:
		return 0
	default:
		col--
	}
	return col
}

// was gives the column a cell of the edit's sheet was in: 0 for one of the
// column added.
func (e *tableEdit) was(row, col int) int {
	switch {
	case row < e.r1 || row > e.r2 || col < e.at:
	case !e.add:
		col++
	case col == e.at:
		return 0
	default:
		col--
	}
	return col
}

// moveRange gives where the edit puts a range of its sheet that it moves
// whole or stretches: cells reaching out of the table's rows stay.
func (e *tableEdit) moveRange(rg grid.Range, whole bool) grid.Range {
	if !whole && (rg.R1 < e.r1 || rg.R2 > e.r2) {
		return rg
	}
	switch {
	case e.add:
		if rg.C1 >= e.at {
			rg.C1++
		}
		if rg.C2 >= e.at {
			rg.C2++
		}
	default:
		if rg.C1 > e.at {
			rg.C1--
		}
		if rg.C2 >= e.at {
			rg.C2--
		}
	}
	return rg
}

// split parts the ranges of a rule (its Where) that reach out of the table's
// rows into the cells that move and those that stay, as Excel does.
func (e *tableEdit) split(where string) string {
	var out []string
	for _, w := range strings.Fields(where) {
		rg, err := grid.ParseRange(strings.ReplaceAll(w, "$", ""))
		if err != nil || rg.C2 < e.at || rg.R2 < e.r1 || rg.R1 > e.r2 || rg.R1 >= e.r1 && rg.R2 <= e.r2 {
			out = append(out, w)
			continue
		}
		for _, rows := range [][2]int{{rg.R1, e.r1 - 1}, {max(rg.R1, e.r1), min(rg.R2, e.r2)}, {e.r2 + 1, rg.R2}} {
			if rows[0] <= rows[1] {
				out = append(out, grid.Range{R1: rows[0], C1: rg.C1, R2: rows[1], C2: rg.C2}.String())
			}
		}
	}
	return strings.Join(out, " ")
}

// tableOf names the Excel table a cell is in, "" for none.
func tableOf(s *grid.Sheet, row, col int) string {
	for _, t := range s.Tables {
		if t.Range.Contains(row, col) {
			return t.Name
		}
	}
	return ""
}

// made gives a version of a workbook with an edit made on it, as Excel makes
// it (or as Excel adds or removes the whole sheet column, with whole). The
// version given is left as it is.
func (e *tableEdit) made(x *sideOf, whole bool) *sideOf {
	wb := *x.wb
	wb.Resolver = nil // it knows the cells by where they were: they are worked out (tableColumns)
	wb.Sheets = slices.Clone(x.wb.Sheets)
	for i, s := range x.wb.Sheets {
		mine := strings.EqualFold(s.Name, e.sheet)
		now := s
		if mine {
			now = s.Clone()
		}
		// The formulas, where they are.
		s.Each(s.Used(), func(row, col int, c *grid.Cell) {
			if c.Formula == "" {
				return
			}
			f := e.text(c.Formula, s.Name, tableOf(s, row, col), whole)
			if f == c.Formula {
				return
			}
			if now == s {
				now = s.Clone()
			}
			now.At(row, col).Formula = f
		})
		wb.Sheets[i] = now
		if !mine {
			continue
		}
		u := s.Used()
		last, first, end := u.C2, e.r1, min(e.r2, u.R2)
		if whole {
			first, end = 1, u.R2
		}
		for row := first; row <= end; row++ {
			cells := make([]grid.Cell, last+2)
			for col := e.at; col <= last; col++ {
				if to := e.place(row, col, whole); to > 0 {
					cells[to] = now.Get(row, col)
				}
			}
			for col := e.at; col <= last+1; col++ {
				now.Set(row, col, cells[col])
			}
		}
		move := func(rgs []grid.Range) []grid.Range {
			out := make([]grid.Range, 0, len(rgs))
			for _, rg := range rgs {
				if rg = e.moveRange(rg, whole); rg.C1 <= rg.C2 {
					out = append(out, rg)
				}
			}
			return out
		}
		now.Merges, now.Spills, now.Arrays = move(s.Merges), move(s.Spills), move(s.Arrays)
		now.Tables = slices.Clone(s.Tables)
		for k := range now.Tables {
			t := &now.Tables[k]
			if !strings.EqualFold(t.Name, e.table) {
				t.Range = e.moveRange(t.Range, whole)
				continue
			}
			i := e.at - t.Range.C1
			t.Columns, t.Calculated = slices.Clone(t.Columns), slices.Clone(t.Calculated)
			if e.add {
				t.Range.C2++
				t.Columns = slices.Insert(t.Columns, i, e.name)
				if i <= len(t.Calculated) {
					t.Calculated = slices.Insert(t.Calculated, i, "")
				}
				continue
			}
			t.Range.C2--
			t.Columns = slices.Delete(t.Columns, i, i+1)
			if i < len(t.Calculated) {
				t.Calculated = slices.Delete(t.Calculated, i, i+1)
			}
		}
	}
	wb.Names = slices.Clone(x.wb.Names)
	for i := range wb.Names {
		wb.Names[i].Ref = e.text(wb.Names[i].Ref, "", "", whole)
	}
	out := *x
	out.wb = &wb
	if whole {
		return &out // to compare with: only its cells are looked at
	}
	s := x.wb.Sheet(e.sheet)
	last := s.Used().C2
	out.why, out.stored, out.differ = rekeyed(x.why, e, last), rekeyed(x.stored, e, last), rekeyed(x.differ, e, last)
	return &out
}

// rekeyed gives what is known of cells by their address (cellAt, lower-cased)
// by where an edit puts them.
func rekeyed[V any](m map[string]V, e *tableEdit, last int) map[string]V {
	if len(m) == 0 {
		return m
	}
	out := make(map[string]V, len(m))
	for k, v := range m {
		out[k] = v
	}
	key := func(row, col int) string { return strings.ToLower(cellAt(e.sheet, row, col)) }
	for row := e.r1; row <= e.r2; row++ {
		for col := e.at; col <= last; col++ {
			delete(out, key(row, col))
		}
		for col := e.at; col <= last; col++ {
			if v, ok := m[key(row, col)]; ok {
				if to := e.place(row, col, false); to > 0 {
					out[key(row, to)] = v
				}
			}
		}
	}
	return out
}

// goneAt marks the place of a feature whose cells an edit took out, before the
// place it had.
const goneAt = "#REF!"

// features gives the features of a version with an edit made.
func (e *tableEdit) features(fs []xlsx.Feature) []xlsx.Feature {
	out := slices.Clone(fs)
	for i := range out {
		f := &out[i]
		on := strings.EqualFold(f.Sheet, e.sheet)
		was := lostRefs(*f)
		for _, reads := range []*[]string{&f.Series, &f.Labels} {
			*reads = slices.Clone(*reads)
			for k, ref := range *reads {
				(*reads)[k] = e.text(ref, f.Sheet, "", false)
			}
		}
		switch f.Kind {
		case xlsx.FeatureTable:
			if rg, err := grid.ParseRange(f.Where); on && err == nil {
				if strings.EqualFold(f.What, e.table) {
					rg.C2 += map[bool]int{true: 1, false: -1}[e.add]
				} else {
					rg = e.moveRange(rg, false)
				}
				f.Where = rg.String()
			}
		case xlsx.FeatureName, xlsx.FeatureChart, xlsx.FeatureShape, xlsx.FeaturePicture, xlsx.FeatureBreak, xlsx.FeatureSlicer:
			// Cells moved within a sheet leave these where they are.
		default:
			f.Rule = scanRule(f.Rule, false, func(ref string) string { return e.text(ref, f.Sheet, "", false) }, func(t string) string { return t })
			f.Broke += max(0, lostRefs(*f)-was)
			if !on || strings.HasPrefix(f.Where, goneAt) {
				continue
			}
			var where []string
			for _, w := range strings.Fields(e.split(f.Where)) {
				if w = e.text(w, e.sheet, "", false); !strings.Contains(w, "#REF!") {
					where = append(where, w)
				}
			}
			if len(where) == 0 {
				f.Where = goneAt + f.Where
				continue
			}
			f.Where = strings.Join(where, " ")
			continue
		}
		f.Broke += max(0, lostRefs(*f)-was)
	}
	return out
}

// tableColumns finds the columns added to Excel tables and removed from them,
// and makes the edits on the earlier version (report.A, report.fa).
func (r *report) tableColumns() {
	if r.out.ValuesOnly || r.A.csv || r.B.csv {
		return
	}
	type now struct {
		s *grid.Sheet
		t grid.NamedTable
	}
	in := map[string]now{}
	for _, s := range r.B.wb.Sheets {
		for _, t := range s.Tables {
			in[strings.ToLower(t.Name)] = now{s, t}
		}
	}
	orig, fa := r.A, r.fa
	changed := func(t grid.NamedTable) bool {
		n, ok := in[strings.ToLower(t.Name)]
		return ok && len(n.t.Columns) != len(t.Columns)
	}
	te := &tableEdits{orig: orig, fa: fa, mask: map[*grid.Sheet]*grid.Sheet{}, differs: map[formula.Ref]bool{}}
	for _, sa := range orig.wb.Sheets {
		for _, t := range sa.Tables {
			n, ok := in[strings.ToLower(t.Name)]
			if !ok || len(t.Columns) != t.Range.Cols() || len(n.t.Columns) != n.t.Range.Cols() {
				continue
			}
			if !strings.EqualFold(n.s.Name, sa.Name) && (r.B.wb.Sheet(sa.Name) != nil || orig.wb.Sheet(n.s.Name) != nil) {
				continue // cut and pasted to another sheet, perhaps
			}
			edits := columnEdits(orig.wb, sa, t, r.B.wb, n.s, n.t)
			if len(edits) == 0 {
				continue
			}
			if !te.noted {
				te.noted = true
				for _, s := range orig.wb.Sheets {
					orig.wb.ResolveRange(s, s.Used())
				}
			}
			// The other tables whose columns changed: a whole column through
			// this one went through them too, or they changed on their own.
			var apart [][2]int
			for _, o := range sa.Tables {
				if o.Name != t.Name && changed(o) {
					apart = append(apart, [2]int{o.Range.R1, o.Range.R2})
				}
			}
			te.add(r, edits, n.s, n.t, apart)
		}
	}
	if len(te.edits) > 0 {
		r.te = te
	}
}

// columnEdits tells the columns a table lost and got between two versions, as
// edits in the order they are made: those removed, from the last, then those
// added, from the first. None when a column went elsewhere in the table: that
// moved cells, and is no column added or removed. A column renamed stays.
func columnEdits(wa *grid.Workbook, sa *grid.Sheet, t grid.NamedTable, wb *grid.Workbook, sb *grid.Sheet, n grid.NamedTable) []tableEdit {
	a, b := t.Columns, n.Columns
	if slices.EqualFunc(a, b, strings.EqualFold) || len(a)*len(b) > 1<<16 {
		return nil
	}
	// alike is how well an old column pairs with a new one: by its name, else
	// by the cells it holds, and a little for its place.
	rows := min(t.Range.Rows(), n.Range.Rows(), 200)
	alike := func(i, j int) int {
		if strings.EqualFold(a[i], b[j]) {
			return 1 << 20
		}
		same := 0
		for k := 1; k < rows; k++ {
			x, y := sa.At(t.Range.R1+k, t.Range.C1+i), sb.At(n.Range.R1+k, n.Range.C1+j)
			if x != nil && y != nil && !x.IsEmpty() && (x.Formula != "") == (y.Formula != "") && sameInputs(value(wa, sa, t.Range.R1+k, t.Range.C1+i), value(wb, sb, n.Range.R1+k, n.Range.C1+j)) {
				same++
			}
		}
		return 1 + 2*same
	}
	best := make([][]int, len(a)+1) // of a[i:] and b[j:]
	for i := range best {
		best[i] = make([]int, len(b)+1)
	}
	pairs := make([][]int, len(a))
	for i := len(a) - 1; i >= 0; i-- {
		pairs[i] = make([]int, len(b))
		for j := len(b) - 1; j >= 0; j-- {
			pairs[i][j] = alike(i, j)
			best[i][j] = max(best[i+1][j], best[i][j+1], best[i+1][j+1]+pairs[i][j])
		}
	}
	var gone, got []int
	i, j := 0, 0
	for i < len(a) || j < len(b) {
		switch {
		case i < len(a) && j < len(b) && best[i][j] == best[i+1][j+1]+pairs[i][j]:
			i, j = i+1, j+1
		case j == len(b) || i < len(a) && best[i][j] == best[i+1][j]:
			gone = append(gone, i)
			i++
		default:
			got = append(got, j)
			j++
		}
	}
	for _, i := range gone {
		if slices.ContainsFunc(b, func(s string) bool { return strings.EqualFold(s, a[i]) }) {
			return nil
		}
	}
	for _, j := range got {
		if slices.ContainsFunc(a, func(s string) bool { return strings.EqualFold(s, b[j]) }) {
			return nil
		}
	}
	var out []tableEdit
	for k := len(gone) - 1; k >= 0; k-- {
		i := gone[k]
		out = append(out, tableEdit{sheet: sa.Name, table: t.Name, name: a[i], at: t.Range.C1 + i, r1: t.Range.R1, r2: t.Range.R2, idx: i})
	}
	for _, j := range got {
		out = append(out, tableEdit{sheet: sa.Name, table: t.Name, name: b[j], add: true, at: t.Range.C1 + j, r1: t.Range.R1, r2: t.Range.R2, idx: j})
	}
	return out
}

// add tells what a table's column edits were (the table's, whole sheet
// columns', or the table taking in or leaving out cells next to it), and
// makes the table's on the earlier version.
func (te *tableEdits) add(r *report, edits []tableEdit, sb *grid.Sheet, now grid.NamedTable, apart [][2]int) {
	old := r.A.wb.Sheet(edits[0].sheet)
	var was grid.Range
	for _, t := range old.Tables {
		if strings.EqualFold(t.Name, edits[0].table) {
			was = t.Range
		}
	}
	// The edits at the table's end, where it may have taken in, or left out, a
	// column with no cell moved.
	removed, added := 0, 0
	end := func(k int) bool {
		if edits[k].add {
			added++
			return edits[k].idx == len(now.Columns)-added
		}
		removed++
		return edits[k].idx == was.Cols()-removed
	}
	atEnd := make([]bool, len(edits))
	for k := len(edits) - 1; k >= 0 && edits[k].add; k-- {
		if atEnd[k] = end(k); !atEnd[k] {
			break
		}
	}
	for k := 0; k < len(edits) && !edits[k].add; k++ {
		if atEnd[k] = end(k); !atEnd[k] {
			break
		}
	}
	make1 := func(edits []tableEdit, whole bool) *sideOf {
		x := r.A
		for i := range edits {
			x = edits[i].made(x, whole)
		}
		return x
	}
	mask := te.mask[sb]
	if mask == nil {
		mask = sb.Clone()
	}
	for _, e := range edits {
		if e.add {
			for row := now.Range.R1; row <= now.Range.R2; row++ {
				if mask.At(row, now.Range.C1+e.idx) != nil {
					mask.Set(row, now.Range.C1+e.idx, grid.Cell{})
				}
			}
		}
	}
	ev := &evidence{r: r, sb: sb, mask: mask, dc: now.Range.C1 - was.C1, apart: apart}
	as := ev.of(make1(edits, false), edits[0])
	if slices.Contains(atEnd, true) {
		var rest, last []tableEdit
		for k, e := range edits {
			if atEnd[k] {
				last = append(last, e)
			} else {
				rest = append(rest, e)
			}
		}
		stay := ev.of(make1(rest, false), edits[0])
		stay.rows, stay.added, stay.removed = ev.aligned(as), as.added, as.removed
		// What is beside it: moved with the edit, or where it was.
		switch t, n := ev.compare(as, stay); {
		case n > 3*t:
			if len(rest) == 0 {
				return
			}
			for _, e := range last {
				if e.add { // the cells it took in are the sheet's, changed or not
					for row := now.Range.R1; row <= now.Range.R2; row++ {
						if c := sb.At(row, now.Range.C1+e.idx); c != nil {
							mask.Set(row, now.Range.C1+e.idx, *c)
						}
					}
				}
			}
			edits, atEnd = rest, make([]bool, len(rest))
			as = ev.of(stay.side, edits[0]) // its rows pair again: the mask changed
		case t <= 3*n:
			for k := range edits {
				edits[k].taken = atEnd[k]
			}
		}
	}
	whole := ev.of(make1(edits, true), edits[0])
	t, w := ev.compare(as, whole)
	switch {
	case t > 3*w:
	case w > 3*t:
		return // whole sheet columns, which the comparison pairs
	default:
		switch t, w := ev.references(as, edits); {
		case t && !w:
		case w && !t:
			return
		default:
			for k := range edits {
				// A whole column put in right of a table, or left of its first
				// column, gives it none.
				edits[k].whole = !edits[k].add || !atEnd[k] && edits[k].idx > 0
			}
		}
	}
	for i := range edits {
		e := &edits[i]
		var rg string
		if e.add {
			col := now.Range.C1 + e.idx
			rg = grid.FormatRef(sb.Name, grid.Range{R1: now.Range.R1, C1: col, R2: now.Range.R2, C2: col})
		} else {
			col := was.C1 + e.idx
			rg = grid.FormatRef(e.sheet, grid.Range{R1: e.r1, C1: col, R2: e.r2, C2: col}) + " in " + r.A.path
		}
		e.label = e.table + "[" + e.name + "] (" + rg + ")"
		r.fa = e.features(r.fa)
	}
	path := r.A.path
	r.A = make1(edits, false)
	r.A.path = path
	te.mask[sb] = mask
	te.edits = append(te.edits, edits...)
}

// evidence weighs what a table's edits may have been by what the new version
// holds.
type evidence struct {
	r        *report
	sb, mask *grid.Sheet // the new version's sheet, and without the columns added
	dc       int         // how many columns right the table went
	apart    [][2]int    // the rows of other tables whose columns changed
}

// story is the earlier version with some edits made, and where its rows are
// now.
type story struct {
	side  *sideOf
	s     *grid.Sheet
	table grid.Range
	rows  map[int]int
	// added and removed are the rows it was given and lost since.
	added, removed []int
}

func (v *evidence) of(x *sideOf, e tableEdit) *story {
	st := &story{side: x, s: x.wb.Sheet(e.sheet)}
	for _, t := range st.s.Tables {
		if strings.EqualFold(t.Name, e.table) {
			st.table = t.Range
		}
	}
	return st
}

// aligned pairs a story's rows with the new version's.
func (v *evidence) aligned(st *story) map[int]int {
	if st.rows == nil {
		st.rows = map[int]int{}
		opts := diff.Options{Moves: true, LostRefs: true, ColumnShifts: true, Dates: true, Spills: true, Ranges: true}
		for _, q := range diff.AlignSheet(st.side.wb, st.s, v.r.B.wb, v.mask, opts).Rows {
			switch {
			case q.Old == 0:
				st.added = append(st.added, q.New)
			case q.New == 0:
				st.removed = append(st.removed, q.Old)
			default:
				st.rows[q.Old] = q.New
			}
		}
	}
	return st.rows
}

// since makes what else moved the sheet's cells on a formula of a story: the
// rows added and removed, the columns left of the table, a new name.
func (v *evidence) since(st *story, f, home string) string {
	v.aligned(st)
	if len(st.added)+len(st.removed) > 0 {
		f = diff.ShiftLines(f, home, st.s.Name, false, runs(st.removed), runs(st.added))
	}
	if v.dc > 0 {
		f = formula.InsertLines(f, home, st.s.Name, true, 1, v.dc)
	} else if v.dc < 0 {
		f = formula.DeleteLines(f, home, st.s.Name, true, 1, -v.dc)
	}
	if !strings.EqualFold(st.s.Name, v.sb.Name) {
		f = formula.RenameSheet(f, st.s.Name, v.sb.Name)
	}
	return f
}

// compare counts the cells, but the table's, that are where one story puts
// them and not where the other does.
func (v *evidence) compare(a, b *story) (int, int) {
	same := func(x, y *grid.Cell) bool {
		xe, ye := x == nil || x.IsEmpty(), y == nil || y.IsEmpty()
		if xe || ye {
			return xe && ye
		}
		if x.Formula != "" || y.Formula != "" {
			return folded(x.Formula) == folded(y.Formula)
		}
		return x.Kind == y.Kind && x.Num == y.Num && x.Text == y.Text && x.Bool == y.Bool
	}
	count := func(a, b *story) int {
		n := 0
		rows := v.aligned(a)
		a.s.Each(a.s.Used(), func(row, col int, x *grid.Cell) {
			if a.table.Contains(row, col) || rows[row] == 0 || same(x, b.s.At(row, col)) {
				return
			}
			for _, o := range v.apart {
				if row >= o[0] && row <= o[1] {
					return
				}
			}
			y := v.sb.At(rows[row], col+v.dc)
			if y == nil || y.IsEmpty() {
				return
			}
			// A formula also shows the columns and rows that came or went
			// beside: without them, =SUM(D1:D8) that stayed, and is
			// =SUM(E1:E8) for a column put in at A, looks like one that
			// followed the table's.
			if x.Formula != "" && y.Formula != "" {
				z := *x
				z.Formula = v.since(a, x.Formula, a.s.Name)
				x = &z
			}
			if same(x, y) {
				n++
			}
		})
		return n
	}
	return count(a, b), count(b, a)
}

// references tells whether the references the two edits (a table's columns,
// whole sheet columns) rewrite unlike are as the first writes them, and as the
// second. One left as it was tells of the first only when something else was
// rewritten: a script that moves cells and rewrites nothing leaves them all.
func (v *evidence) references(as *story, edits []tableEdit) (bool, bool) {
	r := v.r
	table, whole, rewrote := false, false, false
	since := func(f, home string) string { return v.since(as, f, home) }
	weigh := func(old, home, inTable, now string) {
		t, w := old, old
		for i := range edits {
			t, w = edits[i].text(t, home, inTable, false), edits[i].text(w, home, inTable, true)
		}
		was, is := folded(since(old, home)), folded(now)
		t, w = folded(since(t, home)), folded(since(w, home))
		switch {
		case t == w:
			rewrote = rewrote || t != was && t == is
		case is == t:
			table = true
			rewrote = rewrote || t != was
		case is == w:
			whole = true
		}
	}
	for _, s := range r.A.wb.Sheets {
		mine := strings.EqualFold(s.Name, edits[0].sheet)
		on := r.B.wb.Sheet(s.Name)
		if mine {
			on = v.sb
		}
		if on == nil {
			continue
		}
		s.Each(s.Used(), func(row, col int, c *grid.Cell) {
			if c.Formula == "" {
				return
			}
			to, at := row, col
			if mine {
				for i := range edits {
					if at > 0 {
						at = edits[i].place(row, at, false)
					}
				}
				if to = v.aligned(as)[row]; to == 0 || at == 0 {
					return
				}
				at += v.dc
			}
			if y := on.At(to, at); y != nil && y.Formula != "" {
				weigh(c.Formula, s.Name, tableOf(s, row, col), y.Formula)
			}
		})
	}
	for _, o := range r.A.wb.Names {
		for _, n := range r.B.wb.Names {
			if strings.EqualFold(o.Name, n.Name) && strings.EqualFold(o.Scope, n.Scope) {
				weigh(o.Ref, "", "", n.Ref)
			}
		}
	}
	return table && rewrote, whole
}

// origin gives where a cell of the version with the edits made was: column 0
// for one of a column added.
func (te *tableEdits) origin(sheet string, row, col int) int {
	for i := len(te.edits) - 1; i >= 0 && col > 0; i-- {
		if strings.EqualFold(te.edits[i].sheet, sheet) {
			col = te.edits[i].was(row, col)
		}
	}
	return col
}

// formulaAt is the formula a cell of the version with the edits made had, as
// the earlier version writes it.
func (r *report) formulaAt(sheet string, row, col int, f string) string {
	if r.te == nil {
		return f
	}
	if s := r.te.orig.wb.Sheet(sheet); s != nil {
		if c := s.At(row, r.te.origin(sheet, row, col)); c != nil && c.Formula != "" {
			return c.Formula
		}
	}
	return f
}

// otherwise gives how a formula of the earlier version (old, as it was) would
// read were the columns of one table, or more, whole sheet columns, or
// (taken) taken in with nothing moved. The edits pick those it is asked of.
func (te *tableEdits) otherwise(old, home, inTable string, pick func(tableEdit) bool, whole bool) []string {
	var tables, out []string
	for _, e := range te.edits {
		if pick(e) && !slices.Contains(tables, e.table) {
			tables = append(tables, e.table)
		}
	}
	for _, name := range tables {
		f := old
		for i := range te.edits {
			e := &te.edits[i]
			switch mine := e.table == name && pick(*e); {
			case mine && !whole:
			default:
				f = e.text(f, home, inTable, mine)
			}
		}
		out = append(out, f)
	}
	return out
}

func anyEdit(tableEdit) bool      { return true }
func maybeWhole(e tableEdit) bool { return e.whole }

// asWhole tells what a reference that a table's column edit and a whole sheet
// column rewrite unlike is to be taken for, when which it was is not known:
// why it cannot be told right, "" when it can. now is its text in the new
// version, right as Excel writes it for one of the two; made its old text with
// the table's edit made. from is the sheet it was on, and home that sheet as now
// named.
func (r *report) asWhole(old, made, now, from, home, inTable string) string {
	if r.te == nil {
		return ""
	}
	for _, w := range r.te.otherwise(old, from, inTable, maybeWhole, true) {
		if folded(w) == folded(made) {
			continue
		}
		t, whole := r.replayed(made, home), r.replayed(w, home)
		eq := "="
		if home == "" {
			eq = "" // a name's reference
		}
		tell := " is right if %s; had %s, Excel would write %s: nothing in the files tells which " + r.te.labels(maybeWhole) + " was"
		switch folded(now) {
		case folded(t):
			return eq + now + fmt.Sprintf(tell, "only the table got or lost its column", "the whole sheet column come or gone", eq+whole)
		case folded(whole):
			return eq + now + fmt.Sprintf(tell, "the whole sheet column came or went", "only the table got or lost its column", eq+t)
		}
	}
	return ""
}

// asTaken tells whether a reference left as it was is right for a table that
// took in the column next to it, or left out its last, with no cell moved,
// when that is not known.
func (r *report) asTaken(old, home, inTable string) bool {
	return r.te != nil && slices.ContainsFunc(r.te.otherwise(old, home, inTable, func(e tableEdit) bool { return e.taken && e.add }, false),
		func(f string) bool { return folded(f) == folded(old) })
}

// overwritten says why a formula is a mistake that follows a table's column as
// if the whole sheet column had come or gone: "" when it is none.
func (r *report) overwritten(old, made, now, from, home, inTable string) string {
	if r.te == nil {
		return ""
	}
	for _, w := range r.te.otherwise(old, from, inTable, anyEdit, true) {
		if folded(w) != folded(made) && folded(r.replayed(w, home)) == folded(now) {
			return "it follows as if a whole sheet column had come or gone, though only the cells in the table's rows moved: Excel writes =" + formula.ShowAt(r.replayed(made, home))
		}
	}
	return ""
}

// replayed is a formula with what else changed made on it (replay).
func (r *report) replayed(f, home string) string {
	if g, ok := r.replay(f, home, true); ok {
		return g
	}
	return f
}

// labels names the edits picked.
func (te *tableEdits) labels(pick func(tableEdit) bool) string {
	var out []string
	for _, e := range te.edits {
		if pick(e) {
			out = append(out, e.label)
		}
	}
	if len(out) > causeListed {
		out = append(out[:causeListed], "and more")
	}
	return strings.Join(out, ", ")
}

// structure lists the edits, for the report.
func (te *tableEdits) structure() []structureEntry {
	var out []structureEntry
	for _, e := range te.edits {
		where := e.label
		if e.whole {
			where += ", or the whole sheet column: nothing above or below the table tells"
		}
		out = append(out, structureEntry{Change: map[bool]string{true: "table column added", false: "table column removed"}[e.add], Where: where})
	}
	return out
}

// tableCauses adds, as causes (formulaSrc), the table column edits that gave
// formulas other cells to read: those whose values moved and those that held.
// A total whose result is not what it reads now adds up to did not move for
// them (resultHolds).
func (r *report) tableCauses() {
	if r.te == nil {
		return
	}
	mark := func(at, old xlsx.At) {
		here, was := at, old
		if sa := r.A.wb.Sheet(old.Sheet); sa != nil {
			if ar, ac, ok := r.arrays.anchor(sa, old.Row, old.Col); ok {
				m := r.lines[strings.ToLower(old.Sheet)]
				if m == nil || m.rowOf(ar, ac) == 0 || m.col[ac] == 0 {
					return
				}
				was = xlsx.At{Sheet: old.Sheet, Row: ar, Col: ac}
				here = xlsx.At{Sheet: at.Sheet, Row: m.rowOf(ar, ac), Col: m.col[ac]}
			}
		}
		label := r.movedUnder(was)
		if label == "" || !r.tracerB().Formula(here.Sheet, here.Row, here.Col) {
			return
		}
		if l, ok := r.formulaSrc[here]; ok {
			if !strings.Contains(l, label) {
				r.formulaSrc[here] = l + ", " + label
			}
			return
		}
		r.formulaSrc[here] = label
	}
	for i := range r.candidates {
		if c := &r.candidates[i]; c.cause == "" && c.old.Row > 0 && r.resultHolds(c) {
			mark(c.at, c.old)
		}
	}
	for _, h := range r.held {
		mark(h.at, h.from)
	}
}

// movedUnder names the table column edits that gave a formula (where it is in
// the version with them made) other cells to read, "" for none: a reference
// that stayed while the cells under it moved, one that a column came into or
// went out of, or one that says where the formula stands.
func (r *report) movedUnder(at xlsx.At) string {
	te := r.te
	col := te.origin(at.Sheet, at.Row, at.Col)
	s := te.orig.wb.Sheet(at.Sheet)
	if col == 0 || s == nil {
		return ""
	}
	name := func(pick func(tableEdit) bool) string {
		var add, gone []string
		for _, e := range te.edits {
			if !pick(e) {
				continue
			}
			if e.add {
				add = append(add, e.label)
			} else {
				gone = append(gone, e.label)
			}
		}
		var out []string
		if len(gone) > 0 {
			out = append(out, "table column removed: "+strings.Join(gone, ", "))
		}
		if len(add) > 0 {
			out = append(out, "table column added: "+strings.Join(add, ", "))
		}
		return strings.Join(out, ", ")
	}
	if c := s.At(at.Row, col); c != nil && col != at.Col && positional().MatchString(c.Formula) {
		return name(func(e tableEdit) bool {
			return strings.EqualFold(e.sheet, at.Sheet) && at.Row >= e.r1 && at.Row <= e.r2
		})
	}
	if te.tr == nil {
		te.tr = xlsx.NewTracer(te.orig.wb)
	}
	was, now := te.tr.Reads(at.Sheet, at.Row, col), r.tracerA().Reads(at.Sheet, at.Row, at.Col)
	on := func(refs ...formula.Ref) string {
		return name(func(e tableEdit) bool {
			return slices.ContainsFunc(refs, func(x formula.Ref) bool {
				return strings.EqualFold(x.Sheet, e.sheet) && x.Range.R1 <= e.r2 && x.Range.R2 >= e.r1 && x.Range.C2 >= e.at-1
			})
		})
	}
	if len(was) != len(now) {
		return on(was...)
	}
	for i, x := range was {
		y := now[i]
		if x == y {
			if te.differ(r, x) {
				return on(x)
			}
			continue
		}
		if x.Range.Cols() != y.Range.Cols() && r.gained(at, x, y) {
			return on(x, y)
		}
	}
	return ""
}

// gained tells whether a range a column came into or went out of can give a
// formula another value for it: always, but for a total (SUM, COUNT, MAX) that
// got a column holding none of what it counts, which it would then hold.
func (r *report) gained(at xlsx.At, x, y formula.Ref) bool {
	call, ok := r.tracerA().Outer(at.Sheet, at.Row, at.Col)
	if !ok || !aggregates[call.Func] || y.Range.Cols() < x.Range.Cols() {
		return true
	}
	for _, e := range r.te.edits {
		if !e.add || !strings.EqualFold(e.sheet, x.Sheet) {
			continue
		}
		for _, s := range r.B.wb.Sheets {
			for _, t := range s.Tables {
				if !strings.EqualFold(t.Name, e.table) {
					continue
				}
				found := false
				s.Each(grid.Range{R1: t.Range.R1, C1: t.Range.C1 + e.idx, R2: t.Range.R2, C2: t.Range.C1 + e.idx}, func(row, col int, _ *grid.Cell) {
					found = found || call.Func == "COUNTA" || bare(r.B.wb, s, row, col).cell.Kind != grid.Text
				})
				if found {
					return true
				}
			}
		}
	}
	return false
}

// differ tells whether a range that stayed holds other cells with the edits
// made than before.
func (te *tableEdits) differ(r *report, x formula.Ref) bool {
	if d, ok := te.differs[x]; ok {
		return d
	}
	a, b := te.orig.wb.Sheet(x.Sheet), r.A.wb.Sheet(x.Sheet)
	found := false
	if a != nil && b != nil && a != b {
		for _, e := range te.edits {
			if found || !strings.EqualFold(e.sheet, x.Sheet) {
				continue
			}
			rg := x.Range.Intersect(grid.Range{R1: e.r1, C1: e.at, R2: e.r2, C2: grid.MaxCols})
			other := func(row, col int, _ *grid.Cell) {
				if !found {
					found = !sameInputs(bare(te.orig.wb, a, row, col), bare(r.A.wb, b, row, col))
				}
			}
			a.Each(rg, other)
			b.Each(rg, other)
		}
	}
	te.differs[x] = found
	return found
}

// asBefore puts what the comparison says of the earlier version's features
// back as that version has them: where a feature lost was, and a rule's text
// before.
func (te *tableEdits) asBefore(made []xlsx.Feature, lost []lostFeature, changed []changedFeature) {
	type ruled struct{ kind, text string }
	places, rules := map[lostFeature]string{}, map[ruled]string{}
	for i, f := range made {
		o := te.fa[i]
		if o.Where != f.Where && o.Sheet != "" {
			q := grid.QuoteSheet(f.Sheet) + "!"
			places[lostFeature{Kind: f.Kind, Where: q + f.Where}] = q + o.Where
		}
		if a, b := ruleText(o), ruleText(f); a != b {
			rules[ruled{f.Kind, b}] = a
		}
	}
	for i := range lost {
		if w, ok := places[lostFeature{Kind: lost[i].Kind, Where: lost[i].Where}]; ok {
			lost[i].Where = w
		}
	}
	for i := range changed {
		c := &changed[i]
		was, ok := rules[ruled{c.Kind, c.Before}]
		if !ok {
			continue
		}
		if c.After == was {
			c.After += " (as it was, though a table column added or removed moved what it reads: Excel writes " + c.Before + ")"
		}
		c.Before = was
	}
}
