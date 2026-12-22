package fuzz

import (
	"fmt"
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// The model of Excel tables and of names, for the reach invariant: what an
// edit does to them beyond moving cells, as Excel does it (the recordings in
// internal/xlsx/testdata/edits, and its documentation).
//
//   - Rows inserted in a table's data are filled with the formulas of its
//     calculated columns, where they are empty.
//   - A row typed right below a table without a totals row joins it: a row
//     that was empty across the table's columns and holds a value now. One
//     formula in it over a whole column of the table (a total) keeps it out,
//     and formulas alone make no row. A header typed right of a table's, over
//     cells that held nothing, adds a column. What reads a whole column of the
//     table goes on over the rows added (xform 'g').
//   - Columns inserted in a sheet through a table, or deleted, are columns of
//     the table; `cols insert 'Sales[Net]'` and `cols delete` move the cells
//     of the table's rows alone (xform 'b'). References by name to a column
//     removed become #REF!.
//   - A name is set, renamed with every use of it (which then reads the same
//     cells: no value changes), or deleted (what used it gives #NAME?).

// table is an Excel table as the model follows it.
type table struct {
	name string // as the edit leaves it
	// fresh: the edit made it. resized: what it covers was changed, and with it
	// what a formula naming it reads.
	fresh, resized bool
	sheet          string // lower case, as named now
	rg             grid.Range
	was            grid.NamedTable // before the edit
	home           string          // the sheet it was on
	totals         int
	cut            bool // rows of it deleted
	// inside are the edit's shifts (by their place in reach.xforms) of rows from
	// its first data row down: a column's calculated formula is written for that
	// row, so its relative references stay as they are, and the absolute ones
	// follow their cells.
	inside map[int]bool
	cols   []tableCol
	// vague: what it took in as a line of a batch ended is not known.
	vague bool
	// nowNames are its columns' names in the file saved (finish).
	nowNames []string
}

// tableCol is a column of a table: its name and calculated formula before the
// edit, or, for one the edit adds, the name and formula it is given (named
// false: Excel's own, Column1).
type tableCol struct {
	name, calc string
	fresh      bool
	named      bool
	since      int // the rewrites before it was made do not touch calc
	// now is its name as the lines of a batch so far leave it, "" when the
	// model cannot tell.
	now string
	// free: its name, or its formula, is not known (a header that was no text;
	// a formula shifted before the table was made).
	free, calcFree bool
}

// name is a defined name as the model expects it after the edit: its
// reference as before, or as the edit set it before the rewrites from since on.
type name struct {
	grid.DefinedName
	was          string // its name before the edit, "" for a new one
	since        int
	set, renamed bool
}

func put(set map[string]map[[2]int]bool, k string, p [2]int, on bool) {
	if !on {
		delete(set[k], p)
		return
	}
	if set[k] == nil {
		set[k] = map[[2]int]bool{}
	}
	set[k][p] = true
}

func (rc *reach) trackTables(wb *grid.Workbook) {
	for _, s := range wb.Sheets {
		for _, t := range s.Tables {
			n := &table{name: t.Name, sheet: strings.ToLower(s.Name), home: strings.ToLower(s.Name), rg: t.Range, was: t, totals: t.Totals}
			for i := range t.Range.Cols() {
				var c tableCol
				if i < len(t.Columns) {
					c.name, c.now = t.Columns[i], t.Columns[i]
				}
				if i < len(t.Calculated) {
					c.calc = t.Calculated[i]
				}
				n.cols = append(n.cols, c)
			}
			rc.tables = append(rc.tables, n)
		}
	}
	for _, n := range wb.Names {
		rc.names = append(rc.names, &name{DefinedName: n, was: n.Name})
	}
}

// shiftSets moves the cells typed and filled on a sheet, and what cells hold.
func (rc *reach) shiftSets(k string, move func(p [2]int) ([2]int, bool)) {
	for _, set := range []map[string]map[[2]int]bool{rc.typed, rc.filled, rc.doubt, rc.open} {
		next := map[[2]int]bool{}
		for p := range set[k] {
			if q, ok := move(p); ok {
				next[q] = true
			}
		}
		set[k] = next
	}
	next := map[[2]int]content{}
	for p, c := range rc.now[k] {
		if q, ok := move(p); ok {
			next[q] = c
		}
	}
	rc.now[k] = next
}

// shiftTables moves the tables with lines inserted or deleted, and changes
// the columns of those that columns go through.
func (rc *reach) shiftTables(x xform) {
	for _, t := range rc.tables {
		if t.sheet != x.sheet {
			continue
		}
		if !x.cols {
			if last := t.rg.R2; x.n == 0 && t.totals > 0 && x.at <= last && last <= x.end {
				t.totals = 0
			}
			if x.at > t.rg.R1 {
				if t.inside == nil {
					t.inside = map[int]bool{}
				}
				t.inside[len(rc.xforms)-1] = true
			}
			t.cut = t.cut || x.n == 0 && x.at <= t.rg.R2 && x.end > t.rg.R1
			t.rg.R1, t.rg.R2, _ = shiftSpan(t.rg.R1, t.rg.R2, x.at, x.end, x.n)
			continue
		}
		t.shiftCols(x.at, x.end, x.n, len(rc.xforms))
	}
}

func (t *table) shiftCols(at, end, n, since int) {
	i := at - t.rg.C1
	switch {
	case n > 0 && i > 0 && at <= t.rg.C2:
		t.cols = slices.Insert(t.cols, i, make([]tableCol, n)...)
		for j := i; j < i+n; j++ {
			t.cols[j] = tableCol{fresh: true, since: since}
		}
	case n == 0 && end >= t.rg.C1 && at <= t.rg.C2:
		t.cols = slices.Delete(t.cols, max(i, 0), min(end, t.rg.C2)-t.rg.C1+1)
	}
	t.rg.C1, t.rg.C2, _ = shiftSpan(t.rg.C1, t.rg.C2, at, end, n)
}

// tableOf is the table a formula from before the edit names, by its name then
// (tableNow: one a command names, by the name it has now).
func (rc *reach) tableOf(name string) *table {
	if rc == nil {
		return nil
	}
	for _, t := range slices.Concat(rc.tables, rc.goneTables) {
		if !t.fresh && strings.EqualFold(t.was.Name, name) {
			return t
		}
	}
	return rc.tableNow(name)
}

// rewrites are those of xs, from since on, that rewrite the formulas of its
// calculated columns.
func (t *table) rewrites(xs []xform, since int) []xform {
	var out []xform
	for i, x := range xs {
		if i >= since {
			x.fixed = t.inside[i]
			out = append(out, x)
		}
	}
	return out
}

func (t *table) column(name string) int {
	return slices.IndexFunc(t.cols, func(c tableCol) bool { return c.now != "" && strings.EqualFold(c.now, name) })
}

// block adds (n is 1) or removes (0) the column at of a table: the cells of its
// rows move sideways, with all that refers to them.
func (rc *reach) block(t *table, at, n int) {
	x := xform{kind: 'b', cols: true, sheet: t.sheet, at: at, end: at, n: n, r1: t.rg.R1, r2: t.rg.R2}
	rc.xforms = append(rc.xforms, x)
	k := t.sheet
	move := func(p [2]int) ([2]int, bool) {
		if p[0] < x.r1 || p[0] > x.r2 {
			return p, true
		}
		q, ok := shiftLine(p[1], at, at, n)
		return [2]int{p[0], q}, ok
	}
	rc.shiftSets(k, move)
	for _, list := range []map[string]map[[2]int]origin{rc.at, rc.kept} {
		next := map[[2]int]origin{}
		for p, o := range list[k] {
			if q, ok := move(p); ok {
				next[q] = o
			}
		}
		list[k] = next
	}
	rows := grid.Range{R1: x.r1, C1: 1, R2: x.r2, C2: grid.MaxCols}
	defer func() {
		rc.stirred[k] = append(rc.stirred[k], grid.Range{R1: x.r1, C1: at, R2: x.r2, C2: grid.MaxCols})
	}()
	for _, list := range []map[string][]grid.Range{rc.rects, rc.solid, rc.fresh, rc.vacated, rc.stirred, rc.unmerged} {
		var rects []grid.Range
		for _, rg := range list[k] {
			rects = append(rects, without(rg, rows)...)
			if in := rg.Intersect(rows); !in.Empty() {
				if lo, hi, ok := shiftSpan(in.C1, in.C2, at, at, n); ok {
					in.C1, in.C2 = lo, min(hi, grid.MaxCols)
					rects = append(rects, in)
				}
			}
		}
		list[k] = rects
	}
	for _, g := range rc.regions {
		if g.sheet != k || g.gone || g.rg.R2 < x.r1 || g.rg.R1 > x.r2 {
			continue
		}
		if g.rg.C2 >= at {
			g.disturbed = true // refused, but for one whose cells an earlier line of a batch changed
		}
		if p, ok := move([2]int{g.rg.R1, g.rg.C1}); ok {
			g.rg.C2 += p[1] - g.rg.C1
			g.rg.C1 = p[1]
		} else {
			g.gone = true
		}
	}
	if n > 0 {
		rc.touchLines(k, grid.Range{R1: x.r1, C1: at, R2: x.r2, C2: at}, false)
	}
	t.shiftCols(at, at, n, len(rc.xforms))
}

// wrote says an edit typed a value (or nothing) in a cell.
func (rc *reach) wrote(k string, r, c int, v input.Value) {
	if rc == nil {
		return
	}
	p := [2]int{r, c}
	if blank, sure := rc.blank(k, p); blank && !v.IsEmpty() {
		put(rc.typed, k, p, true)
		put(rc.doubt, k, p, !sure)
	}
	rc.hold(k, p, contentTyped(v))
	put(rc.filled, k, p, false)
}

// unsure says a statement of a script moved, cleared or sorted cells, so what
// it typed before may be typed no more.
func (rc *reach) unsure() {
	if rc != nil {
		rc.vague = true
	}
}

// fillCalc gives the cells of a table's calculated columns in rows at..at+n-1
// their formulas, where they hold nothing.
func (m *model) fillCalc(k string, at, n int) {
	if m.r == nil {
		return
	}
	for _, t := range m.r.tables {
		if t.sheet != k || at < t.rg.R1+1 || at+n-1 > t.rg.R2-t.totals {
			continue
		}
		for i, c := range t.cols {
			if c.calc == "" {
				continue
			}
			for r := at; r < at+n; r++ {
				p := [2]int{r, t.rg.C1 + i}
				if _, ok := m.r.now[k][p]; ok {
					continue
				}
				m.put(k, p[0], p[1], true, marker(c.calc))
				m.r.touch(k, grid.Range{R1: p[0], C1: p[1], R2: p[0], C2: p[1]})
				m.r.hold(k, p, content{formula: c.calc})
				put(m.r.filled, k, p, true)
			}
		}
	}
}

// tableColumn models `cols insert 'Sales[Net]' '=…' --before Margin` and `cols
// delete 'Sales[Net]'`. It says whether the command is one.
func (m *model) tableColumn(w []string) bool {
	tname, col, ok := tableSpec(w[2])
	if !ok || w[0] != "cols" {
		return false
	}
	if m.r == nil {
		m.why = "a table's column, without the model of the reach"
		return true
	}
	t := m.r.tableNow(tname)
	if t == nil {
		m.why = "no table " + tname
		return true
	}
	k, i := t.sheet, 0
	if w[1] == "delete" {
		if i = t.column(col); i < 0 {
			m.why = "no column " + col
			return true
		}
		m.looks.block(k, t.rg, t.totals, t.rg.C1+i, 0)
		m.block(k, t.rg, t.rg.C1+i, 0)
		m.r.block(t, t.rg.C1+i, 0)
		return true
	}
	i = len(t.cols)
	text := ""
	for j := 3; j < len(w); j++ {
		if w[j] == "--before" && j+1 < len(w) {
			if i = t.column(w[j+1]); i < 0 {
				m.why = "no column " + w[j+1]
				return true
			}
			j++
		} else {
			text = strings.TrimPrefix(w[j], "=")
		}
	}
	at := t.rg.C1 + i
	inside := i > 0 && i < len(t.cols)
	m.looks.block(k, t.rg, t.totals, at, 1)
	m.block(k, t.rg, at, 1)
	m.r.block(t, at, 1)
	if !inside { // at an end, which shiftCols does not take in
		t.cols = slices.Insert(t.cols, i, tableCol{fresh: true, since: len(m.r.xforms)})
		if i == 0 {
			t.rg.C1--
		} else {
			t.rg.C2++
		}
	}
	c := &t.cols[i]
	c.name, c.now, c.named = col, col, true
	m.r.wrote(k, t.rg.R1, at, input.Value{Kind: grid.Text, Text: col})
	if text == "" {
		return true
	}
	first := t.rg.R1 + 1
	for _, g := range structured(text, t.name) {
		if o := m.r.tableNow(g.table); o != nil && slices.ContainsFunc(g.columns, func(n string) bool { return o.column(n) < 0 }) {
			m.why = "a formula naming a column its table has not: sheets is to refuse it"
			return true
		}
	}
	c.calc = qualified(text, t.name)
	for r := first; r <= t.rg.R2-t.totals; r++ {
		m.put(k, r, at, true, marker(text))
		m.r.touch(k, grid.Range{R1: r, C1: at, R2: r, C2: at})
		m.r.wrote(k, r, at, input.Value{Formula: text})
		put(m.r.filled, k, [2]int{r, at}, true)
	}
	return true
}

// block moves the formulas of a table's rows as its column at comes or goes.
func (m *model) block(k string, rg grid.Range, at, n int) {
	m.touch(k)
	next := map[[2]int]string{}
	for p, mk := range m.sheets[k] {
		if p[0] >= rg.R1 && p[0] <= rg.R2 {
			q, ok := shiftLine(p[1], at, at, n)
			if !ok {
				continue
			}
			p[1] = q
		}
		next[p] = mk
	}
	m.sheets[k] = next
}

var tableSpecRE = regexp.MustCompile(`^([A-Za-z_\x{80}-\x{10FFFF}][` + formula.NameChars + `]*)\[([^\[\]]+)\]$`)

// tableSpec reads Sales[Net].
func tableSpec(s string) (table, column string, ok bool) {
	g := tableSpecRE.FindStringSubmatch(s)
	if g == nil {
		return "", "", false
	}
	return g[1], g[2], true
}

// nameCommand models `name`.
func (m *model) nameCommand(w []string) {
	if m.r == nil {
		return // no formula cell comes or goes
	}
	mode, sheet := "", ""
	var args []string
	for i := 1; i < len(w); i++ {
		switch w[i] {
		case "--rename", "--delete":
			mode = w[i]
		case "--force":
		case "--sheet":
			if i++; i < len(w) {
				sheet = w[i]
			}
		default:
			args = append(args, w[i])
		}
	}
	find := func(n string) int {
		return slices.IndexFunc(m.r.names, func(e *name) bool { return strings.EqualFold(e.Name, n) && strings.EqualFold(e.Scope, sheet) })
	}
	if len(args) == 0 {
		m.why = fmt.Sprintf("name: %v", w)
		return
	}
	i := find(args[0])
	switch {
	case mode == "" && len(args) == 2:
		k, rg, err := m.target(args[0], sheet)
		if err != nil {
			m.why = "name: " + err.Error()
			return
		}
		ref := grid.QuoteSheet(m.names[k]) + "!" + absolute(rg)
		e := &name{DefinedName: grid.DefinedName{Name: args[1], Ref: ref, Scope: sheet}, since: len(m.r.xforms), set: true}
		if sheet == "" {
			// Deleted earlier in the same batch, it is there again.
			m.r.gone = slices.DeleteFunc(m.r.gone, func(n string) bool { return strings.EqualFold(n, args[1]) })
		}
		if i = find(args[1]); i >= 0 {
			e.Name, e.was = m.r.names[i].Name, m.r.names[i].was // it moves, and keeps its spelling
			m.r.names[i] = e
		} else {
			m.r.names = append(m.r.names, e)
		}
	case i < 0:
		m.why = "name: no name " + args[0]
	case sheet != "":
		m.why = "name: a sheet's own name renamed or deleted: which formulas mean it is not modelled"
	case mode == "--rename" && len(args) == 2:
		m.r.renames = append(m.r.renames, [2]string{m.r.names[i].Name, args[1]})
		m.r.names[i].Name, m.r.names[i].renamed = args[1], true
	case mode == "--delete":
		m.r.gone = append(m.r.gone, m.r.names[i].Name)
		m.r.names = slices.Delete(m.r.names, i, i+1)
	default:
		m.why = fmt.Sprintf("name: %v", w)
	}
}

func absolute(rg grid.Range) string {
	a := refEnd{rg.R1, rg.C1, true, true}.String()
	if rg.R1 == rg.R2 && rg.C1 == rg.C2 {
		return a
	}
	return a + ":" + refEnd{rg.R2, rg.C2, true, true}.String()
}

// namesBefore are the names as formulas knew them before the edit: one
// renamed goes by its new name, so that a formula using it has nothing to
// change its value.
func (rc *reach) namesBefore() []grid.DefinedName {
	var out []grid.DefinedName
	for _, e := range rc.names {
		if e.was == "" {
			continue
		}
		n := e.DefinedName
		for _, b := range rc.before.Names {
			if b.Name == e.was && strings.EqualFold(b.Scope, e.Scope) {
				n.Ref = b.Ref
			}
		}
		out = append(out, n)
	}
	return out
}

// words calls fn with each name-like word of a formula (and where it is),
// outside its strings, quoted sheets and brackets; not a function's or a
// sheet's name.
func eachWord(f string, fn func(at, end int)) {
	for i := 0; i < len(f); {
		switch c := f[i]; {
		case c == '"' || c == '\'':
			for i++; i < len(f) && f[i] != c; i++ {
			}
			i++
		case c == '[':
			for d := 0; i < len(f); i++ {
				if f[i] == '[' {
					d++
				} else if f[i] == ']' {
					if d--; d == 0 {
						break
					}
				}
			}
			i++
		case wordByte(c):
			j := i
			for j < len(f) && wordByte(f[j]) {
				j++
			}
			if j == len(f) || f[j] != '(' && f[j] != '!' && f[j] != '[' {
				fn(i, j)
			}
			i = j
		default:
			i++
		}
	}
}

// hidden tells whether a sheet (lower case) had a name of its own that hides
// the workbook's.
func (rc *reach) hidden(name, home string) bool {
	return slices.ContainsFunc(rc.before.Names, func(n grid.DefinedName) bool {
		return strings.EqualFold(n.Name, name) && strings.EqualFold(n.Scope, home) && home != ""
	})
}

// usesGone tells whether a formula uses a name the edit deleted.
func (rc *reach) usesGone(f, home string) bool {
	hit := false
	if len(rc.gone) > 0 {
		eachWord(f, func(i, j int) {
			hit = hit || slices.ContainsFunc(rc.gone, func(n string) bool { return strings.EqualFold(n, f[i:j]) && !rc.hidden(n, home) })
		})
	}
	return hit
}

// usesNew tells whether a formula, as it was, used the new name of a renaming.
func (rc *reach) usesNew(f string) bool {
	hit := false
	if len(rc.renames) > 0 {
		eachWord(f, func(i, j int) {
			hit = hit || slices.ContainsFunc(rc.renames, func(r [2]string) bool {
				return strings.EqualFold(r[1], f[i:j]) && !strings.EqualFold(r[0], r[1])
			})
		})
	}
	return hit
}

// reworded is a formula before the edit with what the edit rewrites in it by
// name: the names renamed, and the columns of tables, named as their headers
// are now, or #REF! for one that is gone.
//
// home is the sheet (lower case) the formula was on: a name of its own there
// hides the workbook's. own is the table the formula stands in, whose name it
// may leave out.
func (rc *reach) reworded(f, home string, own ...string) string {
	return rc.rewordedAs(f, home, false, own...)
}

// rewordedAs is reworded; typed is for a formula the edit gave a new column,
// which means by a name the column now called so, not one of that name that an
// earlier line took out.
func (rc *reach) rewordedAs(f, home string, typed bool, own ...string) string {
	for _, r := range rc.renames {
		if rc.hidden(r[0], home) {
			continue
		}
		var b strings.Builder
		at := 0
		eachWord(f, func(i, j int) {
			if strings.EqualFold(f[i:j], r[0]) {
				b.WriteString(f[at:i] + r[1])
				at = j
			}
		})
		f = b.String() + f[at:]
	}
	if !strings.Contains(f, "[") {
		return f
	}
	for _, g := range slices.Backward(structured(f, own...)) {
		t := rc.tableOf(g.table)
		if t == nil {
			continue
		}
		text := f[g.start:g.end]
		if !g.bare && !strings.EqualFold(t.name, g.table) && strings.EqualFold(t.was.Name, g.table) {
			text = t.name + text[len(g.table):]
		} else if g.bare && t == rc.left {
			text = t.name + text // a cell a resize left out has to name it now
		}
		for _, name := range g.columns {
			i := slices.IndexFunc(t.was.Columns, func(c string) bool { return strings.EqualFold(c, name) })
			if i < 0 {
				continue // of a column the edit added
			}
			j := slices.IndexFunc(t.cols, func(c tableCol) bool { return !c.fresh && strings.EqualFold(c.name, name) })
			if j < 0 {
				if typed && slices.ContainsFunc(t.cols, func(c tableCol) bool { return c.fresh && strings.EqualFold(c.name, name) }) {
					continue
				}
				text = "#REF!"
				break
			}
			if now := t.nowNames; j < len(now) && now[j] != name {
				to := "[" + escapedColumn(now[j]) + "]"
				raw := name
				if !strings.Contains(text, raw) {
					raw = escapedColumn(name)
				}
				if was := "[" + raw + "]"; strings.Contains(text, was) {
					text = strings.Replace(text, was, to, 1)
				} else {
					text = strings.Replace(text, ","+raw, ","+to, 1)
				}
			}
		}
		if text != "#REF!" && slices.Contains(rc.goneTables, t) {
			text = rc.inCells(t, g)
		}
		f = f[:g.start] + text + f[g.end:]
	}
	return f
}

// escapedColumn is a column's name as a formula in the file has it: a control
// character as _x0009_, as sheets writes it (what Excel writes is not
// recorded), and the first underscore of what would read as such an escape as
// _x005F_ (_x0041_ alone would name the column A). unescapedColumn undoes it.
func escapedColumn(name string) string {
	name = escapes.ReplaceAllString(name, "_x005F$0")
	return controls.ReplaceAllStringFunc(name, func(c string) string { return fmt.Sprintf("_x%04X_", c[0]) })
}

func unescapedColumn(name string) string {
	return escapes.ReplaceAllStringFunc(name, func(e string) string {
		n, _ := strconv.ParseUint(e[2:6], 16, 32)
		return string(rune(n))
	})
}

var (
	controls = regexp.MustCompile(`[\x00-\x1f]`)
	escapes  = regexp.MustCompile(`_x[0-9A-Fa-f]{4}_`)
)

// structRef is a reference to a table by name: Sales[Price], or
// Sales[[#This Row],[Price]].
type structRef struct {
	table      string
	columns    []string
	item       string // #all, #headers, #totals or #data, "" for none
	thisRow    bool
	bare       bool // it names no table
	start, end int
}

// structuredRE finds references by name; one with no table's name ([@Price],
// [[#This Row],Qty] as XlsxWriter writes it, [Qty]) is the table's its cell
// is in.
var structuredRE = regexp.MustCompile(`([\p{L}_][\p{L}\p{N}_.]*)?\[((?:[^\[\]]|\[[^\[\]]*\])*)\]`)

var quotedMark = regexp.MustCompile(`'[\[\]#'@]`)

// structured reads the references by table and column of a formula (the forms
// the fuzzer types, and the file holds). own is the table its cell is in:
// without it, a reference that names no table is left out.
func structured(f string, own ...string) []structRef {
	var out []structRef
	// A column's own brackets, # and ' are written with a ' before them: they are
	// put out of the way, and back.
	hidden := quotedMark.ReplaceAllStringFunc(f, func(m string) string { return "\x01" + string(rune(2+strings.IndexByte("[]#'@", m[1]))) })
	shown := strings.NewReplacer("\x01\x02", "[", "\x01\x03", "]", "\x01\x04", "#", "\x01\x05", "'", "\x01\x06", "@")
	for _, m := range structuredRE.FindAllStringSubmatchIndex(hidden, -1) {
		r := structRef{start: m[0], end: m[1]}
		switch {
		case m[2] >= 0:
			r.table = f[m[2]:m[3]]
		case len(own) > 0 && own[0] != "":
			r.table, r.bare = own[0], true
		default:
			continue
		}
		inner := hidden[m[4]:m[5]]
		if strings.HasPrefix(inner, "@") {
			r.thisRow, inner = true, inner[1:]
		}
		if !strings.Contains(inner, "[") {
			inner = "[" + inner + "]"
		}
		// Items in brackets, or bare between commas and colons.
		for inner != "" {
			item := ""
			if inner[0] == '[' {
				item, inner, _ = strings.Cut(inner[1:], "]")
			} else if i := strings.IndexAny(inner, ",:"); i == 0 {
				inner = inner[1:]
				continue
			} else if i > 0 {
				item, inner = inner[:i], inner[i:]
			} else {
				item, inner = inner, ""
			}
			switch item = strings.TrimSpace(item); {
			case strings.EqualFold(item, "#This Row"):
				r.thisRow = true
			case item != "" && item[0] != '#':
				r.columns = append(r.columns, unescapedColumn(shown.Replace(item)))
			case item != "":
				r.item = strings.ToLower(item)
			}
		}
		out = append(out, r)
	}
	return out
}

// unstructured is a formula's text without its references by table name, whose
// columns' names (Q1) would read as cells.
func unstructured(f, own string) string {
	if !strings.Contains(f, "[") {
		return f
	}
	for _, g := range slices.Backward(structured(f, own)) {
		f = f[:g.start] + "0" + f[g.end:]
	}
	return f
}

// tableAt is an Excel table of the workbook after the edit.
type tableAt struct {
	sheet string
	grid.NamedTable
}

func tablesAt(wb *grid.Workbook) []tableAt {
	var out []tableAt
	for _, s := range wb.Sheets {
		for _, t := range s.Tables {
			out = append(out, tableAt{strings.ToLower(s.Name), t})
		}
	}
	return out
}

// structuredReads are the columns of tables a formula reads.
func structuredReads(f, own string, tables []tableAt) []readRange {
	var out []readRange
	if !strings.Contains(f, "[") {
		return nil
	}
	for _, g := range structured(f, own) {
		for _, t := range tables {
			if !strings.EqualFold(t.Name, g.table) {
				continue
			}
			if g.item != "" && g.item != "#data" || len(g.columns) == 0 {
				out = append(out, readRange{t.sheet, t.Range})
			}
			for _, c := range g.columns {
				if i := slices.IndexFunc(t.Columns, func(n string) bool { return strings.EqualFold(n, c) }); i >= 0 {
					col := t.Range.C1 + i
					out = append(out, readRange{t.sheet, grid.Range{R1: t.Range.R1 + 1, C1: col, R2: t.Range.R2 - t.Totals, C2: col}})
				}
			}
		}
	}
	return out
}

// qualified is a formula typed in a table as the file holds it: [@Price] is
// Sales[[#This Row],[Price]].
func qualified(f, table string) string {
	return thisRowRE.ReplaceAllStringFunc(f, func(s string) string {
		return table + "[[#This Row],[" + strings.Trim(s, "[@]") + "]]"
	})
}

var thisRowRE = regexp.MustCompile(`\[@(?:\[[^\[\]]+\]|[^\[\]]+)\]`)

// relative is a formula as each cell it is filled over has it: its relative
// references by how far they are from its cell.
func relative(f string, row, col int) string {
	var b strings.Builder
	at := 0
	f = strings.ReplaceAll(f, " ", "")
	for _, r := range refsOf(f) {
		b.WriteString(f[at:r.start])
		at = r.end
		if r.bad {
			b.WriteString("#REF!")
			continue
		}
		b.WriteString(r.sheet + "!")
		for i, e := range []refEnd{r.a, r.b}[:1+btoi(r.rng)] {
			if i > 0 {
				b.WriteByte(':')
			}
			if e.rAbs {
				fmt.Fprintf(&b, "R%d", e.r)
			} else {
				fmt.Fprintf(&b, "R[%d]", e.r-row)
			}
			if e.cAbs {
				fmt.Fprintf(&b, "C%d", e.c)
			} else {
				fmt.Fprintf(&b, "C[%d]", e.c-col)
			}
		}
	}
	return strings.ToLower(b.String() + f[at:])
}

// inTable is the table (before the edit) a cell was in, "" for none.
func (rc *reach) inTable(o origin) string {
	if s := rc.sheets[o.sheet]; s != nil {
		for _, t := range s.Tables {
			if t.Range.Contains(o.r, o.c) {
				return t.Name
			}
		}
	}
	return ""
}

// readsCut tells whether a formula reads, by name, a table that lost rows:
// its text stays, and its value may not.
func (rc *reach) readsCut(f, own string) bool {
	return slices.ContainsFunc(structured(f, own), func(g structRef) bool {
		t := rc.tableOf(g.table)
		return t != nil && (t.cut && !g.thisRow || t.resized)
	})
}

func btoi(b bool) int {
	if b {
		return 1
	}
	return 0
}

// finish lets the tables take in what the edit typed beside and below them,
// as they do when the workbook is saved (a batch's lines did it as each
// ended: settle). The cells typed are read from the file saved: that they hold
// what was typed, other invariants say.
func (m *model) finish(got *grid.Workbook) {
	rc := m.r
	if rc == nil || rc.done || m.why != "" {
		return
	}
	rc.done = true
	for _, s := range got.Sheets {
		k := strings.ToLower(s.Name)
		if len(rc.typed[k]) == 0 && !slices.ContainsFunc(rc.tables, func(t *table) bool { return t.vague && t.sheet == k }) {
			continue
		}
		m.takeIn(k, func(r, c int) content { cl := s.Get(r, c); return contentOf(&cl) }, func(row grid.Range) bool {
			return slices.ContainsFunc(s.Spills, func(a grid.Range) bool { return a.Rows()*a.Cols() > 1 && !a.Intersect(row).Empty() })
		}, s)
	}
	for _, s := range got.Sheets {
		for _, a := range s.Tables {
			if t := rc.tableNow(a.Name); t != nil {
				t.nowNames = a.Columns
			}
		}
	}
}

// takeIn lets the tables of a sheet take in what was typed beside and below
// them. at is what a cell holds, spills whether a dynamic array may reach a
// row, and saved the sheet as the edit saved it, nil while a batch goes on:
// what the model cannot tell it reads there.
func (m *model) takeIn(k string, at func(r, c int) content, spills func(row grid.Range) bool, saved *grid.Sheet) {
	rc := m.r
	var on []*table
	for _, t := range rc.tables {
		if t.sheet == k {
			on = append(on, t)
		}
	}
	file := func(t *table) *grid.NamedTable {
		if saved != nil {
			for i := range saved.Tables {
				if strings.EqualFold(saved.Tables[i].Name, t.name) {
					return &saved.Tables[i]
				}
			}
		}
		return nil
	}
	for _, t := range on {
		n, sure := rc.beside(at, k, t)
		for _, o := range on {
			if o != t && !o.rg.Intersect(grid.Range{R1: t.rg.R1, C1: t.rg.C2 + 1, R2: t.rg.R2, C2: t.rg.C2 + n}).Empty() {
				n = 0
			}
		}
		if t.vague || rc.vague || !sure {
			t.vague = true
			n = 0
			if a := file(t); a != nil {
				n = max(0, a.Range.C2-t.rg.C2)
			}
		}
		for range n {
			t.cols = append(t.cols, tableCol{fresh: true, since: len(rc.xforms)})
		}
		t.rg.C2 += n
	}
	for _, t := range on {
		n, sure := rc.below(at, spills, k, t)
		if t.vague || rc.vague || !sure {
			t.vague = true
			n = 0
			if a := file(t); a != nil {
				n = max(0, a.Range.R2-t.rg.R2)
			}
		}
		if n == 0 {
			continue
		}
		last := t.rg.R2
		m.looks.grow(k, t.rg, n, func(r, c int) bool {
			had := rc.held(k, [2]int{r, c})
			return len(rc.xforms) == rc.opened && !had.empty() && !had.unsure
		})
		rc.xforms = append(rc.xforms, xform{kind: 'g', sheet: k, r1: t.rg.R1 + 1, at: last, n: n, c1: t.rg.C1, c2: t.rg.C2})
		t.rg.R2 += n
		m.fillCalc(k, last+1, n)
	}
}

// below is how many rows typed below a table join it; sure is false when a
// dynamic array lands there (whether it has when the table looks is not
// known), or a cell's being empty before was not.
func (rc *reach) below(at func(r, c int) content, spills func(row grid.Range) bool, k string, t *table) (n int, sure bool) {
	if t.totals > 0 {
		return 0, true
	}
	for r := t.rg.R2 + 1; ; r++ {
		row := grid.Range{R1: r, C1: t.rg.C1, R2: r, C2: t.rg.C2}
		value, typed := false, false
		sure = true
		for c := t.rg.C1; c <= t.rg.C2; c++ {
			p := [2]int{r, c}
			if !rc.typed[k][p] {
				if had, ok := rc.now[k][p]; ok {
					return n, !had.unsure && !had.spill || !rc.typedRow(k, row)
				}
				continue
			}
			typed = true
			sure = sure && !rc.doubt[k][p]
			switch cl := at(r, c); {
			case cl.formula != "":
				if t.total(cl.formula, k, r) {
					return n, sure
				}
			case !cl.empty():
				value = true
			}
		}
		if !typed {
			return n, true
		}
		if spills(row) {
			return n, false
		}
		if !value || !sure {
			return n, sure
		}
		n++
	}
}

// typedRow tells whether anything was typed in a row's cells.
func (rc *reach) typedRow(k string, row grid.Range) bool {
	for c := row.C1; c <= row.C2; c++ {
		if rc.typed[k][[2]int{row.R1, c}] {
			return true
		}
	}
	return false
}

// total tells whether a formula in row r, below a table, reads one of its
// columns whole.
func (t *table) total(f, k string, r int) bool {
	for _, u := range refsOf(f) {
		rg := u.span()
		if !u.bad && (u.sheet == "" || u.sheet == k) && rg.R1 <= t.rg.R1+1 && rg.R2 >= t.rg.R2 && rg.R2 < r && rg.C1 >= t.rg.C1 && rg.C2 <= t.rg.C2 {
			return true
		}
	}
	for _, g := range structured(f) {
		if strings.EqualFold(g.table, t.name) && !g.thisRow && (g.item == "" || len(g.columns) > 0) {
			return true
		}
	}
	return false
}

// beside is how many headers typed right of a table's add a column; sure is
// false when a cell's being empty before was not known.
func (rc *reach) beside(at func(r, c int) content, k string, t *table) (n int, sure bool) {
	for c := t.rg.C2 + 1; ; c++ {
		p := [2]int{t.rg.R1, c}
		h := at(t.rg.R1, c)
		if !rc.typed[k][p] || h.formula != "" || h.kind != grid.Text || strings.TrimSpace(h.text) == "" {
			return n, true
		}
		if rc.doubt[k][p] {
			return n, false
		}
		for r := t.rg.R1 + 1; r <= t.rg.R2; r++ {
			p := [2]int{r, c}
			if had, ok := rc.now[k][p]; rc.doubt[k][p] || ok && !rc.typed[k][p] {
				return n, !rc.doubt[k][p] && !had.unsure
			}
		}
		n++
	}
}

// typedValue is what a set or write types, as the command reads it.
func typedValue(text string) (v input.Value, empty bool) {
	v = input.Parse(text, false)
	return v, v.IsEmpty()
}

// checkFilled judges the cells the edit's own rules fill, and that the other
// cells of the lines it inserts hold nothing.
func (rc *reach) checkFilled(now map[string]*grid.Sheet, arrays map[string][]grid.Range, name func(k string, p [2]int) string) string {
	var ks []string
	for k := range now {
		ks = append(ks, k)
	}
	sort.Strings(ks)
	for _, k := range ks {
		s := now[k]
		var ps [][2]int
		for p := range rc.filled[k] {
			ps = append(ps, p)
		}
		sort.Slice(ps, func(i, j int) bool { return ps[i][0] < ps[j][0] || ps[i][0] == ps[j][0] && ps[i][1] < ps[j][1] })
		for _, p := range ps {
			got := s.Get(p[0], p[1])
			// The column's other rows say what its formula is, else the table.
			var want []string
			for _, t := range rc.tables {
				if t.sheet != k || !t.rg.Contains(p[0], p[1]) {
					continue
				}
				for r := t.rg.R1 + 1; r <= t.rg.R2-t.totals; r++ {
					if f := s.Get(r, p[1]).Formula; f != "" && !rc.filled[k][[2]int{r, p[1]}] {
						want = append(want, relative(f, r, p[1]))
					}
				}
				i := p[1] - t.rg.C1
				if saved := s.TableAt(t.rg); saved != nil && i < len(saved.Calculated) && saved.Calculated[i] != "" {
					// The table's own, held to be right by itself: written for its
					// first row, it goes on from there, whatever the others read now.
					want = append(want, relative(saved.Calculated[i], t.rg.R1+1, p[1]))
				}
				if c := t.cols[i]; c.fresh && c.calc != "" {
					// A column the edit made: it was given its formula, whatever
					// a later line typed over it.
					calc := rc.rewordedAs(c.calc, t.home, true, t.was.Name)
					f, _ := rc.shiftedAs(t.rewrites(rc.xforms, c.since), calc, calc, k, k, func(string) string { return s.Name })
					want = append(want, relative(f, t.rg.R1+1, p[1]))
				} else if len(want) == 0 {
					want = append(want, relative(got.Formula, p[0], p[1])) // nothing to hold it against
				}
			}
			for _, b := range rc.blocks[k] {
				for r := b.R1; r <= b.R2 && b.C1 <= p[1] && p[1] <= b.C2; r++ {
					if f := s.Get(r, p[1]).Formula; f != "" && !rc.filled[k][[2]int{r, p[1]}] {
						want = append(want, relative(f, r, p[1]))
					}
				}
			}
			if f := relative(got.Formula, p[0], p[1]); !slices.Contains(want, f) {
				return fmt.Sprintf("%s: the row's calculated column fills it with its formula, and it holds %s, not as the column's other rows do", name(k, p), describe(got))
			}
		}
		for _, rg := range rc.fresh[k] {
			msg := ""
			s.Each(rg.Intersect(s.Used()), func(r, c int, cl *grid.Cell) {
				p := [2]int{r, c}
				if _, held := rc.now[k][p]; msg != "" || cl.IsEmpty() || held || rc.hits(k, grid.Range{R1: r, C1: c, R2: r, C2: c}) {
					return
				}
				for _, t := range rc.tables {
					if t.sheet == k && t.rg.R1 == r && t.rg.C1 <= c && c <= t.rg.C2 {
						return // a table's new column's header
					}
				}
				for _, a := range arrays[k] {
					if a.Contains(r, c) {
						return
					}
				}
				msg = fmt.Sprintf("%s: the edit inserted it, and it holds %s (a new line is empty)", name(k, p), describe(*cl))
			})
			if msg != "" {
				return msg
			}
		}
	}
	return ""
}

var ownName = regexp.MustCompile(`^Column[0-9]+$`)

// checkTables judges the Excel tables of the workbook after the edit against
// the model's.
func (rc *reach) checkTables(now map[string]*grid.Sheet, display func(string) string) string {
	seen := map[string]bool{}
	for _, t := range rc.tables {
		s := now[t.sheet]
		seen[strings.ToLower(t.name)] = true
		if s == nil || rc.copies[t.sheet] {
			continue
		}
		was := fmt.Sprintf("table %s at %s", t.was.Name, t.was.Range)
		gives := fmt.Sprintf("table %s at %s", t.name, t.rg)
		bad := func(f string, a ...any) string {
			return fmt.Sprintf("%s: outside the edit's reach, the %s is not there as it was: the edit's shifts give the %s, and the sheet holds %s", display(t.sheet), was, gives, fmt.Sprintf(f, a...))
		}
		i := slices.IndexFunc(s.Tables, func(a grid.NamedTable) bool { return a.Name == t.name })
		if i < 0 {
			for _, a := range s.Tables {
				if a.Range == t.rg {
					return bad("table %s at %s", a.Name, a.Range)
				}
			}
			return bad("nothing of its name")
		}
		a := s.Tables[i]
		switch {
		case a.Range != t.rg:
			return bad("table %s at %s", a.Name, a.Range)
		case a.Totals != t.totals || a.Filter != t.was.Filter:
			return bad("it with totals=%d filter=%v (they were %d and %v)", a.Totals, a.Filter, t.totals, t.was.Filter)
		case len(a.Columns) != len(t.cols):
			return bad("it with %d columns, %q, where it has %d", len(a.Columns), a.Columns, len(t.cols))
		}
		for j, c := range t.cols {
			at := grid.Range{R1: t.rg.R1, C1: t.rg.C1 + j, R2: t.rg.R1, C2: t.rg.C1 + j}
			switch typed := rc.hits(t.sheet, at); {
			case typed, c.free: // it follows its header, which the table invariant judges
			case c.fresh && !c.named && !ownName.MatchString(a.Columns[j]):
				return bad("it with the new column named %q, not Column and a number", a.Columns[j])
			case (!c.fresh || c.named) && a.Columns[j] != c.name && !numbered(a.Columns, j, c.name):
				return bad("it with the column %q named %q", c.name, a.Columns[j])
			}
			calc := ""
			if j < len(a.Calculated) {
				calc = a.Calculated[j]
			}
			if (c.calc == "") != (calc == "") {
				return bad("it with the column %q calculated by %q, not %q", a.Columns[j], calc, c.calc)
			}
			if c.calc == "" || c.calcFree {
				continue
			}
			since := 0
			if c.fresh {
				since = c.since
			}
			if want, ok := rc.shiftedAs(t.rewrites(rc.xforms, since), rc.rewordedAs(c.calc, t.home, c.fresh, t.was.Name), calc, t.home, t.sheet, display); !ok {
				return bad("it with the column %q calculated by =%s, where the shifts give =%s", a.Columns[j], calc, want)
			}
		}
	}
	for k, s := range now {
		for _, a := range s.Tables {
			if !seen[strings.ToLower(a.Name)] && !rc.copies[k] {
				return fmt.Sprintf("%s: outside the edit's reach, the edit made a table %s at %s it does not name", display(k), a.Name, a.Range)
			}
		}
	}
	return ""
}
