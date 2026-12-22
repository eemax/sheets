package fuzz

import (
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"math/rand/v2"
	"os"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
)

// Edits of Excel tables as a whole (sheets table add, resize, rename, total and
// remove), of groups of rows and columns (outline.go), and copies of sheets
// that hold a table: the sequences that make them, and their model for the reach
// invariant, as desktop Excel does them (internal/cli/testdata/excel-edits/cases,
// table-*, sheet-copy-table*).
//
//   - add reaches the header cells that are no text of their own (empty, a
//     number, a name there twice), the merges it touches, which it takes in and
//     unmerges, and with --total the row it puts in below; --no-header and a
//     header alone put a row in too. A row put in moves the cells below down, in
//     the table's columns alone (xform 'b' without cols), as whole rows would.
//   - rename changes the name where formulas say it, and nothing else.
//   - remove turns references by name into the cells they stand for; no value
//     changes, and of a look only the font, fill and borders the table's style
//     gave.
//   - resize names new columns, fills calculated columns in new rows, moves the
//     total row and what reads it, gives #REF! for columns left out, and has
//     ranges over all of a column end where it ends, those of names, charts and
//     rules on its sheet too. The cells left out stay as they are.
//   - total puts its row in or takes it out.
//   - A sheet copied holds what the sheet did, its formulas naming the copy and
//     its own tables, which are named as Excel names them.

// MadeFrom is the first index, in a run, of the sequences that make these edits.
// They are structure sequences with more classes, on the same workbooks: the
// ones below it make the edits they always made.
const MadeFrom = 70000

func making(seed uint64) bool { return seed%100000 >= MadeFrom }

// MadeClasses are the edit classes of those sequences alone.
var MadeClasses = []struct {
	Name   string
	Weight int
}{
	{"table-add", 26}, {"table-resize", 18}, {"table-rename", 14}, {"table-total", 16}, {"table-remove", 9},
	{"group", 6}, {"ungroup", 22}, {"fold", 14}, {"unfold", 18},
}

func isMade(class string) bool {
	return slices.ContainsFunc(MadeClasses, func(c struct {
		Name   string
		Weight int
	}) bool {
		return c.Name == class
	})
}

// Names for tables; the last are ones Excel does not take, or may be taken.
var (
	tableNames    = []string{"Stock", "Orders", "Sales2026", "T_1", "Köp", "Net.Sum", "m", "Plan"}
	badTableNames = []string{"B12", "two words", "R1C1", "Rate", "Units", "c"}
)

func (g *gen) tableName() string {
	if g.chance(0.08) {
		return pick(g, badTableNames)
	}
	return pick(g, tableNames)
}

// moreCopies adds to the weight of sheet copies, of sheets that hold a table.
var moreCopies = []struct {
	Name   string
	Weight int
}{{"sheet-copy", 7}, {"do", 6}}

// generateMade makes an edit of a sequence from MadeFrom on.
func generateMade(rng *rand.Rand, wb *grid.Workbook) Edit {
	cp := *wb
	cp.Sheets = slices.Clone(wb.Sheets)
	return generateFrom(&gen{rng: rng, wb: &cp, stream: streamable(wb), struc: true, makes: true})
}

// tableSheet picks a sheet that holds a table, for the sequences of this file.
func (g *gen) tableSheet() (*grid.Sheet, *grid.NamedTable) {
	if !g.makes || !g.chance(0.8) {
		return nil, nil
	}
	return g.pickTable()
}

// madeEdit makes an edit of one of MadeClasses.
func (g *gen) madeEdit(e *Edit) {
	if !strings.HasPrefix(e.Class, "table-") {
		g.lineEdit(e)
		return
	}
	verb := strings.TrimPrefix(e.Class, "table-")
	s, t := g.pickTable()
	if t == nil || verb == "add" {
		e.Class = "table-add"
		e.Args = append([]string{"table", "add", FileArg}, g.tableOver()...)
		return
	}
	e.Args = []string{"table", verb, FileArg, t.Name}
	switch verb {
	case "rename":
		e.Args = append(e.Args, g.tableName())
	case "resize":
		r := t.Range
		for range 1 + g.rng.IntN(2) {
			switch g.rng.IntN(7) {
			case 0, 1:
				r.R2 += 1 + g.rng.IntN(3)
			case 2:
				r.R2 -= 1 + g.rng.IntN(2)
			case 3, 4:
				r.C2 += 1 + g.rng.IntN(2)
			case 5:
				r.C2 = max(r.C1, r.C2-1)
			default:
				if g.chance(0.5) {
					r.C1 = min(r.C1+1, r.C2)
				} else {
					r.C1 = max(1, r.C1-1)
				}
			}
		}
		if g.chance(0.05) {
			r.R1++ // Excel keeps the header where it is
		}
		at := r.String()
		if g.chance(0.3) {
			at = ref(s, r)
		}
		e.Args = append(e.Args, at)
	case "total":
		if t.Totals > 0 && g.chance(0.6) {
			e.Args = append(e.Args, "--off")
			return
		}
		if t.Totals > 0 || g.chance(0.5) {
			for range 1 + g.rng.IntN(2) {
				if c := pick(g, t.Columns); strings.TrimSpace(c) != "" {
					e.Args = append(e.Args, c+"="+pick(g, []string{"sum", "average", "count", "countNums", "max", "min", "none"}))
				}
			}
		}
	}
}

// tableOver picks what a new table is made of: most often a block of the sheet,
// or some of its columns, that a table can take in.
func (g *gen) tableOver() []string {
	s := g.sheet()
	rc := newReach(g.wb)
	var spots []grid.Range
	found, _ := rc.tablesOn(strings.ToLower(s.Name))
	fits := func(r grid.Range) bool {
		for _, a := range slices.Concat(s.Spills, s.Arrays) {
			if a.Rows()*a.Cols() > 1 && !a.Intersect(r).Empty() {
				return false
			}
		}
		return s.TableAt(r) == nil && (s.Filter.R1 == 0 || s.Filter == r || s.Filter.Intersect(r).Empty())
	}
	for _, b := range found {
		if b.excel != nil {
			continue
		}
		for c1 := b.rg.C1; c1 <= b.rg.C2; c1++ {
			for c2 := c1; c2 <= min(b.rg.C2, c1+8); c2++ {
				if r := (grid.Range{R1: b.rg.R1, C1: c1, R2: b.rg.R2, C2: c2}); fits(r) && r.Cols() > 1 {
					spots = append(spots, r)
				}
			}
		}
	}
	r := g.area(s)
	r.R2 += 1 + g.rng.IntN(3)
	if len(spots) > 0 && g.chance(0.8) {
		r = pick(g, spots)
		if g.chance(0.2) {
			r.R2 = max(r.R1, r.R2-g.rng.IntN(4))
		}
	}
	args := []string{ref(s, r)}
	if g.chance(0.05) {
		args[0] = s.Name // its one block of data
	}
	if g.chance(0.6) {
		args = append(args, "--name", g.tableName())
	}
	if g.chance(0.35) {
		args = append(args, "--total")
	}
	if g.chance(0.12) {
		args = append(args, "--no-header")
	}
	if g.chance(0.4) {
		args = append(args, "--style", pick(g, []string{"none", "medium9", "light1", "TableStyleLight16", "dark3", "medium15"}))
	}
	return args
}

// makeAndUse is a batch that makes a table and goes on with it, each line on
// what the one before left.
func (g *gen) makeAndUse() string {
	args := slices.DeleteFunc(g.tableOver(), func(a string) bool { return a == "--no-header" })
	name := "Batch"
	if i := slices.Index(args, "--name"); i > 0 {
		args = slices.Delete(args, i, i+2)
	}
	lines := []string{quoted(append([]string{"table", "add"}, append(args, "--name", name)...))}
	p, err := grid.ParseRef(args[0], func(n string) bool { return g.wb.Sheet(n) != nil })
	for range 1 + g.rng.IntN(3) {
		w := []string{"table", "total", name}
		switch g.rng.IntN(7) {
		case 0:
			w = append(w, "--off")
		case 1:
		case 2:
			to := g.tableName()
			w = []string{"table", "rename", name, to}
			name = to
		case 3:
			w = []string{"cols", "insert", name + "[Fresh]"}
		case 4:
			w = []string{"table", "remove", name}
		case 5:
			if err == nil && p.Range != nil {
				r := *p.Range
				r.R2 += 1 + g.rng.IntN(2)
				w = []string{"table", "resize", name, r.String()}
			}
		default:
			if s := g.wb.Sheet(p.Sheet); err == nil && p.Range != nil && s != nil {
				w = []string{"rows", pick(g, []string{"insert", "group", "delete"}), fmt.Sprintf("%s!%d", s.Name, p.Range.R1+1)}
			}
		}
		lines = append(lines, quoted(w))
	}
	return strings.Join(lines, "\n") + "\n"
}

func quoted(w []string) string {
	out := make([]string, len(w))
	for i, a := range w {
		out[i] = words.Quote(a)
	}
	return strings.Join(out, " ")
}

// tableFormula is a formula naming a table by one of its parts, "" when there
// is none.
func (g *gen) tableFormula(row int) string {
	_, t := g.pickTable()
	if t == nil {
		return ""
	}
	c := pick(g, t.Columns)
	if !plainColumn.MatchString(c) {
		return ""
	}
	return g.fill(pick(g, []string{`SUM({t}[{c}])`, `ROWS({t}[#All])`, `COUNTA({t}[[#Totals],[{c}]])`, `COUNTA({t}[[#Headers],[{c}]])`, `ROWS({t}[[#Data],[{c}]])`}),
		row, map[string]string{"{t}": t.Name, "{c}": c})
}

// The model.

// made is what an edit does to tables as a whole, and to what it folds.
type made struct {
	goneTables []*table
	// unmerged are where tables made unmerged cells, by sheet, where they stand
	// now; tookFilter the sheets whose filter is a table's now.
	unmerged   map[string][]grid.Range
	tookFilter map[string]bool
	// folded are the sheets rows were folded or shown on: what leaves out
	// hidden rows may come to something else.
	folded map[string]bool
	// open are the cells of total rows made: what they hold is read from the
	// file, and held against sums.
	open map[string]map[[2]int]bool
	sums []sum
	// bands are those of columns whose cells moved up or down, by sheet: a
	// range that reaches over other columns too stays, and reads other cells.
	bands map[string][]grid.Range
	copy  [2]string // the sheet a whole edit copied, and its copy
	// row is the row of the formula being reworded, left the table a resize
	// took its cell out of.
	row  int
	left *table
}

// sum is what a cell of a total row made is to hold: one of want, "" nothing.
type sum struct {
	t    *table
	col  int
	want []string
}

func newMade() made {
	return made{unmerged: map[string][]grid.Range{}, tookFilter: map[string]bool{}, folded: map[string]bool{}, open: map[string]map[[2]int]bool{}, bands: map[string][]grid.Range{}}
}

func (d *made) rename(from, to string) {
	d.unmerged[to], d.tookFilter[to], d.folded[to], d.bands[to] = d.unmerged[from], d.tookFilter[from], d.folded[from], d.bands[from]
	delete(d.unmerged, from)
	delete(d.tookFilter, from)
	delete(d.folded, from)
	delete(d.bands, from)
}

// tableNow is a table by the name it has now.
func (rc *reach) tableNow(name string) *table {
	if rc != nil {
		for _, t := range rc.tables {
			if strings.EqualFold(t.name, name) {
				return t
			}
		}
	}
	return nil
}

// ownNow is the name now of the table a cell was in before the edit.
func (rc *reach) ownNow(o origin) string {
	was := rc.inTable(o)
	if was == "" {
		return ""
	}
	if t := rc.tableOf(was); t != nil {
		return t.name
	}
	return was
}

// usesNewTable tells whether a formula from before the edit named a table that
// was not there, and is now.
func (rc *reach) usesNewTable(f string) bool {
	return strings.Contains(f, "[") && slices.ContainsFunc(structured(f), func(g structRef) bool {
		return rc.tableNow(g.table) != nil && !slices.ContainsFunc(slices.Concat(rc.tables, rc.goneTables), func(t *table) bool {
			return !t.fresh && strings.EqualFold(t.was.Name, g.table)
		})
	})
}

// readsBeside tells whether a range reaches over cells that moved up or down
// and over ones beside them that stayed.
func (rc *reach) readsBeside(in readRange) bool {
	return slices.ContainsFunc(rc.bands[in.sheet], func(b grid.Range) bool {
		return !b.Intersect(in.rg).Empty() && (in.rg.C1 < b.C1 || in.rg.C2 > b.C2 || in.rg.R2 == grid.MaxRows)
	})
}

// inCells is what a reference to a table made a range again stands for: its
// cells before the edit, which the edit's shifts then move.
func (rc *reach) inCells(t *table, g structRef) string {
	r := t.was.Range
	data := grid.Range{R1: r.R1 + 1, C1: r.C1, R2: r.R2 - t.was.Totals, C2: r.C2}
	if len(g.columns) > 0 {
		at := func(name string) int {
			return slices.IndexFunc(t.was.Columns, func(c string) bool { return strings.EqualFold(c, name) })
		}
		data.C1, data.C2 = r.C1+at(g.columns[0]), r.C1+at(g.columns[len(g.columns)-1])
	}
	fix := "$"
	switch {
	case g.thisRow:
		if rc.row < data.R1 || rc.row > data.R2 {
			return "#VALUE!"
		}
		data.R1, data.R2, fix = rc.row, rc.row, ""
	case g.item == "#all":
		data.R1, data.R2 = r.R1, r.R2
	case g.item == "#headers":
		data.R1, data.R2 = r.R1, r.R1
	case g.item == "#totals":
		if t.was.Totals == 0 {
			return "#REF!"
		}
		data.R1, data.R2 = r.R2, r.R2
	}
	out := grid.QuoteSheet(rc.sheets[t.home].Name) + "!$" + grid.ColName(data.C1) + fix + strconv.Itoa(data.R1)
	if data.R1 != data.R2 || data.C1 != data.C2 {
		out += ":$" + grid.ColName(data.C2) + fix + strconv.Itoa(data.R2)
	}
	return out
}

// band puts a row of cells in before row at, in columns c1..c2 of a sheet (n is
// 1), or takes it out (0): the cells below move, with all that refers to them.
func (m *model) band(k string, c1, c2, at, n int) {
	rc := m.r
	area := grid.Range{R1: at, C1: c1, R2: grid.MaxRows, C2: c2}
	x := xform{kind: 'b', sheet: k, at: at, end: at, n: n, c1: c1, c2: c2}
	rc.xforms = append(rc.xforms, x)
	move := func(p [2]int) ([2]int, bool) {
		if p[1] < c1 || p[1] > c2 {
			return p, true
		}
		q, ok := shiftLine(p[0], at, at, n)
		return [2]int{q, p[1]}, ok
	}
	m.touch(k)
	m.sheets[k] = moved(m.sheets[k], move)
	rc.shiftSets(k, move)
	rc.at[k], rc.kept[k] = moved(rc.at[k], move), moved(rc.kept[k], move)
	for _, list := range []map[string][]grid.Range{rc.rects, rc.solid, rc.fresh, rc.vacated, rc.stirred, rc.unmerged} {
		var out []grid.Range
		for _, rg := range list[k] {
			in := rg.Intersect(area)
			if in.Empty() {
				out = append(out, rg)
				continue
			}
			out = append(out, without(rg, area)...)
			if lo, hi, ok := shiftSpan(in.R1, in.R2, at, at, n); ok {
				in.R1, in.R2 = lo, min(hi, grid.MaxRows)
				out = append(out, in)
			}
		}
		list[k] = out
	}
	rc.bands[k] = append(rc.bands[k], area)
	for _, t := range rc.tables {
		if t.sheet == k && within(t.rg, area) {
			t.rg.R1, t.rg.R2, _ = shiftSpan(t.rg.R1, t.rg.R2, at, at, n)
		}
	}
	m.looks.band(k, c1, c2, at, n)
}

// band moves the looks with the cells; a row put in has one the model does not
// say.
func (l *looks) band(k string, c1, c2, at, n int) {
	if l == nil {
		return
	}
	s := l.sheet(k)
	l.moved[k] = true
	last := s.r2
	for c := c1; c <= c2; c++ {
		if n == 0 {
			for r := at; r < last; r++ {
				s.put(r, c, s.at(r+1, c))
			}
			s.put(max(last, at), c, lookOf{unsure: true})
			continue
		}
		for r := last; r >= at; r-- {
			s.put(r+1, c, s.at(r, c))
		}
		s.put(at, c, lookOf{unsure: true})
	}
}

// tableCommand models `table …`.
func (m *model) tableCommand(w []string) {
	rc := m.r
	if rc == nil || len(w) < 3 {
		m.why = fmt.Sprintf("table: %v", w)
		return
	}
	var args []string
	flags := map[string]string{}
	for i := 2; i < len(w); i++ {
		switch w[i] {
		case "--name", "--style":
			if i++; i < len(w) {
				flags[w[i-1]] = w[i]
			}
		case "--total", "--no-header", "--off":
			flags[w[i]] = "on"
		default:
			args = append(args, w[i])
		}
	}
	if w[1] == "add" {
		m.tableAdd(args[0], flags)
		return
	}
	t := rc.tableNow(args[0])
	if t == nil {
		m.why = "table: no table " + args[0]
		return
	}
	if t.vague {
		m.why = "table: what " + t.name + " covers is not known"
		return
	}
	switch w[1] {
	case "rename":
		delete(m.tables, strings.ToLower(t.name))
		t.name = args[1]
		m.tables[strings.ToLower(t.name)] = t.sheet
	case "remove":
		m.tableRemove(t)
	case "resize":
		i := strings.LastIndex(args[1], "!")
		r, err := grid.ParseRange(args[1][i+1:])
		if err != nil {
			m.why = "table resize: " + err.Error()
			return
		}
		m.tableResize(t, r)
	case "total":
		m.tableTotal(t, flags["--off"] == "", args[1:])
	default:
		m.why = "table " + w[1]
	}
}

// makeText says a header cell that was no text of its own is one now.
func (m *model) makeText(t *table, i int) {
	rc, p := m.r, [2]int{t.rg.R1, t.rg.C1 + i}
	h := rc.holds(t.sheet, p)
	c := &t.cols[i]
	c.name, c.now, c.named = h.text, h.text, true
	same := slices.ContainsFunc(t.cols[:i], func(o tableCol) bool { return strings.EqualFold(o.now, h.text) })
	if h.kind == grid.Text && h.formula == "" && !h.unsure && !h.spill && strings.TrimSpace(h.text) != "" && headerText(h.text) == h.text && !same {
		return
	}
	c.name, c.now, c.free = "", "", true
	at := grid.Range{R1: p[0], C1: p[1], R2: p[0], C2: p[1]}
	rc.touchContents(t.sheet, at, true)
	m.looks.unsay(t.sheet, at)
	m.put(t.sheet, p[0], p[1], false, "")
	rc.hold(t.sheet, p, content{kind: grid.Text, unsure: true})
}

func (m *model) tableAdd(spec string, flags map[string]string) {
	rc := m.r
	k, r, err := m.target(spec, "")
	if err != nil || !bounded(r) || r.Rows()*r.Cols() == 1 {
		m.why = "table add: the block of data " + spec + " stands for is not modelled"
		return
	}
	// Merged cells it touches come in whole, and are unmerged.
	for grown := true; grown; {
		grown = false
		for _, s := range rc.before.Sheets {
			for _, mg := range s.Merges {
				on, ps := rc.place(strings.ToLower(s.Name), object{kind: "merge", rg: mg, vanishes: true})
				for _, p := range ps {
					if on == k && !p.rg.Intersect(r).Empty() && !within(p.rg, r) && !overlaps(rc.unmerged[k], p.rg) {
						r, grown = r.Union(p.rg), true
					}
				}
			}
		}
	}
	t := &table{fresh: true, sheet: k, home: k, name: flags["--name"], was: grid.NamedTable{Filter: true}}
	for n := 1; t.name == ""; n++ {
		name := "Table" + strconv.Itoa(n)
		if !rc.nameTaken(name) {
			t.name = name
		}
	}
	t.was.Name = t.name
	switch {
	case flags["--no-header"] != "":
		m.band(k, r.C1, r.C2, r.R1, 1)
		r.R2++
	case r.Rows() == 1:
		r.R2++
		m.band(k, r.C1, r.C2, r.R2, 1)
	}
	t.rg = r
	rc.unmerged[k] = append(rc.unmerged[k], r)
	for _, s := range rc.before.Sheets {
		if on, ps := rc.place(strings.ToLower(s.Name), object{kind: "filter", rg: s.Filter}); on == k && s.Filter.R1 > 0 && len(ps) == 1 && ps[0].rg == r {
			rc.tookFilter[k] = true
		}
	}
	t.cols = make([]tableCol, r.Cols())
	for i := range t.cols {
		c := &t.cols[i]
		c.fresh, c.since = true, len(rc.xforms)
		if flags["--no-header"] != "" {
			c.name = "Column" + strconv.Itoa(i+1)
			c.now, c.named = c.name, true
			p := grid.Range{R1: r.R1, C1: r.C1 + i, R2: r.R1, C2: r.C1 + i}
			rc.touch(k, p)
			rc.hold(k, [2]int{p.R1, p.C1}, content{kind: grid.Text, text: c.name})
		} else {
			m.makeText(t, i)
		}
		// A column whose every cell has one formula filled down is calculated.
		first := rc.holds(k, [2]int{r.R1 + 1, r.C1 + i})
		c.calc, c.calcFree = first.formula, len(rc.xforms) > 0
		for row := r.R1 + 1; row <= r.R2; row++ {
			h := rc.holds(k, [2]int{row, r.C1 + i})
			if h.unsure {
				m.why = "table add: what a column holds is not known"
				return
			}
			if h.formula == "" || marker(h.formula) == Dynamic || marker(h.formula) == Legacy || relative(h.formula, row, r.C1+i) != relative(first.formula, r.R1+1, r.C1+i) {
				c.calc = ""
			}
		}
	}
	rc.tables = append(rc.tables, t)
	m.tables[strings.ToLower(t.name)] = k
	if flags["--total"] != "" {
		m.tableTotal(t, true, nil)
	}
}

// nameTaken tells whether a table or a name of the workbook is called so.
func (rc *reach) nameTaken(name string) bool {
	return rc.tableNow(name) != nil || slices.ContainsFunc(rc.names, func(n *defined) bool { return strings.EqualFold(n.Name, name) })
}

// defined is a name as the model has it, where name is a string.
type defined = name

func (m *model) tableRemove(t *table) {
	rc := m.r
	if t.fresh && !rc.copies[t.sheet] || t.resized {
		// What an earlier line of the batch typed or filled names it too, and is
		// in the reach; what was there before names it by cells not followed.
		if slices.ContainsFunc(rc.before.Sheets, func(s *grid.Sheet) bool {
			hit := false
			s.Each(s.Used(), func(r, c int, cl *grid.Cell) {
				hit = hit || slices.ContainsFunc(structured(cl.Formula, rc.inTable(origin{strings.ToLower(s.Name), r, c})), func(g structRef) bool { return rc.tableOf(g.table) == t })
			})
			return hit
		}) {
			m.why = "table remove: the cells a table changed in the same batch stands for are not modelled"
			return
		}
	}
	rc.tables = slices.DeleteFunc(rc.tables, func(o *table) bool { return o == t })
	delete(m.tables, strings.ToLower(t.name))
	rc.goneTables = append(rc.goneTables, t)
	for p := range rc.filled[t.sheet] {
		if t.rg.Contains(p[0], p[1]) {
			put(rc.filled, t.sheet, p, false) // no column says now what it holds
		}
	}
	if t.was.Choice {
		rc.folded[t.sheet] = true
	}
	m.looks.bake(t)
}

// bake leaves a removed table's look to its cells: their font, fill and borders
// may be the table's now where they had none of their own, and nothing else.
func (l *looks) bake(t *table) {
	if l == nil {
		return
	}
	s := l.sheet(t.sheet)
	for r := t.rg.R1; r <= t.rg.R2; r++ {
		if t.was.Choice && r > t.rg.R1 && r <= t.rg.R2-t.totals {
			o := s.outline[0].lines[r] // its filter goes, and what it hid shows
			o.hidden = false
			s.outline[0].put(r, o)
		}
		for c := t.rg.C1; c <= t.rg.C2; c++ {
			v := s.at(r, c)
			v.baked = true
			s.put(r, c, v)
		}
	}
}

func (m *model) tableResize(t *table, r grid.Range) {
	rc := m.r
	k, was := t.sheet, t.rg
	if within(r, was) && within(was, r) || r.R1 != was.R1 || r.Intersect(was).Empty() {
		m.why = "table resize: sheets is to refuse it"
		return
	}
	t.resized = true
	totals := t.totals
	if totals > 0 && r.R2 != was.R2 {
		// The total row goes to where the table ends.
		old := grid.Range{R1: was.R2, C1: max(r.C1, was.C1), R2: was.R2, C2: min(r.C2, was.C2)}
		rc.touchContents(k, old, true)
		m.clearRect(k, old)
		rc.emptied(k, old)
		m.looks.unsay(k, old)
	}
	t.rg = r
	if totals > 0 {
		m.totalCells(t)
	}
	if n := r.R2 - was.R2; n != 0 {
		if totals > 0 {
			rc.xforms = append(rc.xforms, xform{kind: 't', sheet: k, at: was.R2, n: n, c1: max(r.C1, was.C1), c2: min(r.C2, was.C2)})
		}
		rc.xforms = append(rc.xforms, xform{kind: 'g', exact: true, sheet: k, r1: was.R1 + 1, at: was.R2 - totals, n: n, c1: was.C1, c2: was.C2, src: was.Union(r)})
	}
	var cols []tableCol
	for c := r.C1; c <= r.C2; c++ {
		if c >= was.C1 && c <= was.C2 {
			cols = append(cols, t.cols[c-was.C1])
		} else {
			cols = append(cols, tableCol{fresh: true, since: len(rc.xforms)})
		}
	}
	t.cols = cols
	for i := range t.cols {
		if c := r.C1 + i; c < was.C1 || c > was.C2 {
			m.makeText(t, i)
		}
	}
	for row := was.R2 - totals + 1; row <= r.R2-totals; row++ {
		m.looks.unsay(k, grid.Range{R1: row, C1: r.C1, R2: row, C2: r.C2})
		m.fillCalc(k, row, 1)
	}
}

// totalCells says the total row of a table was written: what its cells hold is
// read from the file (checkMade).
func (m *model) totalCells(t *table) {
	rc := m.r
	for c := t.rg.C1; c <= t.rg.C2; c++ {
		p := [2]int{t.rg.R2, c}
		at := grid.Range{R1: p[0], C1: c, R2: p[0], C2: c}
		rc.touchContents(t.sheet, at, true)
		m.looks.unsay(t.sheet, at)
		m.put(t.sheet, p[0], c, false, "")
		put(rc.filled, t.sheet, p, false)
		put(rc.open, t.sheet, p, true)
		rc.hold(t.sheet, p, content{unsure: true})
	}
}

// totalNumbers are SUBTOTAL's functions, by what table total calls them.
var totalNumbers = map[string]int{"average": 101, "countNums": 102, "count": 103, "max": 104, "min": 105, "sum": 109}

func (m *model) tableTotal(t *table, on bool, fns []string) {
	rc := m.r
	had := t.totals > 0
	t.resized = true
	if !on {
		if !had {
			m.why = "table total --off: it has none"
			return
		}
		at := t.rg.R2
		t.rg.R2--
		t.totals = 0
		m.band(t.sheet, t.rg.C1, t.rg.C2, at, 0)
		return
	}
	if !had {
		m.band(t.sheet, t.rg.C1, t.rg.C2, t.rg.R2+1, 1)
		t.rg.R2++
		t.totals = 1
	}
	m.totalCells(t)
	sums := map[int][]string{}
	if !had && t.fresh {
		// The first column says Total, and the last is summed or counted.
		for i := range t.cols {
			sums[i] = []string{""}
		}
		sums[0] = []string{"Total"}
		if n := len(t.cols) - 1; len(fns) == 0 {
			sums[n] = []string{"sum", "count"}
		}
	}
	for _, f := range fns {
		i := strings.LastIndex(f, "=")
		at := t.column(f[:i])
		if at < 0 {
			m.why = "table total: no column " + f[:i]
			return
		}
		sums[at] = []string{f[i+1:]}
	}
	for i, want := range sums {
		rc.sums = append(rc.sums, sum{t, i, want})
	}
}

// copyTables gives the copy of a sheet its tables, named as Excel does: the
// name with how many tables the workbook then has and one more, or the next
// number free.
func (rc *reach) copyTables(from, k string) {
	if rc.lines == 0 {
		rc.copy = [2]string{from, k}
	}
	for _, t := range slices.Clone(rc.tables) {
		if t.sheet != from {
			continue
		}
		cp := *t
		cp.fresh, cp.sheet, cp.home, cp.cols, cp.inside = true, k, k, slices.Clone(t.cols), nil
		n, base := len(rc.tables)+2, t.name
		if _, _, ok := grid.ParseCell(strings.ToUpper(base) + strconv.Itoa(n)); ok || strings.EqualFold(base, "r") || strings.EqualFold(base, "c") {
			base += "_"
		}
		for rc.nameTaken(base + strconv.Itoa(n)) {
			n++
		}
		cp.name = base + strconv.Itoa(n)
		cp.was.Name = cp.name
		rc.tables = append(rc.tables, &cp)
	}
}

// checkMade judges the total rows the edit made, and a sheet it copied.
func (rc *reach) checkMade(now map[string]*grid.Sheet, display func(string) string) string {
	for _, s := range rc.sums {
		sh := now[s.t.sheet]
		if rc.lines > 0 || sh == nil {
			break // a later line may have moved it
		}
		p := [2]int{s.t.rg.R2, s.t.rg.C1 + s.col}
		got := sh.Get(p[0], p[1])
		col := ""
		for _, t := range sh.Tables {
			if t.Name == s.t.name && s.col < len(t.Columns) {
				col = t.Columns[s.col]
			}
		}
		if !slices.ContainsFunc(s.want, func(w string) bool {
			n := totalNumbers[w]
			switch {
			case n > 0:
				g := structured(got.Formula)
				return strings.HasPrefix(got.Formula, fmt.Sprintf("SUBTOTAL(%d,", n)) && len(g) == 1 && strings.EqualFold(g[0].table, s.t.name) && len(g[0].columns) == 1 && g[0].columns[0] == col
			case w == "" || w == "none":
				return got.IsEmpty() || got.Formula == "" && got.Kind == grid.Text && got.Text == ""
			}
			return got.Formula == "" && got.Kind == grid.Text && got.Text == w
		}) {
			return fmt.Sprintf("%s!%s: the total row of table %s is to hold %q for the column %q, and holds %s", display(s.t.sheet), grid.CellName(p[0], p[1]), s.t.name, s.want, col, describe(got))
		}
	}
	return rc.checkCopy(now, display)
}

// checkCopy holds the copy of a sheet against the sheet.
func (rc *reach) checkCopy(now map[string]*grid.Sheet, display func(string) string) string {
	from, to := now[rc.copy[0]], now[rc.copy[1]]
	if from == nil || to == nil {
		return ""
	}
	k0, k := rc.copy[0], rc.copy[1]
	names := map[string]string{}
	var tables []string
	for _, t := range rc.tables {
		if t.sheet == k {
			tables = append(tables, t.name)
		}
	}
	if len(from.Tables) != len(to.Tables) || len(tables) != len(to.Tables) {
		return fmt.Sprintf("%s: a copy of a sheet with %d tables, and it has %d", to.Name, len(from.Tables), len(to.Tables))
	}
	used := map[string]bool{}
	for _, a := range from.Tables {
		i := slices.IndexFunc(to.Tables, func(b grid.NamedTable) bool { return b.Range == a.Range })
		if i < 0 {
			return fmt.Sprintf("%s: a copy, and no table is at %s, where %s is on %s", to.Name, a.Range, a.Name, from.Name)
		}
		b := to.Tables[i]
		j := slices.Index(tables, b.Name)
		if j < 0 || used[b.Name] {
			return fmt.Sprintf("%s: a copy, and its copy of table %s is called %s: Excel gives %q", to.Name, a.Name, b.Name, tables)
		}
		used[b.Name] = true
		if !slices.Equal(a.Columns, b.Columns) || a.Totals != b.Totals || a.Filter != b.Filter || a.Style != b.Style {
			return fmt.Sprintf("%s: a copy, and its table %s has the columns %q, totals %d, filter %v and style %q; %s has %q, %d, %v and %q", to.Name, b.Name, b.Columns, b.Totals, b.Filter, b.Style, a.Name, a.Columns, a.Totals, a.Filter, a.Style)
		}
		names[strings.ToLower(a.Name)] = b.Name
	}
	copied := func(f string) string {
		for _, g := range slices.Backward(structured(f)) {
			if n := names[strings.ToLower(g.table)]; n != "" {
				f = f[:g.start] + n + f[g.start+len(g.table):]
			}
		}
		return f
	}
	xs := []xform{{kind: 'r', sheet: k0, to: k}}
	msg := ""
	area := from.Used().Union(to.Used())
	for r := 1; r <= area.R2 && msg == ""; r++ {
		for c := 1; c <= area.C2; c++ {
			a, b := from.Get(r, c), to.Get(r, c)
			at := to.Name + "!" + grid.CellName(r, c)
			if want, ok := rc.shiftedAs(xs, copied(a.Formula), b.Formula, k0, k, display); !ok {
				return fmt.Sprintf("%s: a copy of =%s, it is to hold =%s, and holds %s", at, a.Formula, want, describe(b))
			}
			if !sameValue(a, b) && !a.Pending {
				return fmt.Sprintf("%s: a copy of %s, and it holds %s", at, describe(a), describe(b))
			}
		}
	}
	for i := range from.Tables {
		for j, f := range from.Tables[i].Calculated {
			b := to.TableAt(from.Tables[i].Range)
			if want, ok := rc.shiftedAs(xs, copied(f), b.Calculated[j], k0, k, display); !ok {
				return fmt.Sprintf("%s: a copy, and its table %s has the column %q calculated by =%s, not =%s", to.Name, b.Name, b.Columns[j], b.Calculated[j], want)
			}
		}
	}
	return ""
}

// problems are the errors `sheets check` finds in a file, how many by rule;
// false when it cannot say.
func problems(data []byte, dir string) (map[string]int, string, bool) {
	path := dir + "/checked.xlsx"
	if err := os.WriteFile(path, data, 0o644); err != nil {
		return nil, "", false
	}
	defer os.Remove(path)
	var out bytes.Buffer
	if code := cliMain([]string{"check", path, "--json", "--fail-on", "never"}, strings.NewReader(""), &out, io.Discard); code != 0 {
		return nil, fmt.Sprintf("sheets check exits %d", code), false
	}
	var res struct {
		Findings []struct {
			Rule, Severity, Sheet, Message string
			Cells                          []string
			Count                          int
		}
	}
	if err := json.Unmarshal(out.Bytes(), &res); err != nil {
		return nil, err.Error(), false
	}
	by, text := map[string]int{}, ""
	for _, f := range res.Findings {
		// What a formula with no stored result comes to is a warning, and an
		// error once it is stored: error-value is counted either way.
		if f.Severity == "error" || brokenRules.MatchString(f.Rule) {
			by[f.Rule] += max(1, f.Count)
			text += fmt.Sprintf("%s %s %v: %s\n", f.Rule, f.Sheet, f.Cells, f.Message)
		}
	}
	return by, text, true
}

var brokenRules = regexp.MustCompile(`^(error-value|broken-reference)$`)

// checked is the first error `sheets check` finds more of after one of
// MadeClasses than before it. An edit that takes cells out of what a formula
// names (a resize, a total row off), or makes a number a header, or hides the
// rows a total counts, may give error values, as in Excel; so does a removal,
// #REF! for the total row of a table that has none.
func (s *session) checked(e Edit, before, after []byte) string {
	if !isMade(e.Class) || !fileChecks {
		return ""
	}
	was, _, ok := problems(before, s.root)
	if !ok {
		return ""
	}
	is, text, ok := problems(after, s.root)
	if !ok {
		return text
	}
	for rule, n := range is {
		if n <= was[rule] {
			continue
		}
		if brokenRules.MatchString(rule) && (slices.Contains(e.Args, "--fold") || !slices.Contains([]string{"table-rename", "table-remove", "group", "ungroup"}, e.Class)) {
			continue
		}
		if e.Class == "table-remove" && rule == "broken-reference" && namesTotals(s.cur) {
			continue
		}
		return fmt.Sprintf("sheets check finds %d of %s, and %d before the edit:\n%s", n, rule, was[rule], text)
	}
	return ""
}

// namesTotals tells whether a formula names the total row of a table.
func namesTotals(wb *grid.Workbook) bool {
	found := false
	for _, s := range wb.Sheets {
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			found = found || strings.Contains(strings.ToLower(c.Formula), "#totals]")
		})
	}
	return found
}
