package fuzz

import (
	"encoding/xml"
	"fmt"
	"maps"
	"regexp"
	"slices"
	"strconv"

	"github.com/eemax/sheets/internal/grid"
)

// The model of groups of rows and columns (Data > Group), as desktop Excel
// has them (internal/cli/testdata/excel-edits/cases/group-*): the level of each
// line, whether it is hidden, and which lines carry the mark of a folded
// group. It is read from the parts by looks.go, and no code of sheets is in it.
// It holds for every edit: one that says nothing of lines leaves them all.
//
//   - group and ungroup change the level of the lines named by one, and hide or
//     show none; fold hides the groups the lines are in (or the one they sum
//     up) and marks the line that sums each up; unfold shows them, but those of
//     a group within that is folded itself.
//   - A line inserted takes the level of the one before it and shows; a folded
//     group it is in is folded whole no more, and loses its mark.
//   - When the marked line is deleted and lines of its group stay, the next
//     line gets the mark.
//   - A sort of a sheet with groups moves lines with their levels, or refuses:
//     where they go is not modelled (lost).

// lineAt is what a row or a column has to do with groups.
type lineAt struct {
	level          int
	hidden, folded bool
}

func (l lineAt) String() string {
	s := "level " + strconv.Itoa(l.level)
	if l.hidden {
		s += ", hidden"
	} else {
		s += ", shown"
	}
	if l.folded {
		s += ", marked as summing up a folded group"
	}
	return s
}

// outline is the lines of a sheet one way: before says groups are summed up
// above them (left of them).
type outline struct {
	lines  map[int]lineAt
	before bool
	lost   bool
}

func (o outline) clone() outline {
	o.lines = maps.Clone(o.lines)
	return o
}

func (o *outline) put(n int, l lineAt) {
	if l == (lineAt{}) {
		delete(o.lines, n)
	} else {
		o.lines[n] = l
	}
}

func isOff(v string) bool { return v == "0" || v == "false" }

// read takes a line from its element.
func (o *outline) read(n int, t xml.StartElement) {
	level, _ := strconv.Atoi(attr(t, "outlineLevel"))
	o.put(n, lineAt{level, isOn(attr(t, "hidden")), isOn(attr(t, "collapsed"))})
}

func (o *outline) insert(at, n int) {
	o.lines = shiftKeys(o.lines, at, 0, n)
	level := o.lines[at-1].level // 0 before line 1
	for k := at; k < at+n; k++ {
		o.put(k, lineAt{level: level})
	}
	for ; level > 0; level-- {
		if o.before && o.lines[at+n].level < level {
			continue // after the group's last line
		}
		sum, step := at+n, 1
		if o.before {
			sum, step = at-1, -1
		}
		for sum > 0 && o.lines[sum].level >= level {
			sum += step
		}
		if l := o.lines[sum]; l.folded {
			l.folded = false
			o.put(sum, l)
		}
	}
}

// passes tells whether lines from..to take the mark of a folded group with
// them that stays.
func (o *outline) passes(from, to int) bool {
	beside := o.lines[from-1]
	if o.before {
		beside = o.lines[to+1]
	}
	for n := from; n <= to; n++ {
		if o.lines[n].folded {
			return beside.hidden && beside.level > 0
		}
	}
	return false
}

func (o *outline) delete(from, to int, pass bool) {
	o.lines = shiftKeys(o.lines, from, to, 0)
	if o.before {
		from--
	}
	if l := o.lines[from]; pass && from > 0 {
		l.folded = true
		o.put(from, l)
	}
}

// groups are those lines from..to are in, each run at the least level it has
// there, or the one a line in none sums up.
func (o *outline) groups(from, to int) []grid.Run {
	spread := func(lo, hi, level int) grid.Run {
		for lo > 1 && o.lines[lo-1].level >= level {
			lo--
		}
		for o.lines[hi+1].level >= level {
			hi++
		}
		return grid.Run{From: lo, To: hi}
	}
	var out []grid.Run
	for n := from; n <= to; n++ {
		level, lo := o.lines[n].level, n
		if level == 0 {
			continue
		}
		for n < to && o.lines[n+1].level > 0 {
			n++
			level = min(level, o.lines[n].level)
		}
		out = append(out, spread(lo, n, level))
	}
	if len(out) == 0 {
		at := from - 1
		if o.before {
			at = to + 1
		}
		if level := o.lines[at].level; level > 0 {
			out = append(out, spread(at, at, level))
		}
	}
	return out
}

func (o *outline) fold(from, to int, fold bool) bool {
	gs := o.groups(from, to)
	for _, g := range gs {
		sum := g.To + 1
		if o.before {
			sum = g.From - 1
		}
		// Groups within that are folded themselves stay so.
		stays := map[int]bool{}
		for n := g.From; n <= g.To && !fold; n++ {
			if l := o.lines[n]; l.folded {
				step := -1
				if o.before {
					step = 1
				}
				for k := n + step; k >= g.From && k <= g.To && o.lines[k].level > l.level; k += step {
					stays[k] = true
				}
			}
		}
		for n := g.From; n <= g.To; n++ {
			l := o.lines[n]
			l.hidden = fold || stays[n]
			o.put(n, l)
		}
		if sum > 0 {
			l := o.lines[sum]
			l.folded = fold
			o.put(sum, l)
		}
	}
	return len(gs) > 0
}

// differs says how the lines a file holds are not those expected, "" for not.
func (o outline) differs(got outline, cols bool) string {
	if o.lost || got.lost {
		return ""
	}
	side := [2]string{"after", "before"}
	if o.before != got.before {
		return fmt.Sprintf("the edit should leave the groups summed up %s them, and they are %s", side[btoi(o.before)], side[btoi(got.before)])
	}
	lines := slices.Sorted(maps.Keys(o.lines))
	lines = append(lines, slices.Sorted(maps.Keys(got.lines))...)
	for _, n := range lines {
		if cols && n > 150 {
			continue // a run to the sheet's end, read in part
		}
		if w, g := o.lines[n], got.lines[n]; w != g {
			word := "row"
			if cols {
				word = "column"
			}
			return fmt.Sprintf("the edit should leave %s %s %s, and it is %s", word, grid.LineText(cols, n, n), w, g)
		}
	}
	return ""
}

func (l *looks) sorted(k string) {
	if l == nil {
		return
	}
	o := &l.sheet(k).outline[0]
	for _, x := range o.lines {
		o.lost = o.lost || x.level > 0 || x.folded
	}
}

// outlineVerbs are what rows and cols do to groups.
var outlineVerbs = []string{"group", "ungroup", "fold", "unfold"}

// leavesHidden finds the functions that leave out hidden rows.
var leavesHidden = regexp.MustCompile(`(?i)\b(SUBTOTAL|AGGREGATE)\(`)

// outline models `rows group Data!3:8 --fold`, and the like for columns.
func (m *model) outline(w []string) {
	cols := w[0] == "cols"
	name, from, to, err := lineSpan(w[2], cols)
	if err != nil || !m.isSheet(name) {
		m.why = fmt.Sprintf("%s %s %s: %v", w[0], w[1], w[2], err)
		return
	}
	k := m.ensure(name)
	fold := w[1] == "fold" || slices.Contains(w, "--fold")
	if m.r != nil && !cols && (fold || w[1] == "unfold") {
		m.r.folded[k] = true // what leaves hidden rows out may come to something else
	}
	if m.looks == nil {
		return
	}
	o := &m.looks.sheet(k).outline[btoi(cols)]
	if w[1] == "group" || w[1] == "ungroup" {
		if i := slices.Index(w, "--summary"); i > 0 {
			before := w[i+1] == "above" || w[i+1] == "left"
			for _, l := range o.lines {
				o.lost = o.lost || l.folded && before != o.before // the marks go to the other side
			}
			o.before = before
		}
		for n := from; n <= to; n++ {
			l := o.lines[n]
			if w[1] == "group" {
				l.level++
			} else {
				l.level = max(0, l.level-1)
			}
			o.put(n, l)
		}
	}
	if (fold || w[1] == "unfold") && !o.fold(from, to, fold) && !o.lost {
		m.why = "no group at " + w[2]
	}
}

// Generated edits.

// lineEdit groups rows or columns, or folds a group.
func (g *gen) lineEdit(e *Edit) {
	s := g.sheet()
	cols := g.chance(0.3)
	if e.Class != "group" {
		// One that has groups; the class is group's when none has.
		type side struct {
			s    *grid.Sheet
			cols bool
		}
		var sides []side
		for _, s := range g.wb.Sheets {
			if len(s.Outline.Rows) > 0 {
				sides = append(sides, side{s, false})
			}
			if len(s.Outline.Cols) > 0 {
				sides = append(sides, side{s, true})
			}
		}
		if len(sides) == 0 {
			e.Class = "group"
		} else if g.chance(0.95) {
			at := pick(g, sides)
			s, cols = at.s, at.cols
		}
	}
	word, last := "rows", used(s).R2
	if cols {
		word, last = "cols", used(s).C2
	}
	o := &s.Outline
	runs := o.Rows
	if cols {
		runs = o.Cols
	}
	lo := 1 + g.rng.IntN(last+1)
	hi := lo + g.rng.IntN(5)
	if len(runs) > 0 && (e.Class != "group" || g.chance(0.4)) && g.chance(0.85) {
		// Lines of a group, all or some, or the one beside it.
		r := pick(g, runs)
		lo = r.From + g.rng.IntN(r.To-r.From+1)
		hi = lo + g.rng.IntN(r.To-lo+1)
		switch g.rng.IntN(5) {
		case 0:
			lo, hi = r.From, r.To
		case 1:
			lo, hi = r.To+1, r.To+1
		}
	}
	e.Args = []string{word, e.Class, FileArg, s.Name + "!" + grid.LineText(cols, lo, hi)}
	if e.Class == "group" {
		if g.chance(0.4) {
			e.Args = append(e.Args, "--fold")
		}
		if g.chance(0.15) {
			side := []string{"above", "below"}
			if cols {
				side = []string{"left", "right"}
			}
			e.Args = append(e.Args, "--summary", pick(g, side))
		}
	}
}
