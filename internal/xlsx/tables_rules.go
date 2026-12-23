package xlsx

import (
	"cmp"
	"fmt"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// A conditional format or validation over cells of a band that move and cells
// beside them that stay. Each cell under it holds its formula as if filled from
// the first, and follows what it reads as a cell's formula does; the rule then
// parts into one for the cells that still say the same, and one for each lot
// that does not. So Excel does (excel-edits/beside-rule-*).

const (
	partsMost = 2000 // more parts than this are refused
	stepsMost = 200  // and more rows taken out, under a rule that reads ranges
)

// rulePart is one of the rules another parted into: where it stands after the
// move, and its formulas for the first cell there.
type rulePart struct {
	at grid.Range   // the first of its ranges, which begins at their top left
	rs []grid.Range // all of them
	fs []string
}

// partRule parts a rule over rs, whose formulas fs are written for the top left
// of all of them, as n rows of cells come into a band or -n go. false
// where it cannot be said.
func (b band) partRule(rs []grid.Range, fs []string, n int) ([]rulePart, bool) {
	home := topLeft(rs)
	last := b.at - n - 1 // the last row that goes
	rewrite := func(f string) string { return formula.InsertCellsDown(f, b.sheet, b.sheet, b.c1, b.c2, b.at, n) }
	edges := []int{b.at}
	if n < 0 {
		rewrite = func(f string) string { return formula.DeleteCellsUp(f, b.sheet, b.sheet, b.c1, b.c2, b.at, last) }
		edges = append(edges, last+1)
	}
	// Where what a cell says may change from one to the next: it moves or
	// not, or what it reads does.
	rowCuts, colCuts := slices.Clone(edges), []int{b.c1, b.c2 + 1}
	for _, f := range fs {
		rows, cols, ranges := formula.RelativeRefs(f, home[0], home[1])
		ends := edges
		if ranges && n < 0 { // each row that goes shortens a range otherwise
			if -n > stepsMost {
				return nil, false
			}
			ends = nil
			for r := b.at; r <= last+1; r++ {
				ends = append(ends, r)
			}
		}
		for _, d := range rows {
			for _, r := range ends {
				rowCuts = append(rowCuts, r-d)
			}
		}
		for _, d := range cols {
			colCuts = append(colCuts, b.c1-d, b.c2+1-d)
		}
	}
	runs := func(from, to int, cuts []int) [][2]int {
		at := []int{from}
		for _, c := range cuts {
			if c > from && c <= to {
				at = append(at, c)
			}
		}
		slices.Sort(at)
		at = slices.Compact(at)
		out := make([][2]int, len(at))
		for i := range at {
			out[i] = [2]int{at[i], to}
			if i+1 < len(at) {
				out[i][1] = at[i+1] - 1
			}
		}
		return out
	}

	type lot struct {
		stay, move []grid.Range
		fs         []string
		row, col   int // the cell fs is written for
	}
	var lots []*lot
	by := map[string]*lot{}
	pieces := 0
	for _, r := range rs {
		for _, rows := range runs(r.R1, r.R2, rowCuts) {
			for _, cols := range runs(r.C1, r.C2, colCuts) {
				if pieces++; pieces > partsMost {
					return nil, false
				}
				p := grid.Range{R1: rows[0], C1: cols[0], R2: rows[1], C2: cols[1]}
				moves := p.C1 >= b.c1 && p.C2 <= b.c2 && p.R1 >= b.at
				if moves && p.R1 <= last { // it goes
					continue
				}
				now := p
				if moves {
					now.R1, now.R2 = p.R1+n, min(p.R2+n, grid.MaxRows)
				}
				var key strings.Builder
				said := make([]string, len(fs))
				for i, f := range fs {
					said[i] = rewrite(formula.Shift(f, p.R1-home[0], p.C1-home[1]))
					key.WriteString(formula.AsFrom(said[i], now.R1, now.C1) + "\x01")
				}
				if moves && n > 0 && p.R1 == b.at && r.R1 < b.at { // the new cells say what the first that moved does
					now.R1 = b.at
					for i, f := range said {
						if said[i] = formula.Shift(f, -n, 0); strings.Count(said[i], "#REF!") > strings.Count(f, "#REF!") {
							return nil, false
						}
					}
				}
				l := by[key.String()]
				if l == nil {
					l = &lot{fs: said, row: now.R1, col: now.C1}
					by[key.String()] = l
					lots = append(lots, l)
				}
				if moves {
					l.move = append(l.move, now)
				} else {
					l.stay = append(l.stay, now)
				}
			}
		}
	}

	// The first lot has the rule's place. After it come those of cells that moved,
	// then those that stay, and last those that read what is gone.
	if len(lots) > 1 {
		rank := func(l *lot) int {
			switch {
			case len(l.move) > 0:
				return 0
			case !slices.ContainsFunc(l.fs, func(f string) bool { return strings.Contains(f, "#REF!") }):
				return 1
			}
			return 2
		}
		slices.SortStableFunc(lots[1:], func(a, b *lot) int { return rank(a) - rank(b) })
	}
	var out []rulePart
	for _, l := range lots {
		// Rows first, as Excel puts them together; those that stay, then those
		// that moved, unless their first would not be the top left of all:
		// not every program reads a rule's formulas from the same cell then.
		join := func(rs []grid.Range) []grid.Range { return joinRuns(joinRuns(rs, true), false) }
		all := append(join(l.stay), join(l.move)...)
		if len(l.stay) > 0 && len(l.move) > 0 {
			if one := join(slices.Concat(l.stay, l.move)); len(one) < len(all) {
				all = one
			}
		}
		groups := [][]grid.Range{all}
		if topLeft(all) != [2]int{all[0].R1, all[0].C1} {
			slices.SortFunc(all, func(a, b grid.Range) int { return cmp.Or(a.R1-b.R1, a.C1-b.C1) })
			if topLeft(all) != [2]int{all[0].R1, all[0].C1} && slices.ContainsFunc(l.fs, formula.HasRelativeRefs) {
				groups = nil
				for _, r := range all {
					groups = append(groups, []grid.Range{r})
				}
			}
		}
		for _, g := range groups {
			p := rulePart{at: g[0], rs: g, fs: make([]string, len(l.fs))}
			for i, f := range l.fs {
				p.fs[i] = formula.Shift(f, g[0].R1-l.row, g[0].C1-l.col)
			}
			out = append(out, p)
		}
	}
	return out, true
}

// joinRuns joins ranges that stand side by side, or one below the other, where
// their other sides are the same.
func joinRuns(rs []grid.Range, side bool) []grid.Range {
	rs = slices.Clone(rs)
	slices.SortFunc(rs, func(a, b grid.Range) int {
		if side {
			return cmp.Or(a.R1-b.R1, a.R2-b.R2, a.C1-b.C1)
		}
		return cmp.Or(a.C1-b.C1, a.C2-b.C2, a.R1-b.R1)
	})
	var out []grid.Range
	for _, r := range rs {
		if k := len(out) - 1; k >= 0 {
			o := &out[k]
			if side && o.R1 == r.R1 && o.R2 == r.R2 && o.C2+1 == r.C1 {
				o.C2 = r.C2
				continue
			}
			if !side && o.C1 == r.C1 && o.C2 == r.C2 && o.R2+1 == r.R1 {
				o.R2 = r.R2
				continue
			}
		}
		out = append(out, r)
	}
	slices.SortFunc(out, func(a, b grid.Range) int { return cmp.Or(a.R1-b.R1, a.C1-b.C1) })
	return out
}

// elFormulas are the formulas of a rule's element, in order.
func elFormulas(el []byte) (fs []string) {
	ruleFormulas(el, func(f string) string { fs = append(fs, f); return f })
	return fs
}

func dvFormulas(dv *excelize.DataValidation) []string {
	return []string{unescapeXML(dv.Formula1), unescapeXML(dv.Formula2)}
}

// recFormulas are the formulas of a rule sheets keeps.
func recFormulas(rec Record) (fs []string) {
	condFormulas(rec.Args, func(f string) string { fs = append(fs, f); return f })
	return fs
}

// inTurn gives the formulas of a list one after the other.
func inTurn(fs []string) func(string) string {
	i := -1
	return func(string) string { i++; return fs[i] }
}

// takes tells whether a rule goes through partRule as a band's cells move: it
// stands on cells that move and on cells that stay, or on the one kind and reads
// the other. parts is what becomes of it; false where that cannot be said.
func (b band) takes(rs []grid.Range, fs []string, n int) (parts []rulePart, takes, ok bool) {
	across := slices.ContainsFunc(rs, func(r grid.Range) bool {
		return !r.Intersect(b.area()).Empty() && (r.C1 < b.c1 || r.C2 > b.c2)
	})
	if !across && !b.readsAcross(rs, fs) {
		return nil, false, true
	}
	parts, ok = b.partRule(rs, fs, n)
	return parts, across || !ok || len(parts) != 1, ok
}

// readsAcross tells whether a rule on one side of a band's edge, or on both
// sides, reads cells on the other.
func (b band) readsAcross(rs []grid.Range, fs []string) bool {
	if !slices.ContainsFunc(fs, formula.HasRefs) {
		return false
	}
	in := func(r grid.Range) bool { return r.C1 >= b.c1 && r.C2 <= b.c2 }
	var inside, outside bool
	note := func(r grid.Range) {
		inside = inside || r.C1 <= b.c2 && r.C2 >= b.c1
		outside = outside || !in(r)
	}
	for _, r := range rs {
		note(r)
		for _, f := range fs {
			for _, c := range []int{r.C1, r.C2} {
				for _, ref := range formula.DepsOf(formula.Shift(f, 0, c-topLeft(rs)[1])).Refs {
					if ref.Sheet == "" || strings.EqualFold(ref.Sheet, b.sheet) {
						note(ref.Range)
					}
				}
			}
		}
	}
	return inside && outside
}

// takeAcross takes the rules a band's move parts off the sheet, and gives what
// puts them back once its cells have moved. As in Excel, the rules of one element
// part together, the first part keeps their place, and the others come after
// every other rule of the sheet (excel-edits/rules-parted-*).
func (e *Editor) takeAcross(b band, n int) (func() error, error) {
	unsaid := fmt.Errorf("a rule beside %s:%s cannot be parted", grid.ColName(b.c1), grid.ColName(b.c2))
	var after []func() error
	if sec := e.patches.conds[b.sheet]; sec != nil {
		var blocks, first, later, ext, extLater [][]byte
		taken := map[grid.Range][]grid.Range{} // the ranges of those that part, by the box around them
		gone := map[string]bool{}              // Excel 2010's parts of them, by id
		type own struct {
			id  string
			rs  []grid.Range
			ids func([]byte) []byte
		}
		var owns []own
		used := e.condIDs()
		for _, el := range sec.blocks {
			rs, fs := sqrefRanges(condSqref(el)), elFormulas(el)
			if len(rs) == 0 {
				blocks = append(blocks, el)
				continue
			}
			parts, takes, ok := b.takes(rs, fs, n)
			if !ok {
				return nil, unsaid
			}
			if !takes {
				blocks = append(blocks, el)
				continue
			}
			taken[box(rs)] = rs
			for i, p := range parts {
				one := withSqref(slices.Clone(el), func(string) string { return sqrefOfRanges(p.rs) })
				if len(p.fs) > 0 {
					one = ruleFormulas(one, inTurn(p.fs))
				}
				o := own{rs: p.rs, ids: func(el []byte) []byte { return el }}
				if i > 0 {
					o.ids = freshIDs(used)
				}
				for _, m := range x14IDs.FindAllSubmatch(el, -1) {
					o.id = strings.ToUpper(string(m[2]))
					gone[o.id] = true
					owns = append(owns, o)
				}
				if one = o.ids(one); i == 0 {
					first = append(first, one)
				} else {
					later = append(later, one)
				}
			}
			if len(parts) == 0 {
				for _, m := range x14IDs.FindAllSubmatch(el, -1) {
					gone[strings.ToUpper(string(m[2]))] = true
				}
			}
		}
		for _, el := range sec.ext {
			id := ""
			if m := x14IDs.FindSubmatch(el); m != nil {
				id = strings.ToUpper(string(m[2]))
			}
			if !gone[id] {
				ext = append(ext, el)
				continue
			}
			for _, o := range owns {
				if o.id == id {
					extLater = append(extLater, o.ids(withSqref(slices.Clone(el), func(string) string { return sqrefOfRanges(o.rs) })))
				}
			}
		}
		for _, rec := range e.condRecords(b.sheet) {
			rs, ok := taken[rec.Range()]
			if !ok {
				continue
			}
			parts, ok := b.partRule(rs, recFormulas(rec), n)
			if !ok {
				return nil, unsaid
			}
			if err := dropRecords(e.f, rec.name); err != nil {
				return nil, err
			}
			for _, p := range parts {
				now := Record{Kind: "cond", Sheet: rec.Sheet, Areas: []grid.Range{box(p.rs)}, Args: condFormulas(rec.Args, inTurn(p.fs))}
				after = append(after, func() error { _, err := addRecord(e.f, now); return err })
			}
		}
		sec.blocks, sec.ext = blocks, ext
		after = append(after, func() error {
			if len(first) == 0 {
				return nil
			}
			sec := e.condsOf(b.sheet)
			sec.blocks = append(sec.blocks, first...)
			sec.ext = append(sec.ext, extLater...)
			top := sec.lastPriority()
			for _, el := range later {
				sec.blocks = append(sec.blocks, priorityAt.ReplaceAllFunc(el, func([]byte) []byte {
					top++
					return []byte(` priority="` + strconv.Itoa(top) + `"`)
				}))
			}
			return nil
		})
	}
	dvs, err := e.validationsNow(b.sheet)
	if err != nil {
		return nil, err
	}
	var stay, parted []*excelize.DataValidation
	for _, dv := range dvs {
		rs, fs := sqrefRanges(dv.Sqref), dvFormulas(dv)
		if len(rs) == 0 {
			stay = append(stay, dv)
			continue
		}
		parts, takes, ok := b.takes(rs, fs, n)
		if !ok {
			return nil, unsaid
		}
		if !takes {
			stay = append(stay, dv)
			continue
		}
		for _, p := range parts {
			c := *dv
			c.Sqref, c.Formula1, c.Formula2 = sqrefOfRanges(p.rs), escapeXML(p.fs[0]), escapeXML(p.fs[1])
			parted = append(parted, &c)
		}
	}
	if len(stay) < len(dvs) {
		if err := e.f.DeleteDataValidation(b.sheet); err != nil {
			return nil, err
		}
		add := func(list []*excelize.DataValidation) error {
			for _, dv := range list {
				if err := e.f.AddDataValidation(b.sheet, dv); err != nil {
					return err
				}
			}
			return nil
		}
		if err := add(stay); err != nil {
			return nil, err
		}
		after = append(after, func() error { return add(parted) })
	}
	return func() error {
		for _, fn := range after {
			if err := fn(); err != nil {
				return err
			}
		}
		return nil
	}, nil
}

// box is the range around ranges: sheets' record of a rule over several says it.
func box(rs []grid.Range) grid.Range {
	all := rs[0]
	for _, r := range rs[1:] {
		all = all.Union(r)
	}
	return all
}
