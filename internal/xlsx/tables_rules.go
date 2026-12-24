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

// oneByOne gives the formulas of a list one after the other.
func oneByOne(fs []string) func(string) string {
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
		used := e.condIDs()
		recs := e.condRecords(b.sheet)
		at, of := sec.rulesOf(recs), sec.partsIn()
		// part takes one element with what goes with it.
		part := func(el []byte, more [][]byte, own []Record) (parted bool, err error) {
			rs := sqrefRanges(condSqref(el))
			if len(rs) == 0 {
				return false, nil
			}
			fs, apart := condTexts(el, more, own)
			parts, takes, ok := b.takes(rs, fs, n)
			if !ok {
				return false, unsaid
			}
			if !takes {
				return false, nil
			}
			for _, rec := range own {
				if err := dropRecords(e.f.beside(), rec.name); err != nil {
					return false, err
				}
			}
			for i, p := range parts {
				ids := func(el []byte) []byte { return el }
				if i > 0 {
					ids = freshIDs(used)
				}
				texts := apart(p.fs)
				on := func(el []byte, fs []string) []byte {
					el = withSqref(slices.Clone(el), func(string) string { return sqrefOfRanges(p.rs) })
					return ids(ruleFormulas(el, oneByOne(fs)))
				}
				if one := on(el, texts[0]); i == 0 {
					first = append(first, one)
				} else {
					later = append(later, one)
				}
				for k, x := range more {
					extLater = append(extLater, on(x, texts[1+k]))
				}
				for k, rec := range own {
					now := Record{Kind: "cond", Sheet: rec.Sheet, Areas: p.rs, Args: condFormulas(rec.Args, oneByOne(texts[1+len(more)+k]))}
					after = append(after, func() error { return e.addRecord(now) })
				}
			}
			return true, nil
		}
		for i, el := range sec.blocks {
			var more [][]byte
			for k, x := range sec.ext {
				if of[k] == i {
					more = append(more, x)
				}
			}
			var own []Record
			for k, rec := range recs {
				if at[k].block == i {
					own = append(own, rec)
				}
			}
			parted, err := part(el, more, own)
			if err != nil {
				return nil, err
			}
			if !parted {
				blocks, ext = append(blocks, el), append(ext, more...)
			}
		}
		// Rules Excel 2010's part has by themselves.
		mainFirst, mainLater := first, later
		first, later = nil, nil
		for k, x := range sec.ext {
			if of[k] >= 0 {
				continue
			}
			parted, err := part(x, nil, nil)
			if err != nil {
				return nil, err
			}
			if !parted {
				ext = append(ext, x)
			}
		}
		extFirst, extAfter := first, later
		first, later = mainFirst, mainLater
		sec.blocks, sec.ext = blocks, ext
		after = append(after, func() error {
			if len(first)+len(extFirst) == 0 {
				return nil
			}
			sec := e.condsOf(b.sheet)
			sec.blocks = append(sec.blocks, first...)
			sec.ext = slices.Concat(sec.ext, extLater, extFirst)
			top := sec.lastPriority()
			last := func(el []byte) []byte {
				return priorityAt.ReplaceAllFunc(el, func([]byte) []byte {
					top++
					return []byte(` priority="` + strconv.Itoa(top) + `"`)
				})
			}
			for _, el := range later {
				sec.blocks = append(sec.blocks, last(el))
			}
			for _, el := range extAfter {
				sec.ext = append(sec.ext, last(el))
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
		if err := e.f.beside().DeleteDataValidation(b.sheet); err != nil {
			return nil, err
		}
		add := func(list []*excelize.DataValidation) error {
			for _, dv := range list {
				if err := e.f.beside().AddDataValidation(b.sheet, dv); err != nil {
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

// box is the range around ranges.
func box(rs []grid.Range) grid.Range {
	all := rs[0]
	for _, r := range rs[1:] {
		all = all.Union(r)
	}
	return all
}
