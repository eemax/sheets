package xlsx

import (
	"bytes"
	"cmp"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// Conditional formats go with the cells they are on when those are copied or
// moved, whoever made them, as Excel's do (asked with copies:
// testdata/excel-edits/cases/cond-copy*). The cells pasted over leave the
// rules that were on them, a rule reading the same after the copy takes the
// new cells in (bars, a fixed limit), and one that reads other cells there
// stands beside the old one, written for its first cell.

// condCarry is one copy or move of cells, for the conditional formats.
type condCarry struct {
	from, to string
	src      grid.Range
	dst      []grid.Range
	cut      bool
	add      bool // the cells it lands on keep the rules they are on
	// recs are the rules sheets cond made on the source's sheet, before
	// anything moved: their formulas are rewritten with the cells.
	recs []Record
	move formula.Move
	// fix is what a formula of the source, already as its first copied cell
	// reads it, says at the first place.
	fix func(f string) string
}

// carryConds takes a sheet's conditional formats along. was is the source
// sheet's as it was before anything of it moved. Those sheets cond recorded
// over one range are left to placeRecords and carryPartConds, fmt's banding to
// fmt. Those over several are carried here like any other; the function given
// brings their records along, and is called once the other records are done.
func (e *Editor) carryConds(was *condSection, c condCarry) (func() error, error) {
	same := strings.EqualFold(c.from, c.to)
	// single tells the elements of rules recorded over one range (apartConds gave
	// those of people their own), and Excel 2010's parts of them.
	single := func(sec *condSection, at []condAt, recs []Record) (blocks, ext map[int]bool) {
		blocks, ext = map[int]bool{}, map[int]bool{}
		for i, rec := range recs {
			if at[i].block >= 0 && !rec.several() {
				blocks[at[i].block] = true
			}
		}
		for k, i := range sec.partsIn() {
			ext[k] = blocks[i]
		}
		return blocks, ext
	}
	parted := e.partedRecords(c)

	// What each rule of the source puts down, before the cells it lands on
	// leave the rules there.
	type put struct {
		el    []byte
		cells []grid.Range
		ext   bool
		args  [][]string // of its records there, where they are of several ranges
	}
	var puts []put
	if was != nil {
		at := was.rulesOf(c.recs)
		blocks, ext := single(was, at, c.recs)
		for i, list := range [][][]byte{was.blocks, was.ext} {
			for n, el := range list {
				sq := condSqref(el)
				rs := sqrefRanges(sq)
				if len(rs) == 0 || bandRule.Match(el) || []map[int]bool{blocks, ext}[i][n] {
					continue
				}
				var recs []Record
				if i == 0 {
					for k, rec := range c.recs {
						if at[k].block == n {
							recs = append(recs, rec)
						}
					}
				}
				var taken []grid.Range
				for _, r := range rs {
					if x := r.Intersect(c.src); !x.Empty() {
						taken = append(taken, x)
					}
				}
				if len(taken) == 0 {
					continue
				}
				var cells []grid.Range
				for _, d := range c.dst {
					for _, x := range taken {
						cells = append(cells, grid.Range{R1: x.R1 + d.R1 - c.src.R1, C1: x.C1 + d.C1 - c.src.C1, R2: x.R2 + d.R1 - c.src.R1, C2: x.C2 + d.C1 - c.src.C1})
					}
				}
				// The first of the cells put down is the first taken.
				q, at := topLeft(taken), topLeft(rs)
				there := func(f string) string { return c.fix(formula.Shift(f, q[0]-at[0], q[1]-at[1])) }
				el = ruleFormulas(bytes.Clone(el), there)
				p := put{el: withSqref(el, func(string) string { return sqrefOfRanges(cells) }), cells: cells, ext: i == 1}
				for _, rec := range recs {
					p.args = append(p.args, condFormulas(rec.Args, there))
				}
				puts = append(puts, p)
			}
		}
	}

	// What is left of a rule's ranges, and how far its first cell moves.
	less := func(rs, gone []grid.Range) (left []grid.Range, dr, dc int) {
		left = rs
		for _, g := range gone {
			var next []grid.Range
			for _, r := range left {
				next = append(next, subtract(r, g)...)
			}
			left = next
		}
		if len(left) == 0 {
			return nil, 0, 0
		}
		slices.SortFunc(left, func(a, b grid.Range) int { return cmp.Or(a.R1-b.R1, a.C1-b.C1) })
		was, now := topLeft(rs), topLeft(left)
		return left, now[0] - was[0], now[1] - was[1]
	}
	// The cells pasted over, and those cut, leave the rules they were on.
	leave := func(sheet string, gone []grid.Range) {
		sec := e.patches.conds[sheet]
		if sec == nil {
			return
		}
		own := e.condRecords(sheet)
		blocks, ext := single(sec, sec.rulesOf(own), own)
		mine := map[*byte]bool{}
		for i := range blocks {
			mine[&sec.blocks[i][0]] = true
		}
		for k, is := range ext {
			if is {
				mine[&sec.ext[k][0]] = true
			}
		}
		for _, p := range parted {
			if !strings.EqualFold(p.Sheet, sheet) || !overlaps(p.Areas, gone) {
				continue
			}
			left, dr, dc := less(p.Areas, gone)
			p.Areas, p.changed = left, true
			p.Args = condFormulas(p.Args, func(f string) string { return formula.Shift(f, dr, dc) })
		}
		sec.each(func(el []byte) []byte {
			sq := condSqref(el)
			rs := sqrefRanges(sq)
			if len(rs) == 0 || !overlaps(rs, gone) || bandRule.Match(el) || mine[&el[0]] {
				return el
			}
			left, dr, dc := less(rs, gone)
			if len(left) == 0 {
				return nil
			}
			el = withSqref(el, func(string) string { return sqrefOfRanges(left) })
			if dr != 0 || dc != 0 {
				el = ruleFormulas(el, func(f string) string { return formula.Shift(f, dr, dc) })
			}
			return el
		})
	}
	if c.cut {
		leave(c.from, []grid.Range{c.src})
	}
	if !c.add {
		leave(c.to, c.dst)
	}
	note := func() error {
		for _, p := range parted {
			var err error
			switch {
			case p.name == "":
				err = e.addRecord(p.Record)
			case p.changed:
				err = e.setAreas(p.Record, p.Areas)
			}
			if err != nil {
				return err
			}
		}
		return nil
	}
	if len(puts) == 0 {
		return note, nil
	}

	sec := e.condsOf(c.to)
	ids := e.freshCondIDs()
	// Keep the first matching element, just as a search from the start
	// would. Joining cells changes the range, never the indexed body.
	first := [2]map[string]int{}
	if same {
		for i, list := range [][][]byte{sec.blocks, sec.ext} {
			first[i] = make(map[string]int, len(list))
			for j := len(list) - 1; j >= 0; j-- {
				first[i][string(ruleBody(list[j]))] = j
			}
		}
	}
	for _, p := range puts {
		list, index := &sec.blocks, first[0]
		if p.ext {
			list, index = &sec.ext, first[1]
		}
		if at, found := index[string(ruleBody(p.el))]; found {
			// Only where they touch: bars apart have a scale of their own.
			rs := sqrefRanges(condSqref((*list)[at]))
			if !slices.ContainsFunc(p.cells, func(x grid.Range) bool { return len(without(x, rs, true)) > 0 }) {
				continue // they are on it
			}
			if all := joinRanges(append(slices.Clone(rs), p.cells...)); len(all) <= len(rs) &&
				sameAt(elFormulas(p.el), topLeft(rs), topLeft(p.cells)) {
				(*list)[at] = withSqref((*list)[at], func(string) string { return sqrefOfRanges(all) })
				for _, o := range parted {
					if !p.ext && strings.EqualFold(o.Sheet, c.to) && sameCells(o.Areas, rs) {
						o.Areas, o.changed = all, true
					}
				}
				continue
			}
		}
		cells := joinRanges(p.cells)
		el := ids(withSqref(p.el, func(string) string { return sqrefOfRanges(cells) }))
		if same {
			key := string(ruleBody(el))
			if _, found := index[key]; !found {
				index[key] = len(*list)
			}
		}
		*list = append(*list, el)
		for _, args := range p.args {
			parted = append(parted, &partedRecord{Record: Record{Kind: "cond", Sheet: c.to, Areas: cells, Args: args}})
		}
	}
	return note, nil
}

// partedRecord is the record of a rule over several ranges, or of what a copy
// puts down of one, as a copy or a move goes on.
type partedRecord struct {
	Record
	changed bool
}

// partedRecords are the records of rules over several ranges on the sheets of a
// copy or a move, saying what the rules say as it begins to carry them.
func (e *Editor) partedRecords(c condCarry) (out []*partedRecord) {
	for _, rec := range e.Records() {
		if rec.Kind != "cond" || !rec.several() || !strings.EqualFold(rec.Sheet, c.from) && !strings.EqualFold(rec.Sheet, c.to) {
			continue
		}
		if c.cut { // its rule was rewritten so already (movedRule)
			on := sqrefOfRanges(rec.Areas)
			rec.Args = condFormulas(rec.Args, func(f string) string { return movedIn(f, rec.Sheet, on, c.move) })
		}
		out = append(out, &partedRecord{Record: rec})
	}
	return out
}

// carryPartConds takes along the rules sheets cond made that lie only partly
// in the source, and their records: each place gets a rule of its own, or a
// rule that ends where the copy begins goes on over it.
func (e *Editor) carryPartConds(c condCarry) error {
	same := strings.EqualFold(c.from, c.to)
	for _, rec := range c.recs {
		r := rec.Range()
		part := r.Intersect(c.src)
		if rec.several() || part.Empty() || part == r {
			continue
		}
		args := func(dr, dc int, fix func(string) string) []string {
			return condFormulas(rec.Args, func(f string) string { return fix(formula.Shift(f, dr, dc)) })
		}
		if c.cut {
			// First what stays, which reads as it did, and what moved where it
			// went; then what is put down, which may land on it.
			if err := e.clearRecorded(rec); err != nil {
				return err
			}
			for _, left := range subtract(r, c.src) {
				for _, left := range without(left, c.dst, same) {
					stay := func(f string) string { return movedIn(f, c.from, left.String(), c.move) }
					if _, err := e.Cond(c.from, left, args(left.R1-r.R1, left.C1-r.C1, stay)); err != nil {
						return err
					}
				}
			}
		}
		for _, d := range c.dst {
			to := grid.Range{R1: part.R1 + d.R1 - c.src.R1, C1: part.C1 + d.C1 - c.src.C1, R2: part.R2 + d.R1 - c.src.R1, C2: part.C2 + d.C1 - c.src.C1}
			if same && !c.cut {
				if within([]grid.Range{to}, r) {
					continue
				}
				if j := joinRanges([]grid.Range{r, to}); len(j) == 1 && j[0].R1 == r.R1 && j[0].C1 == r.C1 {
					e.condsOf(c.from).each(func(el []byte) []byte {
						return withSqref(el, func(sq string) string {
							if sameCells(sqrefRanges(sq), []grid.Range{r}) {
								return j[0].String()
							}
							return sq
						})
					})
					if err := e.setAreas(rec, j); err != nil {
						return err
					}
					r = j[0]
					continue
				}
			}
			fix := func(f string) string { return formula.Shift(f, to.R1-part.R1, to.C1-part.C1) }
			if c.cut {
				fix = c.fix
			}
			if _, err := e.Cond(c.to, to, args(part.R1-r.R1, part.C1-r.C1, fix)); err != nil {
				return err
			}
		}
	}
	return nil
}

// pasteOver takes cells pasted over out of the rules sheets cond made there, as
// Excel does; those that reach into the source are carryPartConds', and those
// over several ranges carryConds'.
func (e *Editor) pasteOver(sheet string, dst []grid.Range, src *grid.Range) error {
	for _, rec := range e.condRecords(sheet) {
		r := rec.Range()
		if rec.several() || src != nil && !r.Intersect(*src).Empty() || !overlaps([]grid.Range{r}, dst) {
			continue
		}
		if err := e.clearRecorded(rec); err != nil {
			return err
		}
		for _, left := range without(r, dst, true) {
			args := condFormulas(rec.Args, func(f string) string { return formula.Shift(f, left.R1-r.R1, left.C1-r.C1) })
			if _, err := e.Cond(sheet, left, args); err != nil {
				return err
			}
		}
	}
	return nil
}

// clearRecorded takes one rule sheets cond made off, and its record.
func (e *Editor) clearRecorded(rec Record) error {
	sec := e.patches.conds[rec.Sheet]
	if sec == nil {
		return dropRecords(e.f.beside(), rec.name)
	}
	recs := e.condRecords(rec.Sheet)
	k := slices.IndexFunc(recs, func(o Record) bool { return o.name == rec.name })
	if k < 0 {
		return dropRecords(e.f.beside(), rec.name)
	}
	if at := sec.rulesOf(recs)[k]; at.block >= 0 {
		rest := onlyRules(sec.blocks[at.block], func(k int) bool { return k != at.rule })
		for _, id := range idsIn(onlyRules(sec.blocks[at.block], func(k int) bool { return k == at.rule })) {
			for i, x := range sec.ext {
				sec.ext[i] = withoutID(x, id)
			}
		}
		sec.dropGone()
		if cfRuleTag.Match(rest) {
			sec.blocks[at.block] = rest
		} else {
			sec.blocks = slices.Delete(sec.blocks, at.block, at.block+1)
		}
	}
	return dropRecords(e.f.beside(), rec.name)
}

// condRecords are the rules sheets cond made on a sheet.
func (e *Editor) condRecords(sheet string) []Record {
	var out []Record
	for _, rec := range e.Records() {
		if rec.Kind == "cond" && strings.EqualFold(rec.Sheet, sheet) {
			out = append(out, rec)
		}
	}
	return out
}

// without is a range less those pasted over, when on is true.
func without(r grid.Range, over []grid.Range, on bool) []grid.Range {
	left := []grid.Range{r}
	for _, o := range over {
		if !on {
			break
		}
		var next []grid.Range
		for _, x := range left {
			next = append(next, subtract(x, o)...)
		}
		left = next
	}
	return left
}

// condSqref is the ranges of a rule's element, as written.
func condSqref(el []byte) string {
	out := ""
	withSqref(el, func(sq string) string { out = sq; return sq })
	return out
}

func sqrefOfRanges(rs []grid.Range) string {
	parts := make([]string, len(rs))
	for i, r := range rs {
		parts[i] = r.String()
	}
	return strings.Join(parts, " ")
}

// ruleBody is a rule's element without its ranges: two alike say the same,
// read from the same cell or from any.
func ruleBody(el []byte) []byte {
	return withSqref(bytes.Clone(el), func(string) string { return "" })
}

// Identical text at two origins need not mean the same rule. Join them
// only when one can be written for the other's cell without a change.
func sameAt(fs []string, a, b [2]int) bool {
	for _, f := range fs {
		if formula.Shift(f, a[0]-b[0], a[1]-b[1]) != f {
			return false
		}
	}
	return true
}

// topLeft is the cell a rule's formulas are written for: the top row and left
// column of all its ranges, whichever Excel lists first (it wrote
// "A3:C3 A5:C6 A4 C4 A2 C2" with a formula for A2: cond-copy-over).
func topLeft(rs []grid.Range) [2]int {
	at := [2]int{rs[0].R1, rs[0].C1}
	for _, r := range rs[1:] {
		at[0], at[1] = min(at[0], r.R1), min(at[1], r.C1)
	}
	return at
}

// joinRanges joins ranges that stand side by side into one. The first keeps
// its top-left cell, which a rule's formulas are written for.
func joinRanges(rs []grid.Range) []grid.Range {
	out := slices.Clone(rs)
	for again := true; again; {
		again = false
		for i := 0; i < len(out) && !again; i++ {
			for j := i + 1; j < len(out) && !again; j++ {
				a, b := out[i], out[j]
				u := a.Union(b)
				whole := within([]grid.Range{b}, a) || within([]grid.Range{a}, b) ||
					a.C1 == b.C1 && a.C2 == b.C2 && a.R1 <= b.R2+1 && b.R1 <= a.R2+1 ||
					a.R1 == b.R1 && a.R2 == b.R2 && a.C1 <= b.C2+1 && b.C1 <= a.C2+1
				if whole && (i > 0 || u.R1 == a.R1 && u.C1 == a.C1) {
					out[i], again = u, true
					out = slices.Delete(out, j, j+1)
				}
			}
		}
	}
	return out
}

// freshCondIDs gives copies of Excel 2010's rules ids of their own: a rule's
// main part and its other one name each other by them.
func (e *Editor) freshCondIDs() func(el []byte) []byte { return freshIDs(e.condIDs()) }

// condIDs are the ids of all the rules there are.
func (e *Editor) condIDs() map[string]bool {
	used := map[string]bool{}
	for _, sec := range e.patches.conds {
		for _, el := range slices.Concat(sec.blocks, sec.ext) {
			for _, m := range x14IDs.FindAllSubmatch(el, -1) {
				used[strings.ToUpper(string(m[2]))] = true
			}
		}
	}
	return used
}

// freshIDs gives the rules of one copy ids not among those used, and adds them.
func freshIDs(used map[string]bool) func(el []byte) []byte {
	ids, next := map[string]string{}, 0
	return func(el []byte) []byte {
		return x14IDs.ReplaceAllFunc(el, func(m []byte) []byte {
			g := x14IDs.FindSubmatch(m)
			id := strings.ToUpper(string(g[2]))
			for ids[id] == "" {
				next++
				if fresh := fmt.Sprintf("{5EE75000-0000-4000-9000-%012X}", next); !used[fresh] {
					ids[id], used[fresh] = fresh, true
				}
			}
			return append(append([]byte{}, g[1]...), ids[id]...)
		})
	}
}

// copyValidations puts the validations of the cells copied on every place they
// went: those that say what a rule there says already join it, as in Excel.
// Pasted whole, cells that had none leave the target with none; with formats
// alone a cell loses its own only to another; rules alone take none away.
func (e *Editor) copyValidations(sheet string, dvs []*excelize.DataValidation, src grid.Range, dst []grid.Range, what pasteWhat) error {
	if len(dvs) == 0 && !what.contents {
		return nil
	}
	if what.rules {
		if err := e.plainValidations(sheet); err != nil {
			return err
		}
	}
	var own []grid.Range // cells whose validation stays
	for _, d := range dst {
		switch {
		case what.contents:
			if err := e.dropValidation(sheet, d); err != nil {
				return err
			}
		case !what.rules:
			for _, dv := range dvs {
				for _, x := range sqrefRanges(dv.Sqref) {
					x = grid.Range{R1: x.R1 + d.R1 - src.R1, C1: x.C1 + d.C1 - src.C1, R2: x.R2 + d.R1 - src.R1, C2: x.C2 + d.C1 - src.C1}
					if err := e.dropValidation(sheet, x); err != nil {
						return err
					}
				}
			}
		}
	}
	if len(dvs) == 0 {
		return nil
	}
	now, err := e.validationsNow(sheet)
	if err == nil && what.rules {
		for _, dv := range now {
			own = append(own, sqrefRanges(dv.Sqref)...)
		}
	}
	if err != nil {
		return err
	}
	// Index by everything except the ranges. Excelize gives matching
	// prompts and error messages different pointers: intern their text,
	// keeping an absent attribute distinct from an empty one.
	text := map[string]*string{}
	key := func(d excelize.DataValidation) excelize.DataValidation {
		d.Sqref = ""
		for _, field := range []**string{&d.Error, &d.ErrorStyle, &d.ErrorTitle, &d.Prompt, &d.PromptTitle} {
			if p := *field; p != nil {
				if text[*p] == nil {
					text[*p] = p
				}
				*field = text[*p]
			}
		}
		return d
	}
	byRule := make(map[excelize.DataValidation][]int, len(now))
	for i, dv := range now {
		k := key(*dv)
		byRule[k] = append(byRule[k], i)
	}
	joined := map[int][]grid.Range{}
	before := len(now)
	for _, dv := range dvs {
		areas := sqrefRanges(dv.Sqref)
		var cells []grid.Range
		for _, d := range dst {
			for _, x := range areas {
				cells = append(cells, without(grid.Range{R1: x.R1 + d.R1 - src.R1, C1: x.C1 + d.C1 - src.C1, R2: x.R2 + d.R1 - src.R1, C2: x.C2 + d.C1 - src.C1}, own, true)...)
			}
		}
		if len(cells) == 0 {
			continue
		}
		// With rules alone the first cell pasted may have kept its own
		// validation. Write the formulas for the first that took this one.
		dr, dc := cells[0].R1-areas[0].R1, cells[0].C1-areas[0].C1
		c := *dv
		c.Formula1 = escapeXML(formula.Shift(unescapeXML(dv.Formula1), dr, dc))
		c.Formula2 = escapeXML(formula.Shift(unescapeXML(dv.Formula2), dr, dc))
		k := key(c)
		if j := slices.IndexFunc(byRule[k], func(i int) bool {
			first, err := firstRange(now[i].Sqref)
			return err == nil && sameAt(dvFormulas(&c), [2]int{first.R1, first.C1}, [2]int{cells[0].R1, cells[0].C1})
		}); j >= 0 {
			i := byRule[k][j]
			joined[i] = append(joined[i], cells...)
			continue
		}
		c.Sqref = sqrefOfRanges(joinRanges(cells))
		byRule[k] = append(byRule[k], len(now))
		now = append(now, &c)
	}
	if len(joined) > 0 {
		for i, cells := range joined {
			now[i].Sqref = sqrefOfRanges(joinRanges(append(sqrefRanges(now[i].Sqref), cells...)))
		}
		if err := e.f.beside().DeleteDataValidation(sheet); err != nil {
			return err
		}
		before = 0
	}
	for _, dv := range now[before:] {
		if err := e.f.beside().AddDataValidation(sheet, dv); err != nil {
			return err
		}
	}
	return nil
}
