package xlsx

import (
	"bytes"
	"cmp"
	"regexp"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Cells leave the conditional formats on them, as Excel's Clear Rules from
// Selected Cells has them do: a rule over other cells too stays on those, and
// says of each what it said.

// CondCleared is what sheets cond --clear did.
type CondCleared struct {
	Removed int // rules that had no cell left
	Left    int // rules the cells left, which stay on their others
	Pivots  int // rules over other cells too that are a PivotTable's own: they stay
}

// unbanded is the record of cells fmt's banded rows leave out: they were taken
// out of a banding, and fmt, which lays it again, goes by this.
const unbanded = "unbanded"

var pivotRule = regexp.MustCompile(`^<conditionalFormatting\b[^>]*\spivot="(?:1|true)"`)

// ClearCond takes the cells of r out of the conditional formats of a sheet, and
// of their records; all of the sheet's go when r is nil.
func (e *Editor) ClearCond(sheet string, r *grid.Range) (CondCleared, error) {
	var res CondCleared
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return res, err
	}
	sec := e.patches.conds[sheet]
	if r == nil {
		more := 0
		if sec != nil {
			for _, el := range sec.ext {
				more += sec.newer(el)
			}
		}
		n, err := e.clearCondIn(sheet, []grid.Range{{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols}})
		return CondCleared{Removed: n + more}, err
	}
	if sec == nil {
		return res, nil
	}
	gone := []grid.Range{*r}
	banding := false
	var ids func([]byte, int) []byte
	newer := map[*byte]int{} // before any block goes
	for _, el := range sec.ext {
		newer[&el[0]] = sec.newer(el)
	}
	for i, list := range []*[][]byte{&sec.blocks, &sec.ext} {
		var out [][]byte
		for _, el := range *list {
			was := sqrefRanges(condSqref(el))
			if !overlaps(was, gone) {
				out = append(out, el)
				continue
			}
			rules := newer[&el[0]]
			if i == 0 {
				rules = len(cfRuleTag.FindAll(el, -1))
			}
			left := lessCells(was, gone)
			if len(left) > 0 && pivotRule.Match(el) {
				// It is on the PivotTable's fields: a refresh would lay it on
				// these cells again.
				res.Pivots += rules
				out = append(out, el)
				continue
			}
			banding = banding || bandRule.Match(el)
			if len(left) == 0 {
				res.Removed += rules
				continue
			}
			res.Left += rules
			for k, part := range partsOf(left, topLeft(was), refersTo(el)) {
				x := ruleOn(bytes.Clone(el), topLeft(was), part)
				if k > 0 {
					if ids == nil {
						ids = e.freshCondIDs()
					}
					x = ids(x, k)
				}
				out = append(out, x)
			}
		}
		*list = out
	}
	for _, rec := range e.condRecords(sheet) {
		if !overlaps(rec.Areas, gone) {
			continue
		}
		at := topLeft(rec.Areas)
		parts := partsOf(lessCells(rec.Areas, gone), at, argsRefer(rec.Args))
		if len(parts) == 0 {
			if err := dropRecords(e.f, rec.name); err != nil {
				return res, err
			}
		}
		for k, part := range parts {
			now := topLeft(part)
			x := rec
			x.Areas = part
			x.Args = condFormulas(rec.Args, func(f string) string { return formula.Shift(f, now[0]-at[0], now[1]-at[1]) })
			if k == 0 {
				err = setAreas(e.f, x, part)
			} else {
				_, err = addRecord(e.f, x)
			}
			if err != nil {
				return res, err
			}
		}
	}
	if banding && !slices.ContainsFunc(e.Records(), func(rec Record) bool {
		return rec.Kind == unbanded && strings.EqualFold(rec.Sheet, sheet) && within(gone, rec.Range())
	}) {
		if _, err := addRecord(e.f, Record{Kind: unbanded, Sheet: sheet, Areas: gone}); err != nil {
			return res, err
		}
	}
	return res, nil
}

var cfRuleID = regexp.MustCompile(`\sid="([^"]*)"`)

// newer counts the rules of one of Excel 2010's blocks that are rules by themselves:
// others hold more of one in the sheet's own blocks, which names them by their id.
func (sec *condSection) newer(el []byte) (n int) {
	for _, tag := range cfRuleTag.FindAll(el, -1) {
		id := cfRuleID.FindSubmatch(tag)
		if id == nil || !slices.ContainsFunc(sec.blocks, func(b []byte) bool { return bytes.Contains(b, id[1]) }) {
			n++
		}
	}
	return n
}

// clearCondIn removes the conditional formats that lie within cells, and their
// records. It returns how many rules it removed.
func (e *Editor) clearCondIn(sheet string, cells []grid.Range) (int, error) {
	hit := func(rs []grid.Range) bool {
		return len(rs) > 0 && !slices.ContainsFunc(rs, func(x grid.Range) bool {
			return !slices.ContainsFunc(cells, func(r grid.Range) bool { return within([]grid.Range{x}, r) })
		})
	}
	cfs, err := e.CondFormats(sheet)
	if err != nil {
		return 0, err
	}
	n := 0
	for _, cf := range cfs {
		if hit(sqrefRanges(cf.Range)) {
			n++
		}
	}
	e.dropConds(sheet, func(sqref string) bool { return hit(sqrefRanges(sqref)) })
	for _, rec := range e.condRecords(sheet) {
		if hit(rec.Areas) {
			if err := dropRecords(e.f, rec.name); err != nil {
				return n, err
			}
		}
	}
	return n, nil
}

// lessCells is ranges without some cells, in as few ranges as the cut allows,
// top row first.
func lessCells(rs, gone []grid.Range) []grid.Range {
	var left []grid.Range
	for _, r := range rs {
		left = append(left, without(r, gone, true)...)
	}
	slices.SortFunc(left, func(a, b grid.Range) int { return cmp.Or(a.R1-b.R1, a.C1-b.C1) })
	return joinRanges(left)
}

// partsOf splits the ranges a rule is left on where one rule could not say for
// all of them what it said. Its formulas are written for the top row and left
// column of its ranges (see topLeft); where they go by that cell (relative) and
// it is in none of the ranges, programs differ on which cell it is. Each part
// has that cell.
func partsOf(rs []grid.Range, was [2]int, relative bool) [][]grid.Range {
	if len(rs) == 0 {
		return nil
	}
	if at := topLeft(rs); !relative || inside(rs, at[0], at[1]) {
		return [][]grid.Range{rs}
	}
	var out [][]grid.Range
	for _, r := range rs { // top row first
		i := slices.IndexFunc(out, func(part []grid.Range) bool { return part[0].C1 <= r.C1 })
		if i < 0 {
			out = append(out, []grid.Range{r})
			continue
		}
		out[i] = append(out[i], r)
	}
	return out
}

// ruleOn puts a rule written for a cell on other ranges, where it says of
// each cell what it said.
func ruleOn(el []byte, was [2]int, to []grid.Range) []byte {
	now := topLeft(to)
	el = withSqref(el, func(string) string { return sqrefOfRanges(to) })
	if dr, dc := now[0]-was[0], now[1]-was[1]; dr != 0 || dc != 0 {
		el = ruleFormulas(el, func(f string) string { return formula.Shift(f, dr, dc) })
	}
	return el
}

// argsRefer tells whether a cond entry's formulas read cells relative to its
// own, those its conditions stand for included (contains x reads the cell).
func argsRefer(args []string) bool {
	ru, err := parseRule(args, grid.Range{R1: 1, C1: 1, R2: 1, C2: 1})
	if err != nil {
		return true
	}
	o := ru.opts
	return slices.ContainsFunc([]string{o.Criteria, o.Value, o.MinValue, o.MaxValue}, formula.HasRelativeRefs)
}

// sameCells tells whether two lists of ranges name the same ones, in any order.
func sameCells(a, b []grid.Range) bool {
	return len(a) == len(b) && !slices.ContainsFunc(a, func(r grid.Range) bool { return !slices.Contains(b, r) })
}

// JoinRanges puts ranges that stand side by side together.
func JoinRanges(rs []grid.Range) []grid.Range {
	const most = 500 // each is held against each
	if len(rs) > most {
		return rs
	}
	return joinRanges(rs)
}
