package cli

import (
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// A feature found again in the new version may still not be what it was: a
// rule whose cells were deleted from under it (#REF!), one that covers fewer
// cells, a chart that draws others. What the lines added and removed, or rows
// a table got, account for is no change.

// lostRefs counts the references of a feature that are gone (#REF!).
func lostRefs(f xlsx.Feature) int {
	n := strings.Count(f.Rule, "#REF!")
	for _, reads := range [][]string{f.Series, f.Labels} {
		for _, r := range reads {
			n += strings.Count(r, "#REF!")
		}
	}
	return n
}

// drawsText shows what a feature reads: a chart's data, a shape's cell.
func drawsText(f xlsx.Feature) string {
	verb := map[string]string{xlsx.FeatureShape: "shows ", xlsx.FeatureChart: "draws ", xlsx.FeatureSparkline: "draws "}[f.Kind]
	var parts []string
	for i, r := range f.Series {
		if r == "" {
			r = "nothing"
		}
		if f.Kind == xlsx.FeatureChart && 2*i+1 < len(f.Labels) {
			if name := f.Labels[2*i]; name != "" {
				r += " named " + name
			}
			if cat := f.Labels[2*i+1]; cat != "" {
				r += " by " + cat
			}
		}
		parts = append(parts, r)
	}
	if len(parts) == 0 {
		return verb + "nothing"
	}
	return verb + strings.Join(parts, ", ")
}

// followedText shows a feature for the list of those changed.
func followedText(f xlsx.Feature) string {
	switch {
	case f.Kind == xlsx.FeatureValidation || f.Kind == xlsx.FeatureCond:
		return ruleText(f)
	case len(f.Series) > 0 || f.Kind == xlsx.FeatureChart:
		return drawsText(f)
	}
	return f.What
}

// followed compares a feature with the one it is in the new version (g, on
// sheet home as now named, at the places the lines put it, at): broken when a
// reference of it is gone that was there, else the change made to it, else
// nothing.
// pieces are the cells of the other rules like it on the sheet now, for one
// that cells cut out of it left in pieces, and whether all such rules cover as
// many cells as they did; across: after an undo, no place is
// known.
func followed(f, g xlsx.Feature, home, at string, shift shiftFunc, tg func() *tableGrowth, pieces func() (string, bool), across bool) (broken bool, change *changedFeature) {
	as := func(before, after string) *changedFeature {
		where := g.Where
		if g.Sheet != "" {
			where = grid.QuoteSheet(g.Sheet) + "!" + g.Where
		}
		if g.Chartsheet {
			where = grid.QuoteSheet(g.Sheet)
		}
		return &changedFeature{Kind: f.Kind, Where: where, What: g.What, Before: before, After: after}
	}
	// A deleted source can leave an empty series. It matches where the
	// edit took its reference (nowhere), but it no longer draws anything.
	if draws(f) && !draws(g) {
		return true, nil
	}
	if lostRefs(g) > lostRefs(f)-f.Broke {
		if f.Kind != xlsx.FeatureChart || !draws(g) {
			return true, nil
		}
		return false, as(drawsText(f), drawsText(g)) // some of it is left
	}
	if f.SortedTo != "" && !strings.EqualFold(f.SortedTo, g.Where) {
		return false, as("row now at "+f.SortedTo, "still at "+g.Where)
	}
	if f.Look != g.Look {
		look := func(s string) string {
			if s == "" {
				return "default or absent"
			}
			return s
		}
		return false, as(look(f.Look), look(g.Look))
	}
	if f.Detail != g.Detail && f.What == g.What {
		what := map[string]string{xlsx.FeatureNote: "text or author", xlsx.FeatureShape: "shape or text", xlsx.FeaturePicture: "image or drawing", xlsx.FeatureCellPicture: "image", xlsx.FeatureControl: "control", xlsx.FeatureMacro: "VBA project", xlsx.FeatureSparkline: "sparkline format", xlsx.FeatureCond: "conditional format"}[f.Kind]
		if what == "" {
			what = "appearance"
		}
		return false, as(what, "changed "+what)
	}
	if across {
		return false, nil
	}
	switch f.Kind {
	case xlsx.FeatureName, xlsx.FeatureTable:
		return false, nil // compared by the structure
	case xlsx.FeatureValidation, xlsx.FeatureCond:
		if at == "" || sameCells(at, g.Where, home, shift) || tg().feature(f, g, home) {
			return false, nil
		}
		others, all := pieces()
		if all && len(without(rangesIn(g.Where), rangesIn(at))) == 0 || sameCells(piecesOf(f, home, shift), g.Where+" "+others, home, shift) {
			return false, nil // cells cut out of it, and pasted with their part of it
		}
		was := strings.ReplaceAll(f.Where, goneAt, "")
		if was == g.Where { // it stayed, and its cells went
			return false, as("on cells now at "+shift(home, was), "on "+g.Where)
		}
		return false, as("on "+was, "on "+g.Where)
	}
	if !readsSame(f.Series, g.Series, home, shift, tg) || !readsSame(f.Labels, g.Labels, home, shift, tg) {
		return false, as(drawsText(f), drawsText(g))
	}
	switch f.Kind {
	case xlsx.FeatureNote, xlsx.FeatureLink, xlsx.FeatureFilter, xlsx.FeatureControl, xlsx.FeatureCellPicture, xlsx.FeaturePicture, xlsx.FeatureShape:
		if f.What != g.What {
			return false, as(f.What, g.What)
		}
	}
	return false, nil
}

// draws tells whether a feature reads any cells that are there.
func draws(f xlsx.Feature) bool {
	return slices.ContainsFunc(f.Series, func(r string) bool {
		return strings.TrimSpace(r) != "" && !strings.Contains(r, "#REF!")
	})
}

// piecesOf gives where each row of a rule's cells went, for one that cells
// were cut out of: they took the rule with them.
func piecesOf(f xlsx.Feature, home string, shift shiftFunc) string {
	var out []string
	for _, r := range rangesIn(f.Where) {
		if r.Rows() > 5000 || r.Cols() > 200 {
			return ""
		}
		for row := r.R1; row <= r.R2; row++ {
			whole := grid.Range{R1: row, C1: r.C1, R2: row, C2: r.C2}
			if to := shift(home, whole.String()); to != whole.String() || r.Cols() == 1 {
				out = append(out, onSheet(to, home))
				continue
			}
			for c := r.C1; c <= r.C2; c++ {
				out = append(out, onSheet(shift(home, grid.CellName(row, c)), home))
			}
		}
	}
	return strings.Join(out, " ")
}

// onSheet gives a reference's cells when they are on a sheet.
func onSheet(ref, home string) string {
	if i := strings.LastIndex(ref, "!"); i >= 0 {
		if refKey(ref[:i]) != refKey(home) {
			return ""
		}
		return ref[i+1:]
	}
	return ref
}

// readsSame tells whether what a chart or a shape reads is what it was: where
// the lines put it, as it was, or grown at its end or with a table.
func readsSame(old, now []string, home string, shift shiftFunc, tg func() *tableGrowth) bool {
	if len(old) != len(now) {
		return false
	}
	for i := range old {
		to := shift(home, old[i])
		switch {
		case refKey(old[i]) == refKey(now[i]) || refKey(to) == refKey(now[i]) || refAt.FindString(old[i]) == "" && old[i] == now[i]:
		case grewDown(to, now[i]) || tg().ref(old[i], now[i], home, 0):
		default:
			return false
		}
	}
	return true
}

// splitCells takes a reference apart: its sheet as written, and its cells.
func splitCells(ref string) (string, grid.Range, bool) {
	sheet := ""
	if i := strings.LastIndex(ref, "!"); i >= 0 {
		sheet, ref = refKey(ref[:i]), ref[i+1:]
	}
	r, err := grid.ParseRange(strings.ReplaceAll(ref, "$", ""))
	return sheet, r, err == nil
}

// grewDown tells whether now is old with more rows at its end, as it gets
// when rows are appended below.
func grewDown(old, now string) bool {
	on, a, ok1 := splitCells(old)
	to, b, ok2 := splitCells(now)
	return ok1 && ok2 && on == to && a.C1 == b.C1 && a.C2 == b.C2 && a.R1 == b.R1 && b.R2 >= a.R2 && a.R2 > a.R1
}

// sameCells tells whether a rule on the ranges now covers what it did on old:
// the same cells, however they are cut up, and at most more of the rows below
// them or of the rows and columns put in since.
func sameCells(old, now, home string, shift shiftFunc) bool {
	if old == "" {
		return false
	}
	if placeKey(old) == placeKey(now) {
		return true
	}
	a, b := rangesIn(old), rangesIn(now)
	if len(a)*len(b) > 1<<20 {
		return cellsOf(a) == cellsOf(b)
	}
	if len(without(a, b)) > 0 {
		return false
	}
	for _, more := range without(b, a) {
		below := slices.ContainsFunc(a, func(r grid.Range) bool {
			return r.C1 <= more.C1 && more.C2 <= r.C2 && r.R2 < more.R1
		})
		if !below && !putIn(more, home, shift) {
			return false
		}
	}
	return true
}

// putIn tells whether cells are all in rows, or all in columns, that were put
// in since: ones no line of the old version came to.
func putIn(r grid.Range, home string, shift shiftFunc) bool {
	const near = 64 // how far off its old place a line is looked for
	fresh := func(from, to int, line func(int) string) bool {
		if to-from >= near {
			return false
		}
		came := map[string]bool{}
		for n := max(1, from-near); n <= to+near; n++ {
			came[onSheet(shift(home, line(n)), home)] = true
		}
		for n := from; n <= to; n++ {
			if came[line(n)] {
				return false
			}
		}
		return true
	}
	return fresh(r.R1, r.R2, func(n int) string { return strconv.Itoa(n) + ":" + strconv.Itoa(n) }) ||
		fresh(r.C1, r.C2, func(n int) string { return grid.ColName(n) + ":" + grid.ColName(n) })
}

func rangesIn(where string) []grid.Range {
	var out []grid.Range
	for _, w := range strings.Fields(where) {
		if _, r, ok := splitCells(w); ok {
			out = append(out, r)
		}
	}
	return out
}

func cellsOf(rs []grid.Range) int {
	n := 0
	for _, r := range rs {
		n += r.Rows() * r.Cols()
	}
	return n
}

// without gives the cells of a that b leaves out, as ranges.
func without(a, b []grid.Range) []grid.Range {
	b = slices.Clone(b)
	sort.Slice(b, func(i, j int) bool { return b[i].R1 < b[j].R1 })
	left := slices.Clone(a)
	for _, cut := range b {
		var next []grid.Range
		for _, r := range left {
			x := grid.Range{R1: max(r.R1, cut.R1), C1: max(r.C1, cut.C1), R2: min(r.R2, cut.R2), C2: min(r.C2, cut.C2)}
			if x.R1 > x.R2 || x.C1 > x.C2 {
				next = append(next, r)
				continue
			}
			for _, p := range []grid.Range{
				{R1: r.R1, C1: r.C1, R2: x.R1 - 1, C2: r.C2},
				{R1: x.R2 + 1, C1: r.C1, R2: r.R2, C2: r.C2},
				{R1: x.R1, C1: r.C1, R2: x.R2, C2: x.C1 - 1},
				{R1: x.R1, C1: x.C2 + 1, R2: x.R2, C2: r.C2},
			} {
				if p.R1 <= p.R2 && p.C1 <= p.C2 {
					next = append(next, p)
				}
			}
		}
		if left = next; len(left) == 0 {
			break
		}
	}
	return left
}

// tables are the Excel tables of a version, as structured references see them.
func (s *sideOf) tables() []formula.Table {
	if s.tabs == nil {
		s.tabs = []formula.Table{}
		for _, sh := range s.wb.Sheets {
			for _, t := range sh.Tables {
				f := formula.Table{Name: t.Name, Sheet: sh.Name, Ref: t.Range, Totals: t.Totals, Columns: t.Columns}
				if len(t.Columns) > 0 && strings.EqualFold(sh.Get(t.Range.R1, t.Range.C1).Text, t.Columns[0]) {
					f.Headers = 1 // it shows its header row
				}
				s.tabs = append(s.tabs, f)
			}
		}
	}
	return s.tabs
}

// fewerOf tells what a workbook has less of than before that no list of
// features looks at.
func fewerOf(before, after []byte, renamed map[string]string) ([]xlsx.Fewer, error) {
	was, err := xlsx.Rest(before)
	if err != nil {
		return nil, err
	}
	now, err := xlsx.Rest(after)
	if err != nil {
		return nil, err
	}
	return xlsx.FewerThan(was, now, func(sheet string) (string, bool) {
		to, ok := renamed[strings.ToLower(sheet)]
		if !ok {
			to = sheet
		}
		return to, to != ""
	}), nil
}

func fewerText(fs []xlsx.Fewer) string {
	var parts []string
	for _, f := range fs {
		s := f.What + " " + strconv.Itoa(f.Before) + " → " + strconv.Itoa(f.After)
		if n := len(f.Sheets); n > 3 {
			s += " (" + strconv.Itoa(n) + " sheets)"
		} else if n > 0 {
			s += " (" + strings.Join(f.Sheets, ", ") + ")"
		}
		parts = append(parts, s)
	}
	return strings.Join(parts, ", ")
}
