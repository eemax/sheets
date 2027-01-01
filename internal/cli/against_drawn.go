package cli

import (
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// How check --against follows what is drawn on a sheet (charts, shapes,
// pictures). Two things tell one: its place and what it is, a chart's data or
// the name of a shape or picture. Both change in one piece of work (a row
// added at the end of the data grows a chart's series, one put in above moves
// them and the chart), and a tool may leave the anchor where it was. So the
// surest pairs are made first, over all of them, and a drawing is taken for
// another's only when nothing else is left for it: a chart that went is not
// hidden by its neighbour, nor its neighbour called lost.

// How alike two drawings are, the most alike first.
const (
	drawnExact = iota // its data where the lines added and removed put it; its name
	drawnSame         // its data as it was written, or some of it
	drawnGrown        // its data where the lines put it, and more at the end
	drawnOther
)

// drawnSteps are the pairs to make, in order: at the place the lines put it,
// at the places a tool that moves drawings with the rows only, the columns
// only or neither leaves it, anywhere on the sheet, and last with other data at
// the first place: a chart edited where it is, which is reported as changed.
var drawnSteps = func() (out []drawnStep) {
	for place := range drawnPlaces {
		out = append(out, drawnStep{place, drawnExact}, drawnStep{place, drawnSame}, drawnStep{place, drawnGrown})
	}
	return append(out, drawnStep{drawnPlaces, drawnExact}, drawnStep{drawnPlaces, drawnSame}, drawnStep{drawnPlaces, drawnGrown},
		drawnStep{0, drawnOther})
}()

type drawnStep struct{ place, alike int }

// drawnPlaces is how many places a drawing is looked for at; a step at
// that place looks anywhere on the sheet.
const drawnPlaces = 4

// drawnPlacesOf gives those places of a drawing that was at was and that the lines
// put at moved ("" when they took its place).
func drawnPlacesOf(was, moved string) [drawnPlaces]string {
	out := [drawnPlaces]string{placeKey(moved), "", "", placeKey(was)}
	a, err1 := grid.ParseRange(placeKey(was))
	b, err2 := grid.ParseRange(placeKey(moved))
	if err1 == nil && err2 == nil {
		out[1] = strings.ToLower(grid.CellName(b.R1, a.C1))
		out[2] = strings.ToLower(grid.CellName(a.R1, b.C1))
	}
	return out
}

func drawn(f xlsx.Feature) bool {
	switch f.Kind {
	case xlsx.FeatureChart, xlsx.FeatureShape, xlsx.FeaturePicture:
		return !f.Chartsheet
	}
	return false
}

// pairDrawn marks as kept and used the drawings of the old version the new
// one has, and tells pair of each. tg knows the Excel tables that grew.
func pairDrawn(before, after []xlsx.Feature, kept, used []bool, nowOf func(xlsx.Feature) (string, bool), shift shiftFunc, tg func() *tableGrowth, pair func(i, j int)) {
	key := func(f xlsx.Feature, sheet string) string {
		return f.Kind + "\x00" + strings.ToLower(sheet) + "\x00" + typeKey(f.Type)
	}
	now := map[string][]int{}      // the new version's, by what they are
	nowAt := map[string][]int{}    // and their place
	nowNamed := map[string][]int{} // and their name
	for i, g := range after {
		if drawn(g) {
			k := key(g, g.Sheet)
			now[k] = append(now[k], i)
			nowAt[k+"\x00"+placeKey(g.Where)] = append(nowAt[k+"\x00"+placeKey(g.Where)], i)
			nowNamed[k+"\x00"+strings.ToLower(g.What)] = append(nowNamed[k+"\x00"+strings.ToLower(g.What)], i)
		}
	}
	type old struct {
		i      int
		key    string
		home   string
		place  [drawnPlaces]string
		series []string // its data where the lines put it ("" removed)
	}
	var olds []old
	for i, f := range before {
		home, ok := nowOf(f)
		if kept[i] || !drawn(f) || !ok {
			continue
		}
		o := old{i: i, key: key(f, home), home: home, series: make([]string, len(f.Series))}
		if len(now[o.key]) == 0 {
			continue
		}
		at := shift(home, f.Where)
		if strings.Contains(at, "#REF!") {
			at = ""
		}
		if f.SortedTo != "" {
			at = f.SortedTo
		}
		o.place = drawnPlacesOf(f.Where, at)
		for k, s := range f.Series {
			if m := shift(home, s); !strings.Contains(m, "#REF!") {
				o.series[k] = refKey(m)
			}
		}
		olds = append(olds, o)
	}
	for _, step := range drawnSteps {
		for _, o := range olds {
			f := before[o.i]
			if kept[o.i] {
				continue
			}
			var among []int
			switch {
			case step.place < drawnPlaces && o.place[step.place] == "":
				continue
			case step.place < drawnPlaces:
				among = nowAt[o.key+"\x00"+o.place[step.place]]
			case f.Kind == xlsx.FeatureChart:
				among = now[o.key]
			default:
				among = nowNamed[o.key+"\x00"+strings.ToLower(f.What)]
			}
			for _, j := range among {
				if used[j] {
					continue
				}
				alike := drawnOther
				if step.alike != drawnOther {
					alike = drawnAlike(f, after[j], o.series)
				}
				if alike == drawnOther && step.alike == drawnGrown && f.Kind == xlsx.FeatureChart && len(tg().was) > 0 && tg().feature(f, after[j], o.home) {
					alike = drawnGrown
				}
				if alike == step.alike {
					used[j], kept[o.i] = true, true
					pair(o.i, j)
					break
				}
			}
		}
	}
	// A chart of several kinds (columns and a line) that lost all series of
	// one, or gained another, is the one that was, at its place; so is one of
	// another kind that draws some of the same cells (chart set --type).
	sameCells := func(f, g xlsx.Feature, home string) bool {
		return slices.ContainsFunc(f.Series, func(s string) bool {
			at := refKey(shift(home, s))
			return slices.ContainsFunc(g.Series, func(o string) bool { return refKey(o) == at })
		})
	}
	for i, f := range before {
		home, ok := nowOf(f)
		if kept[i] || !ok || !drawn(f) || f.Kind != xlsx.FeatureChart {
			continue
		}
		at := placeKey(shift(home, f.Where))
		for j, g := range after {
			if !used[j] && drawn(g) && g.Kind == f.Kind && strings.EqualFold(g.Sheet, home) && placeKey(g.Where) == at && (partOf(f.Type, g.Type) || sameCells(f, g, home)) {
				used[j], kept[i] = true, true
				pair(i, j)
				break
			}
		}
	}
}

// partOf tells whether all kinds of one chart (column+line) are among the
// other's.
func partOf(a, b string) bool {
	x, y := strings.Split(a, "+"), strings.Split(b, "+")
	if len(x) > len(y) {
		x, y = y, x
	}
	return a != "" && b != "" && !slices.ContainsFunc(x, func(k string) bool { return !slices.Contains(y, k) })
}

// leftOver tells of a drawing that no longer stands over its cells: the rows
// and columns added or removed moved them, and it stayed where it was, or went
// with the rows only or the columns only, as tools that know little of drawings
// leave it. One put anywhere else was put there, and one told not to move with
// its cells does as told.
func leftOver(f, g xlsx.Feature, home string, shift shiftFunc) *changedFeature {
	if !drawn(f) || f.Fixed || g.Fixed || f.Where == "" {
		return nil
	}
	now := shift(home, f.Where)
	if f.SortedTo != "" {
		now = f.SortedTo
	}
	if now == "" || strings.Contains(now, "#REF!") {
		return nil
	}
	places, at := drawnPlacesOf(f.Where, now), placeKey(g.Where)
	if at == places[0] || !slices.Contains(places[1:], at) {
		return nil
	}
	return &changedFeature{Kind: g.Kind, Where: grid.QuoteSheet(g.Sheet) + "!" + g.Where, What: g.What,
		Before: "over " + strings.ToUpper(placeKey(f.Where)),
		After:  "not over the same cells: rows or columns added or removed put them at " + strings.ToUpper(places[0])}
}

// drawnAlike tells how alike a drawing of the new version (g) is to one of the
// old (f), whose data the lines added and removed put at moved.
func drawnAlike(f, g xlsx.Feature, moved []string) int {
	if f.Kind != xlsx.FeatureChart {
		if strings.EqualFold(f.What, g.What) {
			return drawnExact
		}
		return drawnOther
	}
	if len(f.Series) == 0 || len(f.Series) != len(g.Series) {
		return drawnOther
	}
	exact, same, grown := true, true, true
	var by growth
	for i, s := range g.Series {
		s = refKey(s)
		as := s == moved[i] || moved[i] == "" && strings.Contains(s, "#ref!")
		exact = exact && as
		same = same && (as || s == refKey(f.Series[i]))
		grown = grown && (as || by.takes(moved[i], s) && oneLine(s))
	}
	switch {
	case exact:
		return drawnExact
	case same:
		return drawnSame
	case grown:
		return drawnGrown
	}
	return drawnOther
}

// oneLine tells whether a reference is to cells of one row or column, as a
// series' are: one of them that took in the next column is another.
func oneLine(ref string) bool {
	rg, err := grid.ParseRange(ref[strings.LastIndex(ref, "!")+1:])
	return err == nil && (rg.Rows() == 1 || rg.Cols() == 1)
}

// growth is what the ranges of one feature grew by at their end: the same
// number of rows, or of columns, each. One range grown by itself is another
// range.
type growth struct {
	rows, cols int
}

// takes tells whether now is old with rows more at its end, or columns, as
// many as the ranges before it took (references as refKey writes them).
func (g *growth) takes(old, now string) bool {
	a, b, ok := sameSheetRanges(old, now)
	if !ok || a.R1 != b.R1 || a.C1 != b.C1 {
		return false
	}
	by := growth{b.R2 - a.R2, b.C2 - a.C2}
	if by.rows < 0 || by.cols < 0 || (by.rows > 0) == (by.cols > 0) || *g != (growth{}) && *g != by {
		return false
	}
	*g = by
	return true
}

// sameSheetRanges reads two references to one sheet.
func sameSheetRanges(a, b string) (x, y grid.Range, ok bool) {
	split := func(ref string) (string, string) {
		i := strings.LastIndex(ref, "!")
		return ref[:i+1], ref[i+1:]
	}
	onA, atA := split(a)
	onB, atB := split(b)
	x, err1 := grid.ParseRange(atA)
	y, err2 := grid.ParseRange(atB)
	return x, y, onA == onB && err1 == nil && err2 == nil
}

// ruleGrown tells whether g is rule f of the old version (of its type and
// text, compared before) on the cells the lines added and removed put it on
// and more after them, with what it reads where the lines put that or grown at
// its end: a row added below the cells of a highlight that compares each with
// the average of them all.
func ruleGrown(f, g xlsx.Feature, home string, shift shiftFunc) bool {
	from, to := strings.Fields(f.Where), strings.Fields(g.Where)
	if len(from) == 0 || len(from) != len(to) {
		return false
	}
	at := func(ref string) string {
		s := shift(home, ref)
		if strings.Contains(s, "#REF!") {
			s = ""
		}
		return refKey(s)
	}
	more := false
	for i := range from {
		a, b, ok := sameSheetRanges(at(from[i]), refKey(to[i]))
		if !ok || a.R1 != b.R1 || a.C1 != b.C1 || a.R2 > b.R2 || a.C2 > b.C2 {
			return false
		}
		more = more || a != b
	}
	if !more {
		return false
	}
	// Written for the first cell the lines removed left (see firstLeft).
	dr, dc := firstLeft(f, home, shift)
	var by growth
	return slices.EqualFunc(ruleRefs(f.Rule), ruleRefs(g.Rule), func(was, now string) bool {
		then := at(offsetRef(was, dr, dc))
		return dollars(was) == dollars(now) && then != "" && (then == refKey(now) || by.takes(then, refKey(now)))
	})
}

// ruleRefs lists the references in a rule's formulas.
func ruleRefs(rule string) []string {
	var out []string
	scanRule(rule, true, func(ref string) string { out = append(out, ref); return "" }, func(string) string { return "" })
	return out
}
