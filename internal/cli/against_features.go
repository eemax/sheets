package cli

import (
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
	"github.com/eemax/sheets/internal/xlsx"
)

// What check --against calls a feature lost. A feature of the old version
// is kept when the new one has one of its kind and its identity: a
// validation or conditional format with the same type and formula, a chart
// of the same type at the same place or on the same data, perhaps grown at its
// end, a shape or picture in the same place or by the same name (pairDrawn), a
// name or table by its name. Never
// one of its kind alone: another validation, another chart on the sheet is
// no reason to say nothing of the one that is gone. Where a feature was is
// where the rows and columns added and removed since put it. A validation
// or conditional format whose cells hold another of its kind now, its rule
// edited (a bound, a list's items, a threshold: the same type, and a
// formula's own of the same shape), is changed, not lost; another type, or a
// formula of another shape (the banding sheets fmt writes over a highlight),
// is the old rule lost.

// changedFeature is a validation or conditional format the new version
// holds on the same cells as one of the old version (where the rows and
// columns added and removed put them), of the same kind, whose rule is
// another: an edit of it (a dropdown's items, a bound, a threshold), not a
// loss. Or a drawing that reads other cells, or no longer stands over its own
// (leftOver).
type changedFeature struct {
	Kind   string `json:"kind"` // validation, conditional_format, chart, …
	Where  string `json:"where"`
	What   string `json:"what,omitempty"` // as it is now
	Before string `json:"before"`         // its rule, as it was
	After  string `json:"after"`
}

// dollars gives where a reference is absolute: its text with the letters and
// numbers of each cell left out (as $.$. for $B$2, . for B2).
func dollars(ref string) string {
	if i := strings.LastIndex(ref, "!"); i >= 0 {
		ref = ref[i+1:]
	}
	var b strings.Builder
	in := false
	for i := 0; i < len(ref); i++ {
		if c := ref[i]; c == '$' || c == ':' {
			b.WriteByte(c)
			in = false
		} else if !in {
			b.WriteByte('.')
			in = true
		}
	}
	return b.String()
}

// cellPart finds a cell of a reference: its column and row, each with a $
// when absolute.
var cellPart = regexp.MustCompile(`(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)`)

// offsetRef moves the relative parts of a reference's cells dr rows and dc
// columns on (a sheet's name before the ! is left as it is).
func offsetRef(ref string, dr, dc int) string {
	if dr == 0 && dc == 0 {
		return ref
	}
	head, body := "", ref
	if i := strings.LastIndex(ref, "!"); i >= 0 {
		head, body = ref[:i+1], ref[i+1:]
	}
	return head + cellPart.ReplaceAllStringFunc(body, func(m string) string {
		p := cellPart.FindStringSubmatch(m)
		col, row := p[2], p[4]
		if p[1] == "" {
			if n, ok := grid.ColIndex(col); ok && n+dc > 0 {
				col = grid.ColName(n + dc)
			}
		}
		if p[3] == "" {
			if n, err := strconv.Atoi(row); err == nil && n+dr > 0 {
				row = strconv.Itoa(n + dr)
			}
		}
		return p[1] + col + p[3] + row
	})
}

// firstLeft gives how many rows and columns on the first cell of a feature's
// cells that the lines removed left is from where its first cell was (zero
// when that is still there).
func firstLeft(f xlsx.Feature, home string, shift shiftFunc) (int, int) {
	first := strings.Fields(strings.ReplaceAll(f.Where, "$", ""))
	if len(first) == 0 {
		return 0, 0
	}
	rg, err := grid.ParseRange(first[0])
	if err != nil {
		return 0, 0
	}
	dr, dc := 0, 0
	// Whole rows and columns, so that what happened to the other axis is not
	// asked of.
	for ; dr < rg.Rows()-1 && shift(home, strconv.Itoa(rg.R1+dr)+":"+strconv.Itoa(rg.R1+dr)) == ""; dr++ {
	}
	for ; dc < rg.Cols()-1 && shift(home, grid.ColName(rg.C1+dc)+":"+grid.ColName(rg.C1+dc)) == ""; dc++ {
	}
	return dr, dc
}

// ruleReads tells of a rule of the new version (g) that is an old one (f)
// reading other cells than the rows and columns added and removed put it on
// (home is its sheet as now named): its rule edited. One left as it was where
// those rows and columns moved what it reads (a script that inserts rows
// without rewriting the rules) shows what Excel writes.
func ruleReads(f, g xlsx.Feature, home string, shift shiftFunc) changedFeature {
	c := changedFeature{Kind: f.Kind, Where: grid.QuoteSheet(g.Sheet) + "!" + g.Where, What: g.What, Before: ruleText(f), After: ruleText(g)}
	if c.Before == c.After {
		want := f
		want.Rule = scanRule(f.Rule, false, func(ref string) string {
			if s := shift(home, ref); s != "" && !strings.Contains(s, "#REF!") {
				return s
			}
			return ref
		}, func(t string) string { return t })
		if w := ruleText(want); w != c.After {
			c.After += " (as it was, though rows or columns added or removed moved what it reads: Excel writes " + w + ")"
		}
	}
	return c
}

// ruleText shows a rule: its type, operator and formulas; a validation of no
// type allows any value.
func ruleText(f xlsx.Feature) string {
	if f.Kind == xlsx.FeatureValidation && typeKey(f.Type) == "none" {
		return "any value"
	}
	var parts []string
	for _, p := range strings.Split(f.Rule, "|") {
		if p = strings.TrimSpace(p); p != "" {
			parts = append(parts, p)
		}
	}
	return strings.TrimSpace(typeKey(f.Type) + " " + strings.Join(parts, " "))
}

// shiftFunc gives a reference of the old version (a range, a cell, or a
// chart's series as Sheet!$B$2:$B$9; unqualified ones are on home, a sheet
// as now named) as the rows and columns added and removed since move it:
// "" when it was removed.
type shiftFunc func(home, ref string) string

// lostFeatures are what the old version carries that the new one lost (see
// compareFeatures).
func lostFeatures(before, after []xlsx.Feature, renamed, tables map[string]string, shift shiftFunc) []lostFeature {
	lost, _ := compareFeatures(before, after, renamed, tables, shift)
	return lost
}

// compareFeatures gives what the old version carries that the new one lost,
// and the validations and conditional formats changed. renamed maps each old
// sheet (lower-cased) to its new name ("" for a sheet removed), tables each
// Excel table renamed (old name lower-cased) to its new name.
func compareFeatures(before, after []xlsx.Feature, renamed, tables map[string]string, shift shiftFunc) ([]lostFeature, []changedFeature) {
	return compareFeaturesAcross(before, after, renamed, tables, shift, false)
}

// compareFeaturesAcross is compareFeatures; with across, a validation or
// conditional format not found where it was is found by its kind, type and
// rule on any sheet where the new version holds one nothing else paired with
// (an undo of cells moved to another sheet, which restored them: nothing is
// known of the sheet or the places they went to).
func compareFeaturesAcross(before, after []xlsx.Feature, renamed, tables map[string]string, shift shiftFunc, across bool) ([]lostFeature, []changedFeature) {
	if shift == nil {
		shift = func(_, ref string) string { return ref }
	}
	used := make([]bool, len(after))
	// nowOf gives the sheet a feature of the old version is on, as now named.
	nowOf := func(f xlsx.Feature) (string, bool) {
		if f.Sheet == "" {
			return "", true
		}
		to, ok := renamed[strings.ToLower(f.Sheet)]
		if ok && to == "" {
			return "", false // its sheet was removed
		}
		if !ok {
			to = f.Sheet
		}
		return to, true
	}
	before = followNames(before, after, renamed, nowOf, shift)
	// movedTo gives the sheet (lower-cased) and places a feature of the old
	// version is on now, by the rows and columns added and removed, and the
	// cells cut and pasted, perhaps to another sheet ("" when they took it).
	movedTo := func(f xlsx.Feature, home string) (string, string) {
		var out []string
		sheet := strings.ToLower(home)
		for _, w := range strings.Fields(f.Where) {
			s := shift(home, w)
			if s == "" || strings.Contains(s, "#REF!") {
				continue
			}
			on := strings.ToLower(home)
			if k := strings.LastIndex(s, "!"); k >= 0 && !strings.Contains(w, "!") {
				on, s = strings.ToLower(strings.ReplaceAll(strings.Trim(s[:k], "'"), "''", "'")), s[k+1:]
			}
			if len(out) == 0 {
				sheet = on
			} else if on != sheet {
				return "", "" // split between sheets: not the feature it was
			}
			out = append(out, s)
		}
		if f.SortedTo != "" {
			return sheet, placeKey(f.SortedTo)
		}
		return sheet, placeKey(strings.Join(out, " "))
	}
	// A feature of the new version is found by a key of what it must have
	// in common with the old one (its kind, sheet, type, rule and, on the
	// first pass, place), so each old feature costs one lookup, not a scan
	// of the new ones: a sheet with tens of thousands of rules is the case.
	// pass 0 matches the same place, 1 the same feature anywhere on the
	// sheet (it moved or grew). Of a validation or conditional format the
	// passes 0 and 1 find the same rule only, the cells it reads as the rows
	// and columns added and removed put them (rules are not what they read
	// alone); pass 2 is as 0 and takes one that reads others (a dropdown pointed
	// at another list, a formula testing another column) on the cells it was
	// on: its rule edited. A rule that moved or grew is not paired with one
	// that reads other cells (pass 3 is for what is no rule): another dropdown
	// on other cells is no edit of the one that was, which is lost.
	type bucket struct {
		idx  []int
		head int
	}
	var index [4]map[string]*bucket
	cs := func(f xlsx.Feature) string {
		if f.Chartsheet {
			return "cs"
		}
		return "-"
	}
	// The rule of a feature with the cells it reads (and the tables it reads)
	// as they are: those of the old version as the lines added and removed put
	// them, those of the new as written. A cell is told by the sheet it is on.
	cellKey := func(ref, home string) string {
		k := refKey(ref)
		if !strings.Contains(k, "!") {
			k = strings.ToLower(home) + "!" + k
		}
		return k
	}
	readsAfter := func(g xlsx.Feature) string {
		return scanRule(g.Rule, true, func(ref string) string { return cellKey(ref, g.Sheet) + dollars(ref) }, strings.ToLower)
	}
	// A rule's formula is written for the first cell of its cells: what it reads
	// by a relative reference is where that cell stands. When the lines removed
	// took the first cell (the first row of the cells deleted), the rule is the
	// one of the first cell left, a row or a column on: the old rule is read as
	// written for that cell, with what it reads relative to it moved as far.
	readsBefore := func(f xlsx.Feature, home string) string {
		dr, dc := firstLeft(f, home, shift)
		return scanRule(f.Rule, true, func(ref string) string {
			at := offsetRef(ref, dr, dc)
			if s := shift(home, at); s != "" && !strings.Contains(s, "#REF!") {
				return cellKey(s, home) + dollars(ref)
			}
			return "#ref!"
		}, func(t string) string {
			for old, now := range tables {
				t = renameTable(t, old, now)
			}
			return strings.ToLower(t)
		})
	}
	ruled := func(k xlsx.Feature) bool { return k.Kind == xlsx.FeatureValidation || k.Kind == xlsx.FeatureCond }
	// afterKey is the key of a feature of the new version.
	afterKey := func(g xlsx.Feature, pass int) string {
		if drawn(g) || pass < 2 && !ruled(g) || pass == 3 && ruled(g) {
			return "" // only rules are told by the cells they read, and an edit stays where it was
		}
		sheet, strict := strings.ToLower(g.Sheet), pass < 2
		pass %= 2
		head := g.Kind + "\x00" + cs(g) + "\x00"
		switch {
		case g.Kind == xlsx.FeatureName:
			return head + sheet + "\x00" + strings.ToLower(g.Where)
		case g.Kind == xlsx.FeatureTable:
			return head + sheet + "\x00" + strings.ToLower(g.What)
		case g.Chartsheet:
			if pass == 0 {
				return head + sheet + "\x00" + typeKey(g.Type)
			}
			return head + typeKey(g.Type)
		case g.Kind == xlsx.FeatureValidation || g.Kind == xlsx.FeatureCond:
			k := head + sheet + "\x00" + typeKey(g.Type) + "\x00" + ruleKey(g.Rule)
			if strict {
				k += "\x00" + readsAfter(g)
			}
			if pass == 0 {
				k += "\x00" + placeKey(g.Where)
			}
			return k
		}
		if pass == 0 {
			return head + sheet + "\x00" + placeKey(g.Where)
		}
		if g.Kind == xlsx.FeatureFilter {
			return head + sheet // a sheet has one
		}
		return head + sheet + "\x00" + strings.ToLower(g.What)
	}
	// beforeKey is the key an old feature looks for.
	beforeKey := func(f xlsx.Feature, home string, pass int) (string, bool) {
		if drawn(f) || pass < 2 && !ruled(f) || pass == 3 && ruled(f) {
			return "", false
		}
		sheet, strict := strings.ToLower(home), pass < 2
		pass %= 2
		reads := ""
		if strict {
			reads = "\x00" + readsBefore(f, home)
		}
		head := f.Kind + "\x00" + cs(f) + "\x00"
		switch {
		case f.Kind == xlsx.FeatureName:
			// By its name, in the scope it had.
			return head + sheet + "\x00" + strings.ToLower(f.Where), pass == 0
		case f.Kind == xlsx.FeatureTable:
			name := f.What
			if to, ok := tables[strings.ToLower(f.What)]; ok {
				name = to
			}
			return head + sheet + "\x00" + strings.ToLower(name), pass == 0
		case f.Chartsheet:
			// A chart sheet is no worksheet, so a rename of it is not
			// followed: its chart is the one chart sheet left of its type.
			if pass == 0 {
				return head + sheet + "\x00" + typeKey(f.Type), true
			}
			return head + typeKey(f.Type), true
		case f.Kind == xlsx.FeatureValidation || f.Kind == xlsx.FeatureCond:
			if pass == 0 {
				on, p := movedTo(f, home)
				return head + on + "\x00" + typeKey(f.Type) + "\x00" + ruleKey(f.Rule) + reads + "\x00" + p, p != ""
			}
			return head + sheet + "\x00" + typeKey(f.Type) + "\x00" + ruleKey(f.Rule) + reads, true
		}
		if pass == 0 {
			on, p := movedTo(f, home)
			return head + on + "\x00" + p, p != ""
		}
		if f.Kind == xlsx.FeatureMerge {
			return "", false // another merge elsewhere cannot stand in for this one
		}
		if f.Kind == xlsx.FeatureFilter {
			return head + sheet, true
		}
		return head + sheet + "\x00" + strings.ToLower(f.What), true
	}
	// match finds the feature of the new version an old one is (-1: none).
	match := func(f xlsx.Feature, pass int) int {
		home, ok := nowOf(f)
		if !ok {
			return -1
		}
		key, ok := beforeKey(f, home, pass)
		if !ok {
			return -1
		}
		if index[pass] == nil {
			index[pass] = map[string]*bucket{}
			for i, g := range after {
				k := afterKey(g, pass)
				if k == "" {
					continue
				}
				bk := index[pass][k]
				if bk == nil {
					bk = &bucket{}
					index[pass][k] = bk
				}
				bk.idx = append(bk.idx, i)
			}
		}
		bk := index[pass][key]
		if bk == nil {
			return -1
		}
		for bk.head < len(bk.idx) && used[bk.idx[bk.head]] {
			bk.head++
		}
		for _, i := range bk.idx[bk.head:] {
			if used[i] {
				continue
			}
			used[i] = true
			return i
		}
		return -1
	}
	kept := make([]bool, len(before))
	var changed []changedFeature
	// What was found again, compared (see followed).
	broken := map[int]xlsx.Feature{}
	var growth *tableGrowth
	tg := func() *tableGrowth {
		if growth == nil {
			growth = newTableGrowth(before, after, tables, nowOf, shift)
		}
		return growth
	}
	// Only a rule that changed places or disappeared needs to look for
	// pieces. Share that index between the matched and unmatched rules.
	var groups map[ruleIdentity]*ruleGroup
	group := func(f xlsx.Feature) *ruleGroup {
		if groups == nil {
			groups = groupRules(before, after)
		}
		return groups[identityOfRule(f)]
	}
	found := func(i, j, pass int) {
		f := before[i]
		home, _ := nowOf(f)
		at := ""
		if ruled(f) {
			_, at = movedTo(f, home)
		}
		pieces := func() (string, bool) {
			g := group(f)
			all := g.delta == 0
			list := g.on[strings.ToLower(after[j].Sheet)]
			if len(list) < 2 || all && len(without(rangesIn(after[j].Where), rangesIn(at))) == 0 {
				return "", all
			}
			// Only other rules meeting the destinations of these cells
			// can be pieces of this one. A rule on every row may have
			// the very same formula.
			seen := map[int]bool{j: true}
			var out []string
			for _, r := range rangesIn(piecesOf(f, home, shift)) {
				list.meeting(r, func(p rulePart) bool {
					if !seen[p.index] {
						seen[p.index] = true
						out = append(out, after[p.index].Where)
					}
					return false
				})
			}
			return strings.Join(out, " "), all
		}
		gone, c := followed(f, after[j], home, at, shift, tg, pieces, across)
		switch {
		case gone:
			broken[i] = after[j]
		case pass >= 2 && ruled(f):
			// The same rule reading other cells than the rows and columns
			// added and removed put it on (a dropdown pointed at another
			// list, a formula testing another column, a threshold cell
			// changed): the rule edited.
			changed = append(changed, ruleReads(f, after[j], home, shift))
		case c != nil:
			changed = append(changed, *c)
		default:
			if c := leftOver(f, after[j], home, shift); c != nil {
				changed = append(changed, *c)
			}
		}
	}
	pairDrawn(before, after, kept, used, nowOf, shift, tg, func(i, j int) { found(i, j, 0) })
	// A selection cleared at the beginning changes the formula as written,
	// not what any remaining cell reads. Compare from the same origin, but
	// only for a subset: a similar rule elsewhere cannot stand for a loss.
	shortened := func(f, g xlsx.Feature, home string) bool {
		var where []string
		for _, w := range strings.Fields(f.Where) {
			if s := onSheet(shift(home, w), home); s != "" && !strings.Contains(s, "#REF!") {
				where = append(where, s)
			}
		}
		from, a := ruleAreas(f.Kind, strings.Join(where, " "))
		to, b := ruleAreas(g.Kind, g.Where)
		if len(to) == 0 || cellsOf(to) >= cellsOf(from) || len(without(to, from)) != 0 {
			return false
		}
		g.Rule = scanRule(g.Rule, false, func(ref string) string {
			return formula.Shift(ref, a.R1-b.R1, a.C1-b.C1)
		}, func(t string) string { return t })
		return readsBefore(f, home) == readsAfter(g)
	}
	// What covers rows added at its end grew (ruleGrown), and what reads a
	// table's columns whole grew with the table (tableGrowth): the rules after
	// those found as they were, before one is taken for edited.
	resized := func() {
		kind := func(f xlsx.Feature, sheet string) string {
			return f.Kind + "\x00" + strings.ToLower(sheet) + "\x00" + typeKey(f.Type) + "\x00" + ruleKey(f.Rule)
		}
		var left map[string][]int
		for i, f := range before {
			home, ok := nowOf(f)
			if kept[i] || !ok || !ruled(f) {
				continue
			}
			if left == nil {
				left = map[string][]int{}
				for j, g := range after {
					if !used[j] && ruled(g) {
						k := kind(g, g.Sheet)
						left[k] = append(left[k], j)
					}
				}
			}
			key := kind(f, home)
			list := left[key]
			for tried, j := range list {
				if tried > closestMax {
					break
				}
				grew := ruleGrown(f, after[j], home, shift) || len(tg().was) > 0 && tg().feature(f, after[j], home)
				if !grew && !shortened(f, after[j], home) {
					continue
				}
				used[j], kept[i] = true, true
				// Remove the match without walking the tail, nor walking
				// the used prefix again for each row of like rules.
				copy(list[1:], list[:tried])
				left[key] = list[1:]
				if !grew {
					found(i, j, 1)
				}
				break
			}
		}
	}
	for pass := 0; pass < 4; pass++ {
		if pass == 2 {
			resized()
		}
		for i, f := range before {
			if kept[i] {
				continue
			}
			j := match(f, pass)
			if kept[i] = j >= 0; !kept[i] {
				continue
			}
			found(i, j, pass)
		}
	}
	// A table made of the cells a sheet's filter is on takes it over, with what is chosen.
	for i, f := range before {
		if kept[i] || f.Kind != xlsx.FeatureFilter {
			continue
		}
		home, ok := nowOf(f)
		on, at := movedTo(f, home)
		if !ok || at == "" {
			continue
		}
		for j, g := range after {
			if used[j] || g.Kind != xlsx.FeatureTable || strings.ToLower(g.Sheet) != on || !tookFilter(g, at) {
				continue
			}
			if kept[i] = true; g.Filter != f.What {
				changed = append(changed, changedFeature{Kind: f.Kind, Where: grid.QuoteSheet(g.Sheet) + "!" + g.FilterAt, What: g.Filter, Before: f.What, After: g.Filter})
			}
			break
		}
	}
	// A rule not kept whose cells hold another of its kind now was edited:
	// changed, the other of its type first, and of those the one whose text is
	// the closest to its own (of two highlights on the same cells, one cleared
	// and the other's threshold edited, the edit is the one it resembles).
	byPlace := map[string][]int{}
	for i, g := range after {
		if !used[i] && (g.Kind == xlsx.FeatureValidation || g.Kind == xlsx.FeatureCond) {
			k := g.Kind + "\x00" + strings.ToLower(g.Sheet) + "\x00" + placeKey(g.Where)
			byPlace[k] = append(byPlace[k], i)
		}
	}
	edit := func(i, j int) {
		f, g := before[i], after[j]
		if lostRefs(g) > lostRefs(f)-f.Broke {
			broken[i] = g
			return
		}
		changed = append(changed, changedFeature{Kind: f.Kind, Where: grid.QuoteSheet(g.Sheet) + "!" + g.Where, What: g.What, Before: ruleText(f), After: ruleText(g)})
	}
	for _, sameType := range []bool{true, false} {
		type pair struct{ i, j, apart int }
		var pairs []pair
		for i, f := range before {
			if kept[i] || f.Kind != xlsx.FeatureValidation && f.Kind != xlsx.FeatureCond {
				continue
			}
			home, ok := nowOf(f)
			on, p := movedTo(f, home)
			if !ok || p == "" {
				continue
			}
			here := byPlace[f.Kind+"\x00"+on+"\x00"+p]
			for _, j := range here {
				g := after[j]
				if used[j] || !ruleEdited(f, g, sameType) {
					continue
				}
				if len(here) > closestMax {
					// Too many on the cells to tell the closest of each: the first.
					used[j], kept[i] = true, true
					edit(i, j)
					break
				}
				pairs = append(pairs, pair{i, j, textApart(ruleText(f), ruleText(g))})
			}
		}
		sort.SliceStable(pairs, func(a, b int) bool { return pairs[a].apart < pairs[b].apart })
		for _, q := range pairs {
			if kept[q.i] || used[q.j] {
				continue
			}
			used[q.j], kept[q.i] = true, true
			edit(q.i, q.j)
		}
	}
	if changed == nil {
		changed = []changedFeature{}
	}
	if across {
		rest := map[string][]int{} // the rules of the new version nothing paired with, by what they are
		ruleOf := func(f xlsx.Feature) string { return f.Kind + "\x00" + typeKey(f.Type) + "\x00" + ruleKey(f.Rule) }
		for i, g := range after {
			if !used[i] && (g.Kind == xlsx.FeatureValidation || g.Kind == xlsx.FeatureCond) {
				rest[ruleOf(g)] = append(rest[ruleOf(g)], i)
			}
		}
		for i, f := range before {
			if kept[i] || f.Kind != xlsx.FeatureValidation && f.Kind != xlsx.FeatureCond {
				continue
			}
			if idx := rest[ruleOf(f)]; len(idx) > 0 {
				used[idx[0]], kept[i] = true, true
				rest[ruleOf(f)] = idx[1:]
			}
		}
	}
	// still tells whether each cell a rule was on has it yet, where the cells
	// are now: cells cut out of its range to another sheet took it along.
	looked := 0
	still := func(f xlsx.Feature, home string) bool {
		rs, first := ruleAreas(f.Kind, f.Where)
		if looked += cellsOf(rs); len(rs) == 0 || looked > stillCells {
			return false
		}
		g := group(f)
		n := 0
		for _, r := range rs {
			for row := r.R1; row <= r.R2; row++ {
				for col := r.C1; col <= r.C2; col++ {
					at, on := shift(home, grid.CellName(row, col)), strings.ToLower(home)
					if at == "" || strings.Contains(at, "#REF!") {
						continue
					}
					if k := strings.LastIndex(at, "!"); k >= 0 {
						on, at = strings.ToLower(strings.ReplaceAll(strings.Trim(at[:k], "'"), "''", "'")), at[k+1:]
					}
					r2, c2, ok := grid.ParseCell(at)
					if !ok {
						return false
					}
					want := scanRule(f.Rule, true, func(ref string) string {
						s := shift(home, offsetRef(ref, row-first.R1, col-first.C1))
						return cellKey(s, home) + dollars(ref)
					}, strings.ToLower)
					cell := grid.Range{R1: r2, C1: c2, R2: r2, C2: c2}
					if !g.on[on].meeting(cell, func(p rulePart) bool {
						now := after[p.index]
						return want == scanRule(now.Rule, true, func(ref string) string {
							return cellKey(offsetRef(ref, r2-p.row, c2-p.col), now.Sheet) + dollars(ref)
						}, strings.ToLower)
					}) {
						return false
					}
					n++
				}
			}
		}
		return n > 0
	}
	var out []lostFeature
	for i, f := range before {
		now, gone := broken[i]
		if kept[i] && !gone {
			continue
		}
		if home, ok := nowOf(f); ok && !gone && ruled(f) && still(f, home) {
			continue
		}
		if !gone {
			switch f.Kind {
			case xlsx.FeatureFilter, xlsx.FeatureBreak, xlsx.FeatureProtected, xlsx.FeatureScenario:
				home, ok := nowOf(f)
				if !ok && f.Kind != xlsx.FeatureScenario {
					continue // went with its sheet
				}
				if _, at := movedTo(f, home); ok && f.Where != "" && at == "" {
					continue // went with its cells
				}
			}
		}
		where, what := f.Where, f.What // a name of the workbook
		if f.Sheet != "" {
			where = grid.QuoteSheet(f.Sheet) + "!" + f.Where
		}
		if f.Chartsheet {
			where, what = grid.QuoteSheet(f.Sheet), strings.TrimSpace(what+" on a chart sheet")
		}
		if f.Kind == xlsx.FeatureValidation || f.Kind == xlsx.FeatureCond {
			// Which rule it was (its operator and values), where several of a kind
			// were on the cells.
			what = strings.TrimSpace(what + ": " + ruleText(f))
		}
		if gone {
			what = strings.TrimSpace(what + " is there, but broken: " + followedText(now))
		}
		out = append(out, lostFeature{Kind: f.Kind, Where: where, What: what})
	}
	if out == nil {
		out = []lostFeature{}
	}
	if !across {
		changed = append(changed, opened(before, after, nowOf, shift)...)
	}
	return out, changed
}

// opened are the protected ranges of the new version that take in cells no range of the old
// one did: more of a locked sheet is open to whom they let in.
func opened(before, after []xlsx.Feature, nowOf func(xlsx.Feature) (string, bool), shift shiftFunc) []changedFeature {
	was := map[string][]grid.Range{} // by sheet as now named, lower-cased, where its cells are now
	for _, f := range before {
		home, ok := nowOf(f)
		if f.Kind != xlsx.FeatureProtected || !ok {
			continue
		}
		for _, w := range strings.Fields(f.Where) {
			if now := shift(home, w); now != "" && !strings.Contains(now, "#REF!") {
				k := strings.ToLower(home)
				was[k] = append(was[k], rangesIn(now)...)
			}
		}
	}
	var out []changedFeature
	for _, g := range after {
		if g.Kind != xlsx.FeatureProtected {
			continue
		}
		var more []string
		for _, r := range without(rangesIn(g.Where), was[strings.ToLower(g.Sheet)]) {
			more = append(more, r.String())
		}
		if len(more) > 0 {
			out = append(out, changedFeature{Kind: g.Kind, Where: grid.QuoteSheet(g.Sheet) + "!" + g.Where, What: g.What,
				Before: strings.Join(more, " ") + " in no protected range", After: "in this one, open to whom it lets in"})
		}
	}
	return out
}

// stillCells is how many cells of rules are looked at one by one.
const stillCells = 2000

type ruleIdentity struct{ kind, typ, rule string }

func identityOfRule(f xlsx.Feature) ruleIdentity {
	return ruleIdentity{f.Kind, f.Type, ruleKey(f.Rule)}
}

type ruleGroup struct {
	delta int // change in cells covered, across sheets
	on    map[string]ruleParts
}

type rulePart struct {
	area     grid.Range
	index    int // in the new version
	row, col int // formula origin, shared by all areas of a rule
	end      int // last row reached by this or any earlier area
}

type ruleParts []rulePart

func groupRules(before, after []xlsx.Feature) map[ruleIdentity]*ruleGroup {
	groups := map[ruleIdentity]*ruleGroup{}
	for _, f := range before {
		if f.Kind != xlsx.FeatureValidation && f.Kind != xlsx.FeatureCond {
			continue
		}
		work.Poll()
		key := identityOfRule(f)
		if groups[key] == nil {
			groups[key] = &ruleGroup{on: map[string]ruleParts{}}
		}
		groups[key].delta -= cellsOf(rangesIn(f.Where))
	}
	for i, f := range after {
		if f.Kind != xlsx.FeatureValidation && f.Kind != xlsx.FeatureCond {
			continue
		}
		work.Poll()
		g := groups[identityOfRule(f)]
		if g == nil {
			continue
		}
		areas, first := ruleAreas(f.Kind, f.Where)
		g.delta += cellsOf(areas)
		on := strings.ToLower(f.Sheet)
		for _, r := range areas {
			g.on[on] = append(g.on[on], rulePart{area: r, index: i, row: first.R1, col: first.C1})
		}
	}
	for _, g := range groups {
		for _, list := range g.on {
			slices.SortFunc(list, func(a, b rulePart) int { return a.area.R1 - b.area.R1 })
			end := 0
			for i, p := range list {
				end = max(end, p.area.R2)
				list[i].end = end
			}
		}
	}
	return groups
}

// meeting visits just the parts that can reach r, until one says yes.
func (list ruleParts) meeting(r grid.Range, visit func(rulePart) bool) bool {
	i := sort.Search(len(list), func(i int) bool { return list[i].end >= r.R1 })
	for _, p := range list[i:] {
		if p.area.R1 > r.R2 {
			break
		}
		if !p.area.Intersect(r).Empty() && visit(p) {
			return true
		}
	}
	return false
}

// ruleAreas gives where a rule stands and the origin of its formulas. A
// validation starts at its first range; conditional formatting uses the top
// row and left column of all its ranges.
func ruleAreas(kind, where string) (rs []grid.Range, first grid.Range) {
	rs = rangesIn(where)
	for i, r := range rs {
		if i == 0 {
			first = r
			if kind == xlsx.FeatureValidation {
				break
			}
		}
		first.R1, first.C1 = min(first.R1, r.R1), min(first.C1, r.C1)
	}
	return rs, first
}

// tableGrowth knows the Excel tables of both versions: what covers a table's
// columns whole takes in the rows it gets, at its top or its end.
type tableGrowth struct {
	was, now map[string]tablePlace // by the sheet's name now and the table's, lower-cased
	shift    shiftFunc
}

type tablePlace struct {
	sheet string
	rg    grid.Range
}

func newTableGrowth(before, after []xlsx.Feature, tables map[string]string, nowOf func(xlsx.Feature) (string, bool), shift shiftFunc) *tableGrowth {
	tg := &tableGrowth{map[string]tablePlace{}, map[string]tablePlace{}, shift}
	for _, g := range after {
		if rg, err := grid.ParseRange(g.Where); err == nil && g.Kind == xlsx.FeatureTable {
			tg.now[strings.ToLower(g.What)] = tablePlace{strings.ToLower(g.Sheet), rg}
		}
	}
	for _, f := range before {
		home, ok := nowOf(f)
		rg, err := grid.ParseRange(f.Where)
		if f.Kind != xlsx.FeatureTable || !ok || err != nil {
			continue
		}
		name := strings.ToLower(f.What)
		if to, ok := tables[name]; ok {
			name = strings.ToLower(to)
		}
		// Grown over what the lines left of its rows, the header aside: a table
		// that lost two rows and took one in grew by one, at its top too.
		left, data := rg.Rows()-1, rg
		data.R1 = min(rg.R1+1, rg.R2)
		if s, err := grid.ParseRange(strings.ReplaceAll(shift(home, data.String()), "$", "")); err == nil {
			left = min(left, s.Rows())
		}
		if t, ok := tg.now[name]; ok && t.sheet == strings.ToLower(home) && t.rg.Rows()-1 > left {
			tg.was[name] = tablePlace{t.sheet, rg}
		}
	}
	return tg
}

// feature tells whether g is feature f of the old version (its rule's text or
// type compared before) with all it covers and reads where the lines added
// and removed put it, or grown with a table.
func (tg *tableGrowth) feature(f, g xlsx.Feature, home string) bool {
	if f.Kind == xlsx.FeatureChart {
		if len(f.Series) == 0 || len(f.Series) != len(g.Series) {
			return false
		}
		for i := range f.Series {
			if !tg.ref(f.Series[i], g.Series[i], home, 0) {
				return false
			}
		}
		return true
	}
	from, to := strings.Fields(f.Where), strings.Fields(g.Where)
	if len(from) == 0 || len(from) != len(to) {
		return false
	}
	for i := range from {
		if !tg.ref(from[i], to[i], home, 0) {
			return false
		}
	}
	// Its formulas are written for its first cell: how far up that went.
	up := 0
	if a, err := grid.ParseRange(tg.shift(home, from[0])); err == nil {
		if b, err := grid.ParseRange(to[0]); err == nil {
			up = b.R1 - a.R1
		}
	}
	a, b := ruleRefs(f.Rule), ruleRefs(g.Rule)
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if dollars(a[i]) != dollars(b[i]) || !tg.ref(a[i], b[i], home, up) {
			return false
		}
	}
	return true
}

// ref tells whether now is reference old where the lines put it, its relative
// rows up further on, or grown over the rows its table got.
func (tg *tableGrowth) ref(old, now, home string, up int) bool {
	split := func(ref string) (string, string) {
		if i := strings.LastIndex(ref, "!"); i >= 0 {
			return strings.ToLower(strings.ReplaceAll(strings.Trim(ref[:i], "'"), "''", "'")), ref[i+1:]
		}
		return strings.ToLower(home), ref
	}
	moved := tg.shift(home, old)
	onMoved, m := split(moved)
	onNow, n := split(now)
	_, o := split(old)
	if moved == "" || onMoved != onNow {
		return false
	}
	a, err1 := grid.ParseRange(strings.ReplaceAll(m, "$", ""))
	b, err2 := grid.ParseRange(strings.ReplaceAll(n, "$", ""))
	was, err3 := grid.ParseRange(strings.ReplaceAll(o, "$", ""))
	if err1 != nil || err2 != nil || err3 != nil {
		return refKey(m) == refKey(n)
	}
	first, last, isRange := strings.Cut(o, ":")
	if !isRange {
		last = first
	}
	if c := cellPart.FindStringSubmatch(first); c != nil && c[3] == "" {
		a.R1 += up
	}
	if c := cellPart.FindStringSubmatch(last); c != nil && c[3] == "" {
		a.R2 += up
	}
	if a == b {
		return true
	}
	if a.C1 != b.C1 || a.C2 != b.C2 {
		return false
	}
	for name, t := range tg.was {
		to := tg.now[name]
		if t.sheet == onNow && was.R1 == t.rg.R1+1 && was.R2 >= t.rg.R2-1 && was.R2 <= t.rg.R2 && was.C1 >= t.rg.C1 && was.C2 <= t.rg.C2 &&
			(b.R1 == a.R1 || b.R1 == to.rg.R1+1) && (b.R2 == a.R2 || b.R2 == to.rg.R2-(t.rg.R2-was.R2)) {
			return true
		}
	}
	return false
}

// closestMax is how many rules of one kind on the same cells compareFeatures
// tells the closest pairs of; with more, an edited rule is paired with the
// first of them it could be.
const closestMax = 12

// textApart is how far two texts are from each other: the edits (a letter
// added, removed or changed) it takes to write one as the other, of their
// first 200 letters.
func textApart(a, b string) int {
	x, y := []rune(a), []rune(b)
	x, y = x[:min(len(x), 200)], y[:min(len(y), 200)]
	row := make([]int, len(y)+1)
	for j := range row {
		row[j] = j
	}
	for i := 1; i <= len(x); i++ {
		prev := row[0]
		row[0] = i
		for j := 1; j <= len(y); j++ {
			cur := row[j]
			if x[i-1] == y[j-1] {
				row[j] = prev
			} else {
				row[j] = 1 + min(prev, row[j], row[j-1])
			}
			prev = cur
		}
	}
	return row[len(y)]
}

// ruleEdited tells whether a rule of the new version, on the cells of one of
// the old, is the old one edited: of its type, or, when sameType is not
// asked, of a kindred one (a whole-number validation made a decimal one, a
// date, a text length: all a bound on a value) or a validation of no type,
// which allows any value and stands in for any (the rule cleared, its message
// kept); and, for a rule that is a formula of its own (a conditional format
// by expression, a custom validation), of the same shape, as a threshold
// edited is and the banding that replaced a highlight is not. Another rule on
// the same cells (a list where a number was, data bars for a highlight) is
// the old one lost.
func ruleEdited(f, g xlsx.Feature, sameType bool) bool {
	tf, tg := typeKey(f.Type), typeKey(g.Type)
	if tf != tg {
		if sameType || f.Kind != xlsx.FeatureValidation {
			return false
		}
		return tf == "none" || tg == "none" || bounded[tf] && bounded[tg]
	}
	if tf == "expression" || tf == "custom" {
		return ruleShape(f.Rule) == ruleShape(g.Rule)
	}
	return true
}

// bounded are the validations that bound a value (operator and limits).
var bounded = map[string]bool{"whole": true, "decimal": true, "date": true, "time": true, "textLength": true}

// ruleShape writes a rule's formulas with what an edit changes left out: the
// numbers and texts in them and the comparison made, as well as what ruleKey
// leaves out (the cells read, case, spaces).
func ruleShape(rule string) string {
	k := ruleKey(rule)
	var b strings.Builder
	for i := 0; i < len(k); {
		c := k[i]
		switch {
		case c == '"':
			j := i + 1
			for j < len(k) {
				if k[j] == '"' {
					if j+1 < len(k) && k[j+1] == '"' {
						j += 2
						continue
					}
					break
				}
				j++
			}
			b.WriteString(`"s"`)
			i = j + 1
		case c >= '0' && c <= '9' && (i == 0 || !nameChar(k[i-1])):
			for i < len(k) && (k[i] >= '0' && k[i] <= '9' || k[i] == '.') {
				i++
			}
			b.WriteByte('#')
		case c == '<' || c == '>' || c == '=':
			for i < len(k) && (k[i] == '<' || k[i] == '>' || k[i] == '=') {
				i++
			}
			b.WriteByte('~')
		default:
			b.WriteByte(c)
			i++
		}
	}
	return b.String()
}

// typeKey names a rule's type: a validation of no type allows any value.
func typeKey(t string) string {
	if t == "" {
		return "none"
	}
	return t
}

// refKey writes a reference to compare it: quotes, dollar signs and case
// aside.
func refKey(ref string) string {
	return strings.ToLower(strings.NewReplacer("$", "", "'", "").Replace(ref))
}

// placeKey writes where a feature is to compare it: its ranges, in order.
func placeKey(where string) string {
	parts := strings.Fields(refKey(where))
	sort.Strings(parts)
	return strings.Join(parts, " ")
}

// The ends of a sheet span can be quoted together or separately.
const ruleSheet = `(?:'(?:[^']|'')+'|[` + formula.NameChars + `]+)`

// A reference at the start of some text (a cell, a range, whole columns or
// rows, with the sheets it names), and a structured reference's name.
var (
	refAt = regexp.MustCompile(`^(?:(?:\[[0-9]+\])?` + ruleSheet + `(?:\s*:\s*` + ruleSheet + `)?!)?(?:\$?[A-Za-z]{1,3}\$?[0-9]+(?::\$?[A-Za-z]{1,3}\$?[0-9]+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[0-9]+:\$?[0-9]+)`)
	tblAt = regexp.MustCompile(`^[A-Za-z_\x{80}-\x{10FFFF}][` + formula.NameChars + `]*\[`)
)

func nameChar(b byte) bool {
	return b >= 'a' && b <= 'z' || b >= 'A' && b <= 'Z' || b >= '0' && b <= '9' || b == '_' || b == '.' || b >= 0x80
}

// ruleKey writes what a validation or conditional format says to compare it:
// what its formulas test, with the cells they read left out (rows and columns
// added or removed rewrite those, a sheet renamed the sheet's name), their
// case and spaces too. A text in quotes stays as it is.
func ruleKey(rule string) string {
	return scanRule(rule, true, func(string) string { return "{ref}" }, func(string) string { return "{table}" })
}

// scanRule goes through a rule's formulas giving each reference (a cell, a
// range, with its sheet) to ref and each structured reference to table,
// whatever they answer standing in its place; the rest is written folded
// (case and spaces left out), or as it is when fold is not asked. A text in
// quotes stays as it is.
func scanRule(rule string, fold bool, ref, table func(string) string) string {
	var b strings.Builder
	for i := 0; i < len(rule); {
		c := rule[i]
		switch {
		case c == '"':
			j := i + 1
			for j < len(rule) {
				if rule[j] == '"' {
					if j+1 < len(rule) && rule[j+1] == '"' {
						j += 2
						continue
					}
					break
				}
				j++
			}
			b.WriteString(rule[i:min(j+1, len(rule))])
			i = j + 1
			continue
		case fold && (c == ' ' || c == '\t' || c == '\n'):
			i++
			continue
		case i == 0 || !nameChar(rule[i-1]) && rule[i-1] != '!':
			if m := refAt.FindString(rule[i:]); m != "" && (i+len(m) == len(rule) || !nameChar(rule[i+len(m)]) && rule[i+len(m)] != '(' && rule[i+len(m)] != '[') {
				b.WriteString(ref(m))
				i += len(m)
				continue
			}
			if m := tblAt.FindString(rule[i:]); m != "" {
				// A structured reference: the table's name and what it picks.
				depth, j := 0, i+len(m)-1
				for ; j < len(rule); j++ {
					if rule[j] == '[' {
						depth++
					} else if rule[j] == ']' {
						if depth--; depth == 0 {
							break
						}
					}
				}
				b.WriteString(table(rule[i:min(j+1, len(rule))]))
				i = j + 1
				continue
			}
		}
		if fold {
			b.WriteString(strings.ToLower(rule[i : i+1]))
		} else {
			b.WriteByte(c)
		}
		i++
	}
	return b.String()
}

// tableRenames finds the Excel tables renamed: those of the old version
// that the new one has under no name, where the new version has a table of
// the same columns on the same sheet (as now named) under a name the old
// version had no table by, in the same range first. It maps each old name
// (lower-cased) to the new one.
func tableRenames(before, after []xlsx.Feature, renamed map[string]string) map[string]string {
	hadBefore, hasNow := map[string]bool{}, map[string]bool{}
	for _, f := range before {
		if f.Kind == xlsx.FeatureTable {
			hadBefore[strings.ToLower(f.What)] = true
		}
	}
	for _, g := range after {
		if g.Kind == xlsx.FeatureTable {
			hasNow[strings.ToLower(g.What)] = true
		}
	}
	out := map[string]string{}
	taken := map[string]bool{}
	for _, sameRange := range []bool{true, false} {
		for _, f := range before {
			if f.Kind != xlsx.FeatureTable || hasNow[strings.ToLower(f.What)] || out[strings.ToLower(f.What)] != "" {
				continue
			}
			home := f.Sheet
			if to, ok := renamed[strings.ToLower(f.Sheet)]; ok {
				home = to
			}
			for _, g := range after {
				key := strings.ToLower(g.What)
				if g.Kind != xlsx.FeatureTable || hadBefore[key] || taken[key] || !strings.EqualFold(g.Sheet, home) || g.Rule != f.Rule {
					continue
				}
				if sameRange && placeKey(g.Where) != placeKey(f.Where) {
					continue
				}
				out[strings.ToLower(f.What)] = g.What
				taken[key] = true
				break
			}
		}
	}
	return out
}

// renameTable rewrites a formula's structured references to the table old
// (any case) as to now.
func renameTable(f, old, now string) string {
	if !strings.Contains(strings.ToLower(f), strings.ToLower(old)+"[") {
		return f
	}
	var b strings.Builder
	in := false
	for i := 0; i < len(f); {
		c := f[i]
		if c == '"' {
			in = !in
		} else if !in && i+len(old) < len(f) && f[i+len(old)] == '[' && strings.EqualFold(f[i:i+len(old)], old) &&
			(i == 0 || !nameChar(f[i-1]) && f[i-1] != '!') {
			b.WriteString(now)
			i += len(old)
			continue
		}
		b.WriteByte(c)
		i++
	}
	return b.String()
}

// readsTables tells whether a sheet's formulas use one of the tables (by
// lower-cased name).
func readsTables(s *grid.Sheet, tables map[string]string) bool {
	found := false
	s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
		if found || c.Formula == "" {
			return
		}
		lf := strings.ToLower(c.Formula)
		for name := range tables {
			if strings.Contains(lf, name+"[") {
				found = true
				return
			}
		}
	})
	return found
}
