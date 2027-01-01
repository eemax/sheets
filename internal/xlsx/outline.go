package xlsx

import (
	"fmt"
	"reflect"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Groups of rows and columns (Data › Group), as desktop Excel makes them
// (internal/cli/testdata/excel-edits/group-*):
//
//   - a new line takes the level of the line before it, wherever it is put,
//     and shows, in a folded group too;
//   - whole rows or columns copied take their level, and whether they are
//     hidden, along; part of a row takes neither;
//   - the line that sums up a folded group carries a mark. A line put in
//     the group, or between, ends it; when that line is deleted, the next one gets it;
//   - lines ungrouped while folded stay hidden.

// maxLevel is the deepest group a file can hold: Excel shows eight levels,
// the ungrouped lines being the first.
const maxLevel = 7

// lineState is what a row or column has to do with groups.
type lineState struct {
	level          int
	hidden, folded bool
}

// lines gives a sheet's rows, or columns, to read and change. excelize has no
// call for the mark of a folded group, so it goes to the fields themselves.
type lines struct {
	e     *Editor
	sheet string
	cols  bool
	ws    reflect.Value
	at    map[int]reflect.Value
	rows  *thinSheet // in place of at, where excelize has no rows
}

func (e *Editor) linesOf(sheet string, cols bool) (*lines, error) {
	ws, err := e.worksheet(sheet)
	if err != nil {
		return nil, err
	}
	l := &lines{e: e, sheet: sheet, cols: cols, ws: ws}
	if !cols {
		l.rows = e.f.on(sheet)
	}
	l.index()
	return l, nil
}

func (l *lines) index() {
	if l.rows != nil {
		return
	}
	l.at = map[int]reflect.Value{}
	if l.cols {
		cols := l.ws.FieldByName("Cols")
		if cols.IsNil() {
			return
		}
		list := cols.Elem().FieldByName("Col")
		for i := 0; i < list.Len(); i++ {
			c := reflect.Indirect(list.Index(i))
			from, to := int(c.FieldByName("Min").Int()), int(c.FieldByName("Max").Int())
			for n := from; n <= to; n++ {
				l.at[n] = c
			}
		}
		return
	}
	list := l.e.f.sheetData(l.ws).FieldByName("Row")
	for i := 0; i < list.Len(); i++ {
		r := reflect.Indirect(list.Index(i))
		if n := int(r.FieldByName("R").Int()); n > 0 {
			l.at[n] = r
		} else {
			l.at[i+1] = r
		}
	}
}

func (l *lines) get(n int) lineState {
	if l.rows != nil {
		return l.rows.lineState(n)
	}
	v, ok := l.at[n]
	if !ok {
		return lineState{}
	}
	return lineState{int(v.FieldByName("OutlineLevel").Uint()), v.FieldByName("Hidden").Bool(), v.FieldByName("Collapsed").Bool()}
}

func (l *lines) set(n int, st lineState) error {
	was := l.get(n)
	if was == st {
		return nil
	}
	if !l.cols && was.hidden != st.hidden {
		l.e.rowsShown(l.sheet) // SUBTOTAL leaves out rows hidden
	}
	if l.rows != nil {
		l.rows.setLine(n, st)
		return nil
	}
	if err := l.hold(n, n, nil); err != nil {
		return err
	}
	v := l.at[n]
	v.FieldByName("OutlineLevel").SetUint(uint64(st.level))
	v.FieldByName("Hidden").SetBool(st.hidden)
	v.FieldByName("Collapsed").SetBool(st.folded)
	return nil
}

// hold makes lines from..to (of them, those want tells) held each on its own,
// to be changed: excelize makes those the sheet says nothing of, and takes
// columns held together apart. Told of all it will change, a caller waits for
// that once, not for each line.
func (l *lines) hold(from, to int, want func(n int) bool) error {
	if l.rows != nil {
		return nil
	}
	apart := func(n int) bool {
		v, ok := l.at[n]
		return ok && (!l.cols || v.FieldByName("Min").Int() == v.FieldByName("Max").Int())
	}
	for n := from; n <= to; n++ {
		if apart(n) || want != nil && !want(n) {
			continue
		}
		end := n
		for end < to && !apart(end+1) && (want == nil || want(end+1)) {
			end++
		}
		var err error
		hidden, made := map[int]bool{}, []int(nil)
		if l.cols {
			for k := n; k <= end; k++ {
				if v, ok := l.at[k]; !ok {
					made = append(made, k)
				} else if v.FieldByName("Hidden").Bool() {
					hidden[k] = true
				}
			}
			cols := grid.ColName(n) + ":" + grid.ColName(end)
			if l.ws.FieldByName("Cols").IsNil() { // the first it holds, it holds together
				err = l.e.f.SetColVisible(l.sheet, cols, true)
			}
			if err == nil {
				err = l.e.f.SetColVisible(l.sheet, cols, true)
			}
		} else {
			err = l.e.f.SetRowVisible(l.sheet, end, true) // and every row above it
		}
		if err != nil {
			return err
		}
		l.index()
		for k := n; k <= end; k++ {
			if !apart(k) {
				return fmt.Errorf("internal error: %s of %s is not held as expected", grid.LineText(l.cols, k, k), grid.QuoteSheet(l.sheet))
			}
		}
		for k := range hidden {
			l.at[k].FieldByName("Hidden").SetBool(true)
		}
		if len(made) > 0 {
			// excelize gives a column it makes a width of its own, as if set by
			// hand; it has the sheet's still.
			width := usualWidth(l.ws)
			for _, k := range made {
				own := width
				l.at[k].FieldByName("Width").Set(reflect.ValueOf(&own))
				l.at[k].FieldByName("CustomWidth").SetBool(false)
			}
		}
		n = end
	}
	return nil
}

// usualWidth is the stored width of a column without its own settings.
// defaultColWidth already includes padding. baseColWidth counts just the
// digits. Desktop Excel on Mac stored 8, 10 and 12 character columns as
// 8.83203125, 10.83203125 and 12.83203125 when styled.
func usualWidth(ws reflect.Value) float64 {
	chars := 8.0
	if pr := ws.FieldByName("SheetFormatPr"); !pr.IsNil() {
		if w := pr.Elem().FieldByName("DefaultColWidth").Float(); w > 0 {
			return w
		}
		if n := pr.Elem().FieldByName("BaseColWidth").Uint(); n > 0 {
			chars = float64(n)
		}
	}
	return chars + 0.83203125
}

// last is the last line with a state, or 0.
func (l *lines) last() int {
	last := 0
	if l.rows != nil {
		return l.rows.lastLine()
	}
	for n := range l.at {
		if n > last && l.get(n) != (lineState{}) {
			last = n
		}
	}
	return last
}

// depth tells Excel how deep the sheet's groups go, which it makes room for
// beside the rows.
func (l *lines) depth() error {
	deep := 0
	if l.rows != nil {
		deep = l.rows.deepest()
	}
	for _, v := range l.at {
		deep = max(deep, int(v.FieldByName("OutlineLevel").Uint()))
	}
	pr := l.ws.FieldByName("SheetFormatPr")
	if pr.IsNil() {
		if deep == 0 {
			return nil
		}
		pr.Set(reflect.New(pr.Type().Elem()))
		pr.Elem().FieldByName("DefaultRowHeight").SetFloat(15)
	}
	name := "OutlineLevelRow"
	if l.cols {
		name = "OutlineLevelCol"
	}
	pr.Elem().FieldByName(name).SetUint(uint64(deep))
	return nil
}

// summary gives the line that sums up lines from..to; 0 when there is none.
func summary(from, to int, before, cols bool) int {
	if before {
		return from - 1
	}
	if to >= grid.MaxRows || cols && to >= grid.MaxCols {
		return 0
	}
	return to + 1
}

func (e *Editor) summaryBefore(sheet string, cols bool) (bool, error) {
	p, err := e.f.beside().GetSheetProps(sheet)
	if err != nil {
		return false, err
	}
	at := p.OutlineSummaryBelow
	if cols {
		at = p.OutlineSummaryRight
	}
	return at != nil && !*at, nil
}

// GroupResult is what grouping, ungrouping, folding or unfolding did.
type GroupResult struct {
	Lines  string   // the lines it was done to, 3:8 or B:D
	Level  int      // the deepest level they have now
	Hidden string   // lines ungrouped that stay hidden
	Button string   // the line whose button folds and unfolds them, "" off the sheet
	Groups []string // the groups folded or unfolded
	Notes  []string
}

// checkLines refuses lines a sheet does not have.
func checkLines(cols bool, from, to int) error {
	last, what := grid.MaxRows, "row"
	if cols {
		last, what = grid.MaxCols, "column"
	}
	if from < 1 || to < from || to > last {
		return fmt.Errorf("%s: a sheet has %ss %s", grid.LineText(cols, from, to), what, grid.LineText(cols, 1, last))
	}
	return nil
}

// Group puts rows (or columns) from..to in a group, one level deeper than each
// is. before, when given, says where the sheet's groups are summed up: above
// (left of) them, or below (right).
func (e *Editor) Group(sheet string, cols bool, from, to int, before *bool) (GroupResult, error) {
	res := GroupResult{Lines: grid.LineText(cols, from, to)}
	if err := checkLines(cols, from, to); err != nil {
		return res, err
	}
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return res, err
	}
	l, err := e.linesOf(sheet, cols)
	if err != nil {
		return res, err
	}
	for n := from; n <= to; n++ {
		if l.get(n).level >= maxLevel {
			return res, fmt.Errorf("%s of %s is %d groups deep, as deep as Excel goes; ungroup some first", grid.LineText(cols, n, n), grid.QuoteSheet(sheet), maxLevel)
		}
	}
	if before != nil {
		if err := e.sumUp(l, *before, &res); err != nil {
			return res, err
		}
	}
	if err := l.hold(from, to, nil); err != nil {
		return res, err
	}
	for n := from; n <= to; n++ {
		st := l.get(n)
		st.level++
		res.Level = max(res.Level, st.level)
		if err := l.set(n, st); err != nil {
			return res, err
		}
	}
	return res, e.regrouped(l, &res, from, to)
}

// sumUp sets where the sheet's groups are summed up; the marks of folded ones
// go to that side.
func (e *Editor) sumUp(l *lines, before bool, res *GroupResult) error {
	was, err := e.summaryBefore(l.sheet, l.cols)
	if err != nil || was == before {
		return err
	}
	moved := map[int]bool{}
	last := l.last()
	for n := 1; n <= last; n++ {
		if !l.get(n).folded {
			continue
		}
		step := -1
		if was {
			step = 1
		}
		end := n
		for k := n + step; k >= 1 && l.get(k).level > l.get(n).level; k += step {
			end = k
		}
		st := l.get(n)
		st.folded = false
		if err := l.set(n, st); err != nil {
			return err
		}
		if end != n && end+step >= 1 {
			moved[end+step] = true
		}
	}
	for n := range moved {
		st := l.get(n)
		st.folded = true
		if err := l.set(n, st); err != nil {
			return err
		}
	}
	p, err := e.f.beside().GetSheetProps(l.sheet)
	if err != nil {
		return err
	}
	after := !before
	if l.cols {
		p.OutlineSummaryRight = &after
	} else {
		p.OutlineSummaryBelow = &after
	}
	if last > 0 {
		res.Notes = append(res.Notes, "it goes for every group of the sheet, those there were too")
	}
	return e.f.beside().SetSheetProps(l.sheet, &p)
}

// regrouped ends a change of levels.
func (e *Editor) regrouped(l *lines, res *GroupResult, from, to int) error {
	before, err := e.summaryBefore(l.sheet, l.cols)
	if err != nil {
		return err
	}
	if n := summary(from, to, before, l.cols); n > 0 {
		res.Button = grid.LineText(l.cols, n, n)
	}
	e.edits++
	return l.depth()
}

// Ungroup takes rows (or columns) from..to one group up. Lines of a folded
// group stay hidden, as Excel leaves them; the result names them.
func (e *Editor) Ungroup(sheet string, cols bool, from, to int) (GroupResult, error) {
	res := GroupResult{Lines: grid.LineText(cols, from, to)}
	if err := checkLines(cols, from, to); err != nil {
		return res, err
	}
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return res, err
	}
	l, err := e.linesOf(sheet, cols)
	if err != nil {
		return res, err
	}
	var hidden []grid.Run
	any := false
	last := min(to, l.last())
	if err := l.hold(from, last, func(n int) bool { return l.get(n).level > 0 }); err != nil {
		return res, err
	}
	for n := from; n <= last; n++ {
		st := l.get(n)
		if st.level == 0 {
			continue
		}
		any = true
		st.level--
		res.Level = max(res.Level, st.level)
		if st.hidden && st.level == 0 {
			hidden = grid.AddRun(hidden, n, n)
		}
		if err := l.set(n, st); err != nil {
			return res, err
		}
	}
	if !any {
		return res, fmt.Errorf("%s %s of %s: no group there", lineWord(cols), res.Lines, grid.QuoteSheet(sheet))
	}
	res.Hidden = runsText(cols, hidden)
	return res, e.regrouped(l, &res, from, to)
}

// lineNames is "row 5" or "rows 5, 7:9".
func lineNames(cols bool, runs []grid.Run) string {
	word := "row"
	if cols {
		word = "column"
	}
	if len(runs) != 1 || runs[0].From != runs[0].To {
		word += "s"
	}
	return word + " " + runsText(cols, runs)
}

// wasWere picks the word for one line, or for more.
func wasWere(runs []grid.Run, one, more string) string {
	if len(runs) == 1 && runs[0].From == runs[0].To {
		return one
	}
	return more
}

func runsText(cols bool, runs []grid.Run) string {
	var out []string
	for _, r := range runs {
		out = append(out, grid.LineText(cols, r.From, r.To))
	}
	return strings.Join(out, ", ")
}

// groupsAt finds the groups from..to names: those of its lines, each as far as
// it goes at the least level the range has of it; or, for lines in no group,
// the one a line sums up.
func (l *lines) groupsAt(from, to int, before bool) []grid.Run {
	var out []grid.Run
	last := max(l.last(), to)
	for n := from; n <= to; n++ {
		level := l.get(n).level
		if level == 0 {
			continue
		}
		end := n
		for end < to && l.get(end+1).level > 0 {
			end++
			level = min(level, l.get(end).level)
		}
		g := grid.Run{From: n, To: end}
		for g.From > 1 && l.get(g.From-1).level >= level {
			g.From--
		}
		for g.To < last && l.get(g.To+1).level >= level {
			g.To++
		}
		out = append(out, g)
		n = end
	}
	if len(out) > 0 {
		return out
	}
	// The line with the button.
	at, step := from-1, -1
	if before {
		at, step = to+1, 1
	}
	if level := l.get(at).level; level > 0 {
		g := grid.Run{From: at, To: at}
		for k := at + step; k >= 1 && k <= last && l.get(k).level >= level; k += step {
			g.From, g.To = min(g.From, k), max(g.To, k)
		}
		out = append(out, g)
	}
	return out
}

// Fold hides the groups rows (or columns) from..to belong to, or shows them
// again. Groups folded within one that is shown stay folded.
func (e *Editor) Fold(sheet string, cols bool, from, to int, fold bool) (GroupResult, error) {
	defer func() { e.hid = true }()
	res := GroupResult{Lines: grid.LineText(cols, from, to)}
	if err := checkLines(cols, from, to); err != nil {
		return res, err
	}
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return res, err
	}
	l, err := e.linesOf(sheet, cols)
	if err != nil {
		return res, err
	}
	before, err := e.summaryBefore(sheet, cols)
	if err != nil {
		return res, err
	}
	groups := l.groupsAt(from, to, before)
	if len(groups) == 0 {
		last := min(to, l.last())
		for n := from; !fold && n <= last; n++ {
			if l.get(n).hidden {
				return res, &CannotDo{fmt.Sprintf("%s of %s: hidden, but in no group", res.Lines, grid.QuoteSheet(sheet)), fmt.Sprintf("sheets view %s --show %s shows them", shellWord(sheet), grid.LineText(cols, from, to))}
			}
		}
		return res, &CannotDo{fmt.Sprintf("%s %s of %s: no group there", lineWord(cols), res.Lines, grid.QuoteSheet(sheet)), fmt.Sprintf("sheets %s group makes one", lineWord(cols))}
	}
	var apart []grid.Run // lines hidden, though by no fold
	filtered, marked := false, false
	if s := e.wb.Sheet(sheet); s != nil && !cols {
		filtered = s.Filtered()
	}
	for _, g := range groups {
		if err := l.hold(g.From, g.To, nil); err != nil {
			return res, err
		}
		sum := summary(g.From, g.To, before, cols)
		mark, was := lineState{}, false
		if sum > 0 {
			mark = l.get(sum)
			was = mark.folded
			mark.folded = fold
			if err := l.set(sum, mark); err != nil {
				return res, err
			}
		}
		keep := map[int]bool{} // the lines of groups folded within it
		all := true
		for n := g.From; n <= g.To; n++ {
			st := l.get(n)
			all = all && st.hidden
			if st.folded {
				step := -1
				if before {
					step = 1
				}
				for k := n + step; k >= g.From && k <= g.To && l.get(k).level > st.level; k += step {
					keep[k] = true
				}
			}
		}
		if was = was || all; was { // folded: what hid a line besides, the file does not say
			marked = true
		} else {
			for n := g.From; n <= g.To; n++ {
				if l.get(n).hidden && !keep[n] {
					apart = grid.AddRun(apart, n, n)
				}
			}
		}
		for n := g.From; n <= g.To; n++ {
			st := l.get(n)
			st.hidden = fold || keep[n]
			if err := l.set(n, st); err != nil {
				return res, err
			}
		}
		res.Groups = append(res.Groups, grid.LineText(cols, g.From, g.To))
		if !fold && len(keep) > 0 {
			res.Notes = append(res.Notes, "a group within it stays folded")
		}
		if sum > 0 {
			res.Button = grid.LineText(cols, sum, sum)
		}
	}
	switch named := lineNames(cols, apart); {
	case len(apart) == 0 && !fold && marked && filtered:
		res.Notes = append(res.Notes, "rows a filter had hidden there show now too, as in Excel, though the filter is still set")
	case len(apart) == 0:
	case fold:
		res.Notes = append(res.Notes, named+wasWere(apart, " was", " were")+" hidden already, by hand or a filter: unfolding shows "+wasWere(apart, "it", "them")+" too, as in Excel")
	default:
		res.Notes = append(res.Notes, named+", hidden by hand or a filter, "+wasWere(apart, "shows", "show")+" now too, as in Excel")
	}
	e.edits++
	return res, nil
}

// grouped tells whether a sheet has groups, or marks of them, now.
func (e *Editor) grouped(l *lines) bool { return l.last() > 0 }

// levelLines gives lines at..at+n-1, just put in, the level of the one before
// them, showing.
func (e *Editor) levelLines(sheet string, cols bool, at, n int) error {
	l, err := e.linesOf(sheet, cols)
	if err != nil || !e.grouped(l) {
		return err
	}
	before, err := e.summaryBefore(sheet, cols)
	if err != nil {
		return err
	}
	level := 0
	if at > 1 {
		level = l.get(at - 1).level
	}
	if level > 0 {
		if err := l.hold(at, at+n-1, nil); err != nil {
			return err
		}
	}
	for k := at; k < at+n; k++ {
		if err := l.set(k, lineState{level: level}); err != nil {
			return err
		}
	}
	// They show, so no group they are in is folded whole: each loses its mark.
	for ; level > 0; level-- {
		sum, step := at+n, 1
		if before {
			if l.get(at+n).level < level {
				continue // after its last line
			}
			sum, step = at-1, -1
		}
		for sum > 0 && l.get(sum).level >= level {
			sum += step
		}
		if st := l.get(sum); sum > 0 && st.folded {
			st.folded = false
			if err := l.set(sum, st); err != nil {
				return err
			}
		}
	}
	return nil
}

// markAmong tells whether a line of from..to sums up a folded group that
// stays when they go.
func (e *Editor) markAmong(sheet string, cols bool, from, to int) (bool, error) {
	l, err := e.linesOf(sheet, cols)
	if err != nil {
		return false, err
	}
	marked := false
	for n := range l.at {
		marked = marked || n >= from && n <= to && l.get(n).folded
	}
	if !marked {
		return false, nil
	}
	before, err := e.summaryBefore(sheet, cols)
	beside := l.get(from - 1)
	if before {
		beside = l.get(to + 1)
	}
	return beside.hidden && beside.level > 0, err
}

// passMark marks the line that now sums up a folded group whose own line was
// deleted: the one now at line at, or before it.
func (e *Editor) passMark(sheet string, cols bool, at int) error {
	l, err := e.linesOf(sheet, cols)
	if err != nil {
		return err
	}
	before, err := e.summaryBefore(sheet, cols)
	if err != nil {
		return err
	}
	if before {
		at--
	}
	if at < 1 {
		return nil
	}
	st := l.get(at)
	st.folded = true
	return l.set(at, st)
}

// states gives what lines from..to have to do with groups; nil when
// nothing.
func (l *lines) states(from, to int) []lineState {
	if l.last() == 0 {
		return nil
	}
	out := make([]lineState, 0, to-from+1)
	for n := from; n <= to; n++ {
		out = append(out, l.get(n))
	}
	return out
}

// wholeLines tells whether a range is whole rows, or whole columns.
func wholeLines(r grid.Range) (cols, whole bool) {
	rows := r.C1 == 1 && r.C2 == grid.MaxCols
	all := r.R1 == 1 && r.R2 == grid.MaxRows
	return all, rows != all
}

// carryLines gives whole rows or columns that were copied or moved from a
// range to others the levels of those they came from, hidden or not as those
// were, and says so.
func (e *Editor) carryLines(from string, src grid.Range, to string, targets []grid.Range, move bool) ([]string, error) {
	cols, whole := wholeLines(src)
	if !whole {
		return nil, nil
	}
	side := func(r grid.Range) (int, int) {
		if cols {
			return r.C1, r.C2
		}
		return r.R1, r.R2
	}
	a, err := e.linesOf(from, cols)
	if err != nil {
		return nil, err
	}
	b := a
	if !strings.EqualFold(from, to) {
		if b, err = e.linesOf(to, cols); err != nil {
			return nil, err
		}
	}
	if a.last() == 0 && b.last() == 0 {
		return nil, nil
	}
	n1, n2 := side(src)
	was := a.states(n1, n2)
	if was == nil {
		was = make([]lineState, n2-n1+1)
	}
	before, err := e.summaryBefore(to, cols)
	if err != nil {
		return nil, err
	}
	if move {
		for n := n1; n <= n2; n++ {
			if st := a.get(n); st.level > 0 || st.folded {
				if err := a.set(n, lineState{}); err != nil {
					return nil, err
				}
			}
		}
	}
	var hidden, out []grid.Run // out: taken out of a group, or shown
	for _, d := range targets {
		at, end := side(d)
		if err := b.hold(at, end, func(n int) bool { return was[n-at].level > 0 || was[n-at].folded || b.get(n).level > 0 }); err != nil {
			return nil, err
		}
		for i, st := range was {
			now := b.get(at + i)
			if st.level == 0 && now.level == 0 && !st.folded {
				continue // hidden by hand or a filter, or plain: as before
			}
			if err := b.set(at+i, st); err != nil {
				return nil, err
			}
			if now.level > st.level || now.level > 0 && now.hidden && !st.hidden {
				out = grid.AddRun(out, at+i, at+i)
			}
			if st.hidden {
				hidden = grid.AddRun(hidden, at+i, at+i)
			}
		}
		beside, edge := summary(at, end, before, cols), was[len(was)-1]
		if before {
			edge = was[0]
		}
		if beside > 0 && edge.hidden && edge.level > 0 {
			st := b.get(beside)
			st.folded = true
			if err := b.set(beside, st); err != nil {
				return nil, err
			}
		}
	}
	if err := b.depth(); err != nil {
		return nil, err
	}
	if a != b && move {
		if err := a.depth(); err != nil {
			return nil, err
		}
	}
	var notes []string
	verb := "copied"
	if move {
		verb = "moved"
	}
	if len(out) > 0 {
		notes = append(notes, fmt.Sprintf("%s of %s %s no longer grouped or folded as before: whole %s %s bring their own grouping, as in Excel",
			lineNames(cols, out), grid.QuoteSheet(to), wasWere(out, "is", "are"), map[bool]string{true: "columns", false: "rows"}[cols], verb))
	}
	if len(hidden) == 0 {
		return notes, nil
	}
	return append(notes, fmt.Sprintf("%s of %s: hidden, as the lines of the folded group they were %s from (sheets %s unfold %s)",
		runsText(cols, hidden), grid.QuoteSheet(to), verb, lineWord(cols), shellWord(to+"!"+grid.LineText(cols, hidden[0].From, hidden[0].To)))), nil
}

// lineWord is the command that works on rows, or on columns.
func lineWord(cols bool) string {
	if cols {
		return "cols"
	}
	return "rows"
}
