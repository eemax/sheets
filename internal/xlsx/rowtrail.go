package xlsx

import (
	"slices"
	"strconv"
	"strings"
)

// Which row of a chart was which, before an edit and after: the colour of what
// stands out, the line of what changed and the names in a title all ask
// matchRows, and nothing else.

// RowOp is a LineOp, or a change of rows the others have no word for.
type RowOp struct {
	LineOp
	// Sorted: the rows of Src on Sheet were put in another order; the row
	// that was at offset Sorted[i] is at offset i.
	Sorted []int
	// Copied: Sheet was copied as To, or To made anew where Sheet is "".
	Copied bool
}

// Trail is what an edit did to rows, columns and sheets, in the order done.
type Trail []RowOp

// trailOf is the trail of what moved cells. What a command put somewhere stands
// where nothing was, and says nothing of where it came from.
func trailOf(went []Went) (t Trail) {
	for _, w := range went {
		switch {
		case w.New != "":
			t = append(t, RowOp{LineOp: LineOp{Sheet: w.Sheet, To: w.New}, Copied: true})
		case w.Sorted:
			from := make([]int, len(w.Rows))
			for i, to := range w.Rows {
				from[to] = i
			}
			t = append(t, RowOp{LineOp: w.LineOp, Sorted: from})
		case !w.Put:
			t = append(t, RowOp{LineOp: w.LineOp})
		}
	}
	return t
}

// whence is where a cell of the file an edit left stood before it: false for
// one of a line put in since.
func (t Trail) whence(sheet string, row, col int) (string, int, int, bool) {
	for i := len(t) - 1; i >= 0; i-- {
		op := t[i]
		here := strings.EqualFold(op.Sheet, sheet)
		switch {
		case op.Copied:
			if strings.EqualFold(op.To, sheet) {
				if sheet = op.Sheet; sheet == "" {
					return "", 0, 0, false
				}
			}
			continue
		case op.Sorted != nil:
			if here && op.Src.Contains(row, col) {
				row = op.Src.R1 + op.Sorted[row-op.Src.R1]
			}
			continue
		case op.Rename != "":
			if strings.EqualFold(op.Rename, sheet) {
				sheet = op.Sheet
			}
			continue
		case op.Move:
			if strings.EqualFold(op.To, sheet) && op.Src.Contains(row-op.DR, col-op.DC) {
				sheet, row, col = op.Sheet, row-op.DR, col-op.DC
			} else if here && op.Src.Contains(row, col) {
				return "", 0, 0, false
			}
			continue
		case op.Gone:
			if here { // one of that name was put in after
				return "", 0, 0, false
			}
			continue
		}
		if !here || op.R2 > 0 && (row < op.R1 || row > op.R2) || op.C2 > 0 && (col < op.C1 || col > op.C2) {
			continue
		}
		at := &row
		if op.Cols {
			at = &col
		}
		switch {
		case op.N > 0 && *at >= op.At+op.N, op.N < 0 && *at >= op.At:
			*at -= op.N
		case op.N > 0 && *at >= op.At:
			return "", 0, 0, false
		}
	}
	return sheet, row, col, true
}

// brought tells whether a sheet was made by the edit, not as a copy of one here:
// what is drawn on it came with it from another workbook.
func (t Trail) brought(sheet string) bool {
	for i := len(t) - 1; i >= 0; i-- {
		switch op := t[i]; {
		case op.Rename != "" && strings.EqualFold(op.Rename, sheet):
			sheet = op.Sheet
		case op.Copied && strings.EqualFold(op.To, sheet):
			if op.Sheet == "" {
				return true
			}
			sheet = op.Sheet
		}
	}
	return false
}

// trailCell is the i-th cell of a row or column of cells.
type trailCell struct {
	sheet    string
	row, col int
}

func cellAt(ref string, i int) (trailCell, bool) {
	sheet, r, ok := chartArea(ref)
	if !ok || i < 0 || i >= r.Rows()*r.Cols() {
		return trailCell{}, false
	}
	if r.R1 == r.R2 {
		return trailCell{sheet, r.R1, r.C1 + i}, true
	}
	return trailCell{sheet, r.R1 + i, r.C1}, true
}

// placeOf is where a cell lies in a row or column of cells, -1 for not at all.
func placeOf(ref string, c trailCell) int {
	sheet, r, ok := chartArea(ref)
	if !ok || !strings.EqualFold(sheet, c.sheet) || !r.Contains(c.row, c.col) {
		return -1
	}
	return c.row - r.R1 + c.col - r.C1
}

func (t Trail) was(c trailCell) (trailCell, bool) {
	sheet, row, col, ok := t.whence(c.sheet, c.row, c.col)
	return trailCell{sheet, row, col}, ok
}

// sameSeries gives for each series of a chart the one it was, -1 for none: the
// one that read the same cells, else the one of its name.
func sameSeries(old, now *ChartSpec, t Trail) []int {
	out := make([]int, len(now.Series))
	used := make([]bool, len(old.Series))
	for i, sr := range now.Series {
		out[i] = -1
		c, ok := cellAt(sr.Name, 0) // of the cells the figures stand in, the first may be new
		if !ok {
			c, ok = cellAt(sr.Values, 0)
		}
		if ok {
			c, ok = t.was(c)
		}
		if !ok {
			continue
		}
		out[i] = slices.IndexFunc(old.Series, func(o SeriesSpec) bool { return placeOf(o.Name, c) == 0 || placeOf(o.Values, c) == 0 })
		if out[i] >= 0 {
			used[out[i]] = true
		}
	}
	for i, sr := range now.Series {
		if out[i] >= 0 || sr.Text == "" {
			continue
		}
		k := slices.IndexFunc(old.Series, func(o SeriesSpec) bool { return strings.EqualFold(o.Text, sr.Text) })
		if k >= 0 && !used[k] {
			out[i], used[k] = k, true
		}
	}
	return out
}

// matchRows gives for each row of a chart the one it was before an edit, -1 for
// a new one. The edit says where rows went (t); what it does not say, a row's
// name and figures together tell, then either where nothing else has it, and at
// last its place, between two rows that are known. Of rows none of this tells
// apart, none is matched.
func matchRows(old, now *ChartSpec, t Trail) []int {
	was, is := len(old.CategoryText), len(now.CategoryText)
	from := make([]int, is)
	taken := make([]bool, was)
	for i := range from {
		from[i] = -1
	}
	pair := func(i, j int) { from[i], taken[j] = j, true }

	lower := func(l []string) (out []string, has map[string]bool) {
		has = map[string]bool{}
		for _, t := range l {
			t = strings.ToLower(t)
			out, has[t] = append(out, t), true
		}
		return out, has
	}
	wasName, had := lower(old.CategoryText)
	isName, has := lower(now.CategoryText)
	series := sameSeries(old, now, t)
	figures := func(c *ChartSpec, row int, then bool) string {
		var b strings.Builder
		some := false
		for i, k := range series {
			if k < 0 {
				continue
			}
			if !then {
				k = i
			}
			b.WriteByte('|')
			if d := c.Series[k].Data; row < len(d) && isNum(d[row]) {
				b.WriteString(strconv.FormatFloat(d[row], 'g', 15, 64))
				some = true
			}
		}
		if !some {
			return ""
		}
		return b.String()
	}
	wasFig, isFig := make([]string, was), make([]string, is)
	for j := range wasFig {
		wasFig[j] = figures(old, j, true)
	}
	for i := range isFig {
		isFig[i] = figures(now, i, false)
	}
	// Another name is a corrected one where it was nowhere before, and the old
	// one is nowhere now, or only on a row that had it too.
	renamed := func(i, j int) bool {
		return isName[i] != "" && !had[isName[i]] && (!has[wasName[j]] || isFig[i] != "" && isFig[i] == wasFig[j])
	}

	// Where the edit says each row was.
	told, moved := make([]int, is), false
	for i := range told {
		told[i] = -1
		if c, ok := cellAt(now.Categories, i); ok {
			if c, ok = t.was(c); ok {
				told[i] = placeOf(old.Categories, c)
			}
		}
		moved = moved || told[i] != i
	}
	moved = moved && len(t) > 0
	for i, j := range told {
		switch {
		case j < 0 || j >= was || taken[j]:
		case !moved && isName[i] == wasName[j] && isFig[i] == wasFig[j],
			moved && (isName[i] == wasName[j] || renamed(i, j)):
			pair(i, j)
		}
	}
	// What only one row on either side has.
	only := func(wasKey, isKey func(int) string, fits func(i, j int) bool) {
		then, today := map[string][]int{}, map[string][]int{}
		for j := range wasName {
			if k := wasKey(j); !taken[j] && k != "" {
				then[k] = append(then[k], j)
			}
		}
		for i := range isName {
			if k := isKey(i); from[i] < 0 && k != "" {
				today[k] = append(today[k], i)
			}
		}
		for k, is := range today {
			if was := then[k]; len(is) == 1 && len(was) == 1 && fits(is[0], was[0]) {
				pair(is[0], was[0])
			}
		}
	}
	any := func(int, int) bool { return true }
	both := func(name, fig string) string {
		if name == "" || fig == "" {
			return ""
		}
		return name + "\x00" + fig
	}
	only(func(j int) string { return both(wasName[j], wasFig[j]) }, func(i int) string { return both(isName[i], isFig[i]) }, any)
	if !moved && slices.Equal(wasName, isName) { // figures alone are others
		for i := range from {
			if from[i] < 0 && !taken[i] {
				pair(i, i)
			}
		}
	}
	only(func(j int) string { return wasName[j] }, func(i int) string { return isName[i] }, any)
	only(func(j int) string { return wasFig[j] }, func(i int) string { return isFig[i] }, renamed)
	// One row on either side between two that are known: another name and
	// another figure at once.
	left, come := -1, -1
	for j := range taken {
		if !taken[j] {
			if left = j; slices.Contains(taken[j+1:], false) {
				left = -2
			}
			break
		}
	}
	for i := range from {
		if from[i] < 0 {
			if come = i; slices.Contains(from[i+1:], -1) {
				come = -2
			}
			break
		}
	}
	if left >= 0 && come >= 0 && was == is && renamed(come, left) {
		pair(come, left)
	}
	for i := range from {
		if from[i] >= 0 || moved && told[i] < 0 {
			continue
		}
		j := 0
		if i > 0 {
			if from[i-1] < 0 {
				continue
			}
			j = from[i-1] + 1
		}
		if j >= was || taken[j] || !renamed(i, j) {
			continue
		}
		last := i == is-1 && j == was-1
		if last || i < is-1 && from[i+1] == j+1 {
			pair(i, j)
		}
	}
	return from
}

// twins tells that a row of the chart before has gone among others of its name,
// so that nothing tells which of them it is.
func twins(old, now *ChartSpec, from []int, row int) bool {
	if row < 0 || row >= len(old.CategoryText) || slices.Contains(from, row) {
		return false
	}
	for i, t := range now.CategoryText {
		if from[i] < 0 && strings.EqualFold(t, old.CategoryText[row]) {
			return true
		}
	}
	return false
}
