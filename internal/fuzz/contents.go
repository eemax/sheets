package fuzz

import (
	"maps"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// The model of what cells hold, as far as Excel's own rules ask: whether a
// cell is empty, and whether it holds a formula, a text or a number. It
// follows them through the edit, so that a line of a batch is judged by what
// the lines before it left: each line of a do batch opens the workbook, edits
// it and saves it (in memory), so tables take in what a line types below or
// beside them when that line ends, and the next line finds them so.
//
// A script is one session: its tables take cells in when it ends.

// content is what a cell holds. unsure: something, or nothing, that the model
// cannot name (a sort moved it, a replace may have read it anew).
type content struct {
	formula string
	kind    grid.Kind
	text    string
	unsure  bool
	spill   bool // from a dynamic array's results in the file
}

func contentOf(c *grid.Cell) content {
	return content{formula: c.Formula, kind: c.Kind, text: c.Text}
}

func contentTyped(v input.Value) content {
	c := content{formula: v.Formula, kind: v.Kind}
	if v.Kind == grid.Text {
		c.text = v.Text
	}
	return c
}

func (c content) empty() bool { return c.formula == "" && c.kind == grid.Empty && !c.unsure }

// data tells whether what a cell holds makes its row one of data.
func (c content) data() bool {
	return c.formula != "" || !c.unsure && (c.kind == grid.Number || c.kind == grid.Bool)
}

// holds is what a cell holds now. After the first line of a batch its dynamic
// arrays may have been laid out again: a cell that held a result, and an empty
// one an array may reach, are unsure.
func (rc *reach) holds(k string, p [2]int) content { return rc.seen(rc.now[k], k, p) }

// held is what a cell held when the line of the batch (or the edit) began.
func (rc *reach) held(k string, p [2]int) content { return rc.seen(rc.was[k], k, p) }

func (rc *reach) seen(cells map[[2]int]content, k string, p [2]int) content {
	c, ok := cells[p]
	if rc.lines > 1 && (c.spill || !ok && slices.ContainsFunc(rc.arrays[k], func(a [2]int) bool { return mayFill(a, p) })) {
		return content{unsure: true}
	}
	return c
}

// arrayWidth is how many columns the results of a dynamic array take at most:
// those the fuzzer types and the pool holds take two.
const arrayWidth = 2

// mayFill tells whether the results of a dynamic array at a may reach p.
func mayFill(a, p [2]int) bool {
	return p[0] >= a[0] && p[1] >= a[1] && p[1] < a[1]+arrayWidth
}

func (rc *reach) hold(k string, p [2]int, c content) {
	if c.empty() {
		delete(rc.now[k], p)
		return
	}
	if rc.now[k] == nil {
		rc.now[k] = map[[2]int]content{}
	}
	rc.now[k][p] = c
}

// extent is the rows and columns that hold something now.
func (rc *reach) extent(k string) grid.Range {
	var u grid.Range
	for p := range rc.now[k] {
		if u.R2 == 0 {
			u = grid.Range{R1: p[0], C1: p[1], R2: p[0], C2: p[1]}
			continue
		}
		u.R1, u.R2, u.C1, u.C2 = min(u.R1, p[0]), max(u.R2, p[0]), min(u.C1, p[1]), max(u.C2, p[1])
	}
	return u
}

// begin starts a line of a batch, which opens the workbook the line before it
// saved.
func (rc *reach) begin() {
	if rc == nil {
		return
	}
	rc.lines++
	rc.arrays = map[string][][2]int{}
	for k, cells := range rc.now {
		for p, c := range cells {
			if marker(c.formula) == Dynamic {
				rc.arrays[k] = append(rc.arrays[k], p)
			}
		}
	}
	rc.was = map[string]map[[2]int]content{}
	for k, cells := range rc.now {
		rc.was[k] = maps.Clone(cells)
	}
	rc.typed, rc.doubt = map[string]map[[2]int]bool{}, map[string]map[[2]int]bool{}
	rc.vague, rc.opened = false, len(rc.xforms)
}

// emptied says cells hold nothing now (a clear, a move's source).
func (rc *reach) emptied(k string, rg grid.Range) {
	if rc == nil {
		return
	}
	for _, m := range []map[string]map[[2]int]bool{rc.filled, rc.doubt} {
		maps.DeleteFunc(m[k], func(p [2]int, _ bool) bool { return rg.Contains(p[0], p[1]) })
	}
	maps.DeleteFunc(rc.now[k], func(p [2]int, _ content) bool { return rg.Contains(p[0], p[1]) })
}

// pasted says from was copied (or moved) on to to, whose size is from's.
func (rc *reach) pasted(src string, from grid.Range, dst string, to grid.Range, move, values bool) {
	if rc == nil {
		return
	}
	got := map[[2]int]content{}
	for p, c := range rc.now[src] {
		if from.Contains(p[0], p[1]) {
			got[[2]int{p[0] - from.R1 + to.R1, p[1] - from.C1 + to.C1}] = c
		}
	}
	if move {
		rc.emptied(src, from)
	}
	rc.emptied(dst, to)
	for p, c := range got {
		if values && (c.formula != "" || c.spill) || c.spill {
			c = content{unsure: true} // its result, which is not followed
		}
		rc.hold(dst, p, c)
	}
}

// shuffled says a sort moved the rows of a range: what each of its cells
// holds is not known.
func (rc *reach) shuffled(k string, rg grid.Range) {
	if rc == nil {
		return
	}
	in := rg.Intersect(rc.extent(k))
	if in.Empty() {
		return
	}
	rc.emptied(k, in)
	for r := in.R1; r <= in.R2; r++ {
		for c := in.C1; c <= in.C2; c++ {
			rc.hold(k, [2]int{r, c}, content{unsure: true})
		}
	}
}

// reread says a replace may have changed what a cell holds.
func (rc *reach) reread(k string, p [2]int) {
	if c, ok := rc.now[k][p]; ok {
		c.unsure, c.text = true, ""
		rc.now[k][p] = c
	}
}

// settle ends a line of a batch: the tables take in what it typed below and
// beside them. What cannot be told ends the model when a later line follows.
func (m *model) settle() {
	rc := m.r
	if rc == nil || m.why != "" {
		return
	}
	var ks []string
	for k := range rc.typed {
		ks = append(ks, k)
	}
	slices.Sort(ks)
	for _, k := range ks {
		if len(rc.typed[k]) == 0 {
			continue
		}
		m.takeIn(k, func(r, c int) content { return rc.holds(k, [2]int{r, c}) }, func(row grid.Range) bool {
			for p, c := range rc.now[k] {
				if marker(c.formula) == Dynamic && p[0] <= row.R1 && p[1] <= row.C2 && p[1]+arrayWidth > row.C1 {
					return true
				}
			}
			return false
		}, nil)
	}
	for _, t := range rc.tables {
		t.rename(rc)
	}
}

// rename follows the names of a table's columns through what was typed in its
// header: "" where the model cannot tell (Excel numbers one it finds twice,
// and names one left empty).
func (t *table) rename(rc *reach) {
	seen := map[string]bool{}
	for i := range t.cols {
		c := &t.cols[i]
		p := [2]int{t.rg.R1, t.rg.C1 + i}
		now := rc.holds(t.sheet, p)
		switch {
		case now == rc.held(t.sheet, p) && !now.unsure && c.now != "":
		case now.unsure || now.formula != "" || now.kind != grid.Text:
			c.now = ""
		default:
			c.now = headerText(now.text)
		}
		if low := strings.ToLower(c.now); seen[low] {
			c.now = ""
		} else {
			seen[low] = true
		}
	}
}

// headerText is the text Excel keeps of one typed into a table's header
// (internal/cli/testdata/excel-edits/table-header-control.txt).
func headerText(s string) string {
	return strings.Map(func(r rune) rune {
		if r < 0x20 && r != '\t' && r != '\n' && r != '\r' {
			return '\uFFFD'
		}
		return r
	}, s)
}

// blank tells whether a cell held nothing as the edit came to it; sure is false
// when that is not known, or it held a result of a dynamic array, which gives
// way to what is typed.
func (rc *reach) blank(k string, p [2]int) (blank, sure bool) {
	had := rc.holds(k, p)
	return had.empty() || had.unsure || had.spill, !had.unsure && !had.spill
}
