package grid

import (
	"fmt"
	"slices"
	"sort"
	"strconv"
	"strings"
)

// Outline is how a sheet's rows and columns are grouped (Data › Group): each
// line has a level, 0 for none, and a group is a run of lines of its level or
// deeper. Folding a group hides its lines and marks the line that sums it up,
// below it or (Above) over it, right of it or (Left) left of it.
type Outline struct {
	Rows, Cols []Level // runs of lines with a level above 0, in order
	// FoldedRows and FoldedCols are the lines marked as summing up a folded
	// group.
	FoldedRows, FoldedCols []int
	Above, Left            bool
}

// Level is a run of lines of one outline level, From to To inclusive.
type Level struct{ From, To, Level int }

// AddLevel adds lines n..m to runs read in order.
func AddLevel(runs []Level, n, m, level int) []Level {
	if level <= 0 || m < n {
		return runs
	}
	if k := len(runs) - 1; k >= 0 && runs[k].To == n-1 && runs[k].Level == level {
		runs[k].To = m
		return runs
	}
	return append(runs, Level{n, m, level})
}

// LevelOf is a row's level, or a column's.
func (o *Outline) LevelOf(cols bool, line int) int {
	runs := o.Rows
	if cols {
		runs = o.Cols
	}
	i, ok := slices.BinarySearchFunc(runs, line, func(r Level, n int) int {
		switch {
		case r.To < n:
			return -1
		case r.From > n:
			return 1
		}
		return 0
	})
	if !ok {
		return 0
	}
	return runs[i].Level
}

// Group is a group of rows or columns.
type Group struct {
	Cols            bool
	From, To, Level int
	// Folded: its lines are hidden, all but Shown.
	Folded bool
	Shown  []Run
	// Within a group that is folded, whose lines are hidden with it.
	Within bool
}

// Lines names the group's lines, 3:8 or B:D.
func (g Group) Lines() string { return LineText(g.Cols, g.From, g.To) }

// LineText names rows or columns: 3:8, or 3 for one; B:D, or B.
func LineText(cols bool, from, to int) string {
	name := strconv.Itoa
	if cols {
		name = ColName
	}
	if from == to {
		return name(from)
	}
	return name(from) + ":" + name(to)
}

func (g Group) String() string {
	var say []string
	if g.Level > 1 {
		say = append(say, fmt.Sprintf("level %d", g.Level))
	}
	if g.Folded && !g.Within {
		s := "folded"
		if len(g.Shown) > 0 {
			var l []string
			for _, r := range g.Shown {
				l = append(l, LineText(g.Cols, r.From, r.To))
			}
			s += ", but " + strings.Join(l, ", ") + " shown"
		}
		say = append(say, s)
	}
	if len(say) == 0 {
		return g.Lines()
	}
	return g.Lines() + " (" + strings.Join(say, ", ") + ")"
}

// Groups lists a sheet's groups of rows, or of columns: in order, each before
// those within it.
func (s *Sheet) Groups(cols bool) []Group {
	runs, hidden, marks := s.Outline.Rows, s.HiddenRows, s.Outline.FoldedRows
	before := s.Outline.Above
	if cols {
		runs, hidden, marks, before = s.Outline.Cols, s.HiddenCols, s.Outline.FoldedCols, s.Outline.Left
	}
	var out []Group
	var open []int // the groups going on, by level
	last := 0
	for _, r := range runs {
		if r.From != last+1 {
			open = open[:0]
		}
		if len(open) > r.Level {
			open = open[:r.Level]
		}
		for _, k := range open {
			out[k].To = r.To
		}
		for l := len(open) + 1; l <= r.Level; l++ {
			open = append(open, len(out))
			out = append(out, Group{Cols: cols, From: r.From, To: r.To, Level: l})
		}
		last = r.To
	}
	for i := range out {
		g := &out[i]
		var shown []Run
		at := g.From
		for _, h := range hidden[firstRun(hidden, g.From):] {
			if h.From > g.To {
				break
			}
			if h.From > at {
				shown = append(shown, Run{at, h.From - 1})
			}
			at = max(at, h.To+1)
		}
		if at <= g.To {
			shown = append(shown, Run{at, g.To})
		}
		sum := g.To + 1
		if before {
			sum = g.From - 1
		}
		_, marked := slices.BinarySearch(marks, sum)
		all := len(shown) == 1 && shown[0] == Run{g.From, g.To}
		if g.Folded = len(shown) == 0 || marked && !all; g.Folded {
			g.Shown = shown
		}
	}
	folded := 0 // to where the folded groups so far reach
	for i := range out {
		if out[i].Within = out[i].From <= folded; !out[i].Within && out[i].Folded {
			folded = out[i].To
		}
	}
	return out
}

func firstRun(runs []Run, n int) int {
	i, _ := slices.BinarySearchFunc(runs, n, func(r Run, n int) int {
		if r.To < n {
			return -1
		}
		return 1
	})
	return i
}

// Folded is where a sheet's rows and columns are folded away. It is worked
// out once, for many cells.
type Folded struct {
	s          *Sheet
	rows, cols []Group // those folded, and in no other that is: apart, in order
}

// Folded lists where a sheet is folded.
func (s *Sheet) Folded() *Folded {
	outer := func(cols bool) (out []Group) {
		for _, g := range s.Groups(cols) {
			if g.Folded && !g.Within {
				out = append(out, g)
			}
		}
		return out
	}
	return &Folded{s, outer(false), outer(true)}
}

// Away tells whether a cell cannot be seen as its row or column is in a
// folded group, and gives that group.
func (f *Folded) Away(row, col int) (Group, bool) {
	if g, ok := groupAt(f.rows, row); ok && f.s.RowHidden(row) {
		return g, true
	}
	if g, ok := groupAt(f.cols, col); ok && f.s.ColHidden(col) {
		return g, true
	}
	return Group{}, false
}

// groupAt is the group a line is in, of groups apart and in order.
func groupAt(gs []Group, line int) (Group, bool) {
	i := sort.Search(len(gs), func(i int) bool { return gs[i].To >= line })
	if i < len(gs) && gs[i].From <= line {
		return gs[i], true
	}
	return Group{}, false
}
