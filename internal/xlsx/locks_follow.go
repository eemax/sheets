package xlsx

import (
	"slices"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// LockStep is where one sheet's lines or sorted rows went. A run of
// deletions from the bottom up is one step, even for thousands of runs.
type LockStep struct {
	*Went
	Deleted *grid.Deletions
}

// An inserted line inherits the preceding line's size and level, but
// not its hiding. A deletion can join two runs that were apart.
func (w LockStep) span(from, to int, inherit bool) (int, int) {
	if w.Deleted != nil {
		return from - w.Deleted.Through(from-1), to - w.Deleted.Through(to)
	}
	if w.N > 0 {
		if from >= w.At {
			from += w.N
		}
		if to >= w.At || inherit && to == w.At-1 {
			to += w.N
		}
	} else {
		if from >= w.At {
			from = max(w.At, from+w.N)
		}
		if to >= w.At {
			to = max(w.At-1, to+w.N)
		}
	}
	return from, to
}

// A sort carries whole groups with their summaries. A range cutting
// one off from its summary sorts without changing levels (groupUnits).
func (w LockStep) groups(o *grid.Outline) {
	if len(o.Rows) == 0 {
		return
	}
	at := w.Src.R1
	level := func(i int) int { return o.LevelOf(false, at+i) }
	if _, whole, _ := groupUnits(w.Sheet, w.Src, level, o.Above); !whole {
		return
	}
	order := make([]int, len(w.Rows))
	for i, dst := range w.Rows {
		order[dst] = level(i)
	}
	var out []grid.Level
	for _, r := range o.Rows {
		out = grid.AddLevel(out, r.From, min(r.To, at-1), r.Level)
	}
	for i, level := range order {
		out = grid.AddLevel(out, at+i, at+i, level)
	}
	for _, r := range o.Rows {
		out = grid.AddLevel(out, max(r.From, w.Src.R2+1), r.To, r.Level)
	}
	o.Rows = out
}

func (w LockStep) move(z *lockSizes, o *grid.Outline) {
	if w.Sorted {
		w.groups(o)
		return
	}
	if w.R2 != 0 || w.C2 != 0 {
		return // cells of a table, not whole lines
	}
	levels, hidden, sizes := &o.Rows, &z.hiddenRows, &z.heights
	if w.Cols {
		levels, hidden, sizes = &o.Cols, &z.hiddenCols, &z.widths
	}
	var groups []grid.Level
	for _, l := range *levels {
		from, to := w.span(l.From, l.To, true)
		groups = grid.AddLevel(groups, from, to, l.Level)
	}
	*levels = groups
	var next []lockSize
	for _, r := range *sizes {
		from, to := w.span(r.From, r.To, true)
		next = addSize(next, from, to, r.size)
	}
	*sizes = next
	if w.Deleted == nil {
		*hidden = grid.MoveLines(*hidden, w.At, w.N)
	} else {
		var kept []grid.Run
		for _, r := range *hidden {
			from, to := w.span(r.From, r.To, false)
			if from <= to {
				kept = grid.AddRun(kept, from, to)
			}
		}
		*hidden = kept
	}
}

func (edit LockEdit) rule(text string) string {
	for _, w := range edit.Steps {
		switch {
		case w.Deleted != nil:
			text = formula.DeleteRows(text, w.Sheet, w.Sheet, w.Deleted)
		case w.N > 0:
			text = formula.InsertLines(text, w.Sheet, w.Sheet, w.Cols, w.At, w.N)
		case w.N < 0:
			text = formula.DeleteLines(text, w.Sheet, w.Sheet, w.Cols, w.At, w.At-w.N-1)
		}
	}
	return text
}

// A note or hyperlink travels with its cell in a sort. Rules stay at
// their addresses, but take in inserted lines. Merges do neither.
func (edit LockEdit) place(r grid.Range, travels, grows bool) grid.Range {
	for _, w := range edit.Steps {
		switch {
		case w.Sorted:
			if travels && w.Src.Contains(r.R1, r.C1) {
				r = shifted(r, w.Src.R1+w.Rows[r.R1-w.Src.R1]-r.R1, 0)
			}
		case w.R2 > 0 && (r.R1 < w.R1 || r.R2 > w.R2), w.C2 > 0 && (r.C1 < w.C1 || r.C2 > w.C2):
			continue
		case w.Cols:
			r.C1, r.C2 = w.span(r.C1, r.C2, grows)
			r.C2 = min(r.C2, grid.MaxCols)
		default:
			r.R1, r.R2 = w.span(r.R1, r.R2, grows)
			r.R2 = min(r.R2, grid.MaxRows)
		}
		if r.Empty() {
			break
		}
	}
	return r
}

func (edit LockEdit) ranges(rs []grid.Range, grow bool) []grid.Range {
	var out []grid.Range
	for _, r := range rs {
		if r = edit.place(r, false, grow); !r.Empty() {
			out = append(out, r)
		}
	}
	return out
}

// Compare at the new addresses. An allowed move can change the positions
// of all of these without the batch having edited any of them directly.
func (edit LockEdit) carried(a *readSheet) *readSheet {
	if len(edit.Steps) == 0 {
		return a
	}
	v := *a
	v.Merges = edit.ranges(a.Merges, false)
	v.Validations, v.Conditionals = nil, nil
	for _, x := range a.Validations {
		if x.Ranges = edit.ranges(x.Ranges, true); len(x.Ranges) != 0 {
			x.Range = sqrefOfRanges(x.Ranges)
			x.Rule = edit.rule(x.Rule)
			v.Validations = append(v.Validations, x)
		}
	}
	for _, x := range a.Conditionals {
		if x.Ranges = edit.ranges(x.Ranges, true); len(x.Ranges) != 0 {
			x.Rule = edit.rule(x.Rule)
			v.Conditionals = append(v.Conditionals, x)
		}
	}
	v.Notes, v.Links = nil, nil
	for _, n := range a.Notes {
		at := edit.place(grid.Range{R1: n.Row, C1: n.Col, R2: n.Row, C2: n.Col}, true, false)
		if !at.Empty() {
			n.Row, n.Col = at.R1, at.C1
			v.Notes = append(v.Notes, n)
		}
	}
	for _, l := range a.Links {
		at := edit.place(grid.Range{R1: l.Row, C1: l.Col, R2: l.Row, C2: l.Col}, true, false)
		if !at.Empty() {
			l.Row, l.Col = at.R1, at.C1
			if l.Span.R1 != 0 {
				l.Span = edit.place(l.Span, true, false)
			}
			v.Links = append(v.Links, l)
		}
	}
	return &v
}

// A sort may also put the notes or links in another order in the file.
func sameCarried[T comparable](a, b []T) bool {
	if len(a) != len(b) {
		return false
	}
	if slices.Equal(a, b) {
		return true
	}
	count := map[T]int{}
	for _, x := range a {
		count[x]++
	}
	for _, x := range b {
		if count[x] == 0 {
			return false
		}
		count[x]--
	}
	return true
}
