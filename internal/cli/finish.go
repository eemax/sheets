package cli

import (
	"cmp"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// What the command left to be finished (see xlsx.FindUnfinished), printed
// after everything else: who reads only the end of the output finds it, with
// the command that does it. Nothing left, nothing said.

type toFinish struct {
	What    string `json:"what"`
	Command string `json:"command"`
}

// finishListed is how many are printed. A line on the edge of a list that much
// reads leaves some six; what is not listed is not done.
const finishListed = 12

// added is what the session put in, where it is in the file it left.
func (s *session) added() xlsx.Added {
	out := xlsx.Added{Was: s.wasAt, Named: s.wasNamed}
	for i, op := range s.ops {
		if op.Move || op.Gone || op.Rename != "" || op.N <= 0 || op.R2 > 0 || op.C2 > 0 {
			continue
		}
		// Each line goes where the later changes put it.
		last := xlsx.AddedLines{}
		for n := op.At; n < op.At+op.N; n++ {
			p, name, ok := cellPos{strings.ToLower(op.Sheet), n, n}, op.Sheet, true
			if op.Cols {
				p.row = 1
			} else {
				p.col = 1
			}
			for _, later := range s.ops[i+1:] {
				if later.Move || later.Cols != op.Cols && later.Rename == "" && !later.Gone {
					continue
				}
				if p, name, ok = opMove(later, p, name); !ok {
					break
				}
			}
			if !ok {
				continue
			}
			at := p.row
			if op.Cols {
				at = p.col
			}
			if last.Sheet == name && last.To == at-1 {
				last.To = at
				continue
			}
			if last.Sheet != "" {
				out.Lines = append(out.Lines, last)
			}
			last = xlsx.AddedLines{Sheet: name, Cols: op.Cols, From: at, To: at}
		}
		if last.Sheet != "" {
			out.Lines = append(out.Lines, last)
		}
	}
	out.Lines = joinLines(out.Lines)
	for key, cells := range s.written.Sheets() {
		for row, col := range cells.All() {
			out.Cells = append(out.Cells, xlsx.AddedCell{Sheet: s.written.Name(key), Row: row, Col: col})
		}
	}
	slices.SortFunc(out.Cells, func(a, b xlsx.AddedCell) int {
		return cmp.Or(cmp.Compare(a.Sheet, b.Sheet), cmp.Compare(a.Row, b.Row), cmp.Compare(a.Col, b.Col))
	})
	out.Typed = func(sheet string, row, col int, num float64) (string, bool) {
		if c, ok := s.typed[cellPos{strings.ToLower(sheet), row, col}]; ok && c.Num == num {
			return c.Text, true
		}
		for p, c := range s.typed { // sorted or moved since: which was it?
			if p.sheet == "" && c.Num == num {
				return "", false
			}
		}
		return "", true
	}
	return out
}

// joinLines joins lines put in next to each other, by one step or several.
func joinLines(ls []xlsx.AddedLines) []xlsx.AddedLines {
	slices.SortFunc(ls, func(a, b xlsx.AddedLines) int {
		side := map[bool]int{true: 1}
		return cmp.Or(cmp.Compare(a.Sheet, b.Sheet), cmp.Compare(side[a.Cols], side[b.Cols]), cmp.Compare(a.From, b.From))
	})
	out := ls[:0]
	for _, l := range ls {
		if n := len(out) - 1; n >= 0 && out[n].Sheet == l.Sheet && out[n].Cols == l.Cols && l.From <= out[n].To+1 {
			out[n].To = max(out[n].To, l.To)
			continue
		}
		out = append(out, l)
	}
	return out
}

// wasNamed is a sheet's name before the session.
func (s *session) wasNamed(sheet string) string {
	for i := len(s.ops) - 1; i >= 0; i-- {
		if op := s.ops[i]; op.Rename != "" && strings.EqualFold(op.Rename, sheet) {
			sheet = op.Sheet
		}
	}
	return sheet
}

// wasAt is where a cell of the file the session left stood before it: false
// for one of a line put in since.
func (s *session) wasAt(sheet string, row, col int) (string, int, int, bool) {
	for i := len(s.ops) - 1; i >= 0; i-- {
		op := s.ops[i]
		if op.Move || op.Gone {
			continue
		}
		if op.Rename != "" {
			if strings.EqualFold(op.Rename, sheet) {
				sheet = op.Sheet
			}
			continue
		}
		if !strings.EqualFold(op.Sheet, sheet) || op.R2 > 0 && (row < op.R1 || row > op.R2) || op.C2 > 0 && (col < op.C1 || col > op.C2) {
			continue
		}
		at := &row
		if op.Cols {
			at = &col
		}
		switch {
		case op.N > 0 && *at >= op.At+op.N:
			*at -= op.N
		case op.N > 0 && *at >= op.At:
			return "", 0, 0, false
		case op.N < 0 && *at >= op.At:
			*at -= op.N
		}
	}
	return sheet, row, col, true
}

// finishes tells whether the session is one that can leave something to do.
func (s *session) finishes() bool {
	return !s.uncounted && !s.valuesOnly && s.before != nil && s.after != nil && isXLSX(s.before) && isXLSX(s.after)
}

// finish works out what is left to do, and which lines took a look whole.
func (s *session) finish(r *changeReport, was, now *xlsx.Lines, put xlsx.Added, features []xlsx.Feature) {
	r.features = features
	found, err := xlsx.FindUnfinished(was, now, put, features)
	if err != nil {
		r.NotLookedAt = []string{"what the change left to finish (" + err.Error() + ")"}
		return
	}
	if err := found.ChartsSaid(s.before, s.after, s.went); err != nil {
		found.Unread = append(found.Unread, "what the charts' titles say ("+err.Error()+")")
	}
	r.took, r.ToCheck, r.NotLookedAt = found.Took, found.Check, found.Unread
	seen := map[toFinish]bool{}
	for _, u := range found.Left {
		f := toFinish{u.What, u.Command(s.path)}
		if !seen[f] {
			seen[f] = true
			r.ToFinish = append(r.ToFinish, f)
		}
	}
}

// underHeaders puts new rows that took the header's look, being right below
// it, with what is to finish.
func (s *session) underHeaders(r *changeReport) {
	if r.Formats == nil {
		return
	}
	var out []toFinish
	for i, h := range r.Formats.HeaderRows {
		what := fmt.Sprintf("%s took the look of the header above it (%s), as in Excel, not the data's", h.Range, h.Header)
		// The first data row's line above it is now amid the data.
		if ref, err := grid.ParseRef(rowsSpec(h.Range), func(string) bool { return false }); err == nil && ref.Range != nil {
			sheet, rg := ref.Sheet, ref.Range
			l := xlsx.OpenLines(s.after, []string{sheet})
			if says, ok := xlsx.RulesOnly(r.features, sheet, rg.R1, rg.R2+1); ok && len(says) > 0 {
				what += ", and lacks its " + strings.Join(says, " and ")
				h.Fix += " --rules"
			}
			cells, codes := l.OwnCodes(sheet, rg.R1, rg.R2+1)
			for k, c := range cells {
				c.R2 = rg.R2
				h.Fix += fmt.Sprintf(" && sheets style %s %s %s", shellQuote(s.path), shellQuote(grid.FormatRef(sheet, c)), shellQuote("format="+codes[k]))
			}
			if l.OutlinedAbove(sheet, rg.R2+1) {
				rows := func(a, b int) string { return shellQuote(fmt.Sprintf("%s!%d:%d", grid.QuoteSheet(sheet), a, b)) }
				h.Fix += fmt.Sprintf(" && sheets copy %s %s %s --borders", shellQuote(s.path), rows(rg.R2+2, rg.R2+2), rows(rg.R1+1, rg.R2+1))
			}
			r.Formats.HeaderRows[i].Fix = h.Fix
			l.Close()
		}
		out = append(out, toFinish{what, h.Fix})
	}
	r.ToFinish = append(out, r.ToFinish...)
}

func (a *app) printFinish(r *changeReport) bool {
	if r == nil {
		return false
	}
	for _, n := range r.NotLookedAt {
		a.printf("not looked at: %s\n", n)
	}
	for i, c := range r.ToCheck {
		if i == changeListed && len(r.ToCheck) > changeListed+1 {
			a.printf("to check: %d more: --json lists them all\n", len(r.ToCheck)-i)
			break
		}
		a.printf("to check: %s\n", c)
	}
	if n := len(r.ToFinish) - finishListed; n > 0 {
		a.printf("to finish: %s more than the %d below: --json lists them all\n", plural(n, "thing"), finishListed)
	}
	for _, f := range r.ToFinish[:min(len(r.ToFinish), finishListed)] {
		a.printf("to finish: %s: %s\n", f.What, f.Command)
	}
	return len(r.NotLookedAt)+len(r.ToCheck)+len(r.ToFinish) > 0
}

// partialSort checks the same record that leads cells through the sort.
// Count adjacent columns with data in the sorted rows, stopping at a gap
// (a separate table). The record names the range at the time of the sort.
func partialSort(w xlsx.Went) string {
	if !w.Sorted || w.TableSort || len(w.Held) == 0 {
		return ""
	}
	r := w.Src
	first, last := r.C1, r.C2
	for i := len(w.Held) - 1; i >= 0; i-- {
		if w.Held[i][0] == first-1 {
			first--
		}
	}
	for _, run := range w.Held {
		if run[0] == last+1 {
			last++
		}
	}
	var cols []string
	if first < r.C1 {
		cols = append(cols, grid.LineText(true, first, r.C1-1))
	}
	if last > r.C2 {
		cols = append(cols, grid.LineText(true, r.C2+1, last))
	}
	if len(cols) == 0 {
		return ""
	}
	return fmt.Sprintf("sorting %s left %s in place. If they belong to the same rows, undo and sort %s together", grid.FormatRef(w.Sheet, r), strings.Join(cols, " and "), grid.LineText(true, first, last))
}
