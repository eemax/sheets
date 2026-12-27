package cli

import (
	"cmp"
	"fmt"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// outOfSight is cells a command changed, or copied, where nobody sees them, by what
// hides them. Excel's own commands pass over the rows a filter hides; sheets does as
// it is told, cell by cell, and says so. Every command's are found here, from what its
// session changed and the file it left, and said in the same words.
type outOfSight struct {
	Sheet string `json:"sheet"`
	Cells int    `json:"cells"`
	// Did is what was done to them: changed, deleted, or copied from there.
	Did   string   `json:"did"`
	First []string `json:"first"` // the first of the cells
	Rows  []string `json:"rows,omitempty"`
	Cols  []string `json:"cols,omitempty"`
	By    string   `json:"hidden_by"`      // the filter on A1:F20, the fold of 5:9, hand, or that the sheet is hidden
	Show  string   `json:"show,omitempty"` // no command can show deleted cells
}

// A sightLines is lines of a sheet that one thing hides.
type sightLines struct {
	run grid.Run
	why int // in sheetSight.whys
}

type sheetSight struct {
	*grid.Sheet
	rows, cols []sightLines // apart, in order
	whys       []outOfSight // as far as they are known before the cells are
}

func lineAt(ls []sightLines, n int) int {
	i, ok := slices.BinarySearchFunc(ls, n, func(l sightLines, n int) int {
		switch {
		case l.run.To < n:
			return -1
		case l.run.From > n:
			return 1
		}
		return 0
	})
	if !ok {
		return -1
	}
	return ls[i].why
}

// sightOf works out what hides the lines of a sheet.
func (s *session) sightOf(wb *grid.Workbook, sh *grid.Sheet) *sheetSight {
	out := &sheetSight{Sheet: sh}
	sheetWord, file := shellQuote(sh.Name), shellQuote(s.path)
	why := func(by, show string) int {
		out.whys = append(out.whys, outOfSight{Sheet: sh.Name, By: by, Show: show})
		return len(out.whys) - 1
	}
	if sh.Hidden {
		w := why("the sheet being hidden", fmt.Sprintf("sheets sheet show %s %s", file, sheetWord))
		out.rows = []sightLines{{grid.Run{From: 1, To: grid.MaxRows}, w}}
		return out
	}
	hiding := filter.Hiding{ByHand: sh.HiddenRows}
	if wb != nil {
		hiding = filter.HidingOf(wb, sh)
	}
	for _, by := range hiding.By {
		if len(by.Hidden) == 0 {
			continue
		}
		w := why("the filter on "+by.Name(), fmt.Sprintf("sheets filter %s %s --clear", file, by.Target()))
		for _, r := range by.Hidden {
			out.rows = append(out.rows, sightLines{r, w})
		}
	}
	folded := sh.Folded()
	byHand := func(hidden []grid.Run, cols bool) (ls []sightLines) {
		groups, hand := map[string]int{}, -1
		for _, h := range hidden {
			for n := h.From; n <= h.To; n++ {
				row, col := n, 0
				if cols {
					row, col = 0, n
				}
				w := hand
				if g, ok := folded.Away(row, col); ok {
					ref := grid.QuoteSheet(sh.Name) + "!" + g.Lines()
					if w, ok = groups[ref]; !ok {
						w = why("the fold of "+g.Lines(), fmt.Sprintf("sheets %s unfold %s %s", map[bool]string{true: "cols", false: "rows"}[cols], file, shellQuote(ref)))
						groups[ref] = w
					}
				} else if hand < 0 {
					w = why("hand", "")
					hand = w
				}
				if k := len(ls) - 1; k >= 0 && ls[k].why == w && ls[k].run.To == n-1 {
					ls[k].run.To = n
				} else {
					ls = append(ls, sightLines{grid.Run{From: n, To: n}, w})
				}
			}
		}
		return ls
	}
	out.rows = append(out.rows, byHand(hiding.ByHand, false)...)
	slices.SortFunc(out.rows, func(a, b sightLines) int { return cmp.Compare(a.run.From, b.run.From) })
	out.cols = byHand(sh.HiddenCols, true)
	return out
}

// sightCells are cells side by side that one thing hides.
type sightCells struct {
	sheet       string
	copied      bool
	why         int
	row, c1, c2 int
}

func (sh *sheetSight) hiddenBy(row, col int) int {
	if why := lineAt(sh.rows, row); why >= 0 {
		return why
	}
	return lineAt(sh.cols, col)
}

// When the sheet itself went, every original cell went with it or
// with a line taken away earlier. No need to replay all those edits
// for every cell, unless some cells could have moved off the sheet.
func deletionOn(sheet string, ops []xlsx.LineOp) (affected, whole bool) {
	for _, op := range ops {
		if op.Move {
			return true, false
		}
		if strings.EqualFold(sheet, op.Sheet) {
			switch {
			case op.Gone:
				return true, true
			case op.Rename != "":
				sheet = op.Rename
			case op.N < 0:
				affected = true
			}
		}
	}
	return affected, false
}

// deletedOutOfSight looks at the cells as they stood before this part of
// a batch or script. Looking at the file left would count their neighbours
// instead, and miss a filter that disappeared with its header.
func (s *session) deletedOutOfSight(before *xlsx.BeforeDeletion, ops []xlsx.LineOp) []outOfSight {
	wb := before.Workbook
	if len(before.Earlier) > 0 {
		ops = slices.Concat(before.Earlier, ops)
	}
	// For a block, or many taken from the bottom up, the lines are still
	// numbered as they were. Visit just those cells, once.
	direct := true
	for i, op := range ops {
		if op.N >= 0 || i > 0 && (op.Sheet != ops[i-1].Sheet || op.Cols != ops[i-1].Cols || op.At-op.N > ops[i-1].At) {
			direct = false
			break
		}
	}
	check := ops
	if direct {
		check = ops[:1] // all deletions on the same sheet
	}
	order := map[string]int{}
	sights := map[string]*sheetSight{}
	var cells []sightCells
	for i, sheet := range wb.Sheets {
		if !sheet.Hidden && len(sheet.HiddenRows)+len(sheet.HiddenCols) == 0 {
			continue
		}
		affected, whole := deletionOn(sheet.Name, check)
		if !affected {
			continue
		}
		k := strings.ToLower(sheet.Name)
		sh := s.sightOf(wb, sheet)
		order[k], sights[k] = i, sh
		add := func(row, col int, _ *grid.Cell) {
			why := sh.hiddenBy(row, col)
			if why < 0 {
				return
			}
			if !direct && !whole {
				// An earlier edit may have put it in the way of a later
				// deletion. Report its original address, not the new one.
				p, name, ok := cellPos{k, row, col}, sheet.Name, true
				for _, op := range ops {
					if p, name, ok = opMove(op, p, name); !ok {
						if !op.Gone && op.N >= 0 {
							return // written over
						}
						break
					}
				}
				if ok {
					return
				}
			}
			// A whole hidden sheet can hold millions of cells. Keep
			// adjacent ones together, as for a range given a look.
			if n := len(cells); n > 0 {
				last := &cells[n-1]
				if last.sheet == k && last.why == why && last.row == row && last.c2+1 == col {
					last.c2 = col
					return
				}
			}
			cells = append(cells, sightCells{k, false, why, row, col, col})
		}
		if !direct {
			sheet.Each(sheet.Used(), add)
			continue
		}
		for _, op := range ops {
			rg := grid.Range{R1: op.At, R2: op.At - op.N - 1, C1: max(1, op.C1), C2: cmp.Or(op.C2, grid.MaxCols)}
			if op.Cols {
				rg = grid.Range{R1: max(1, op.R1), R2: cmp.Or(op.R2, grid.MaxRows), C1: op.At, C2: op.At - op.N - 1}
			}
			sheet.Each(rg, add)
		}
	}
	return s.groupSight(order, sights, cells, true)
}

// outOfSight finds what the command changed where nobody can see it. after is the
// file it left, where that was read anyway.
func (s *session) outOfSight(order map[string]int, after *grid.Workbook) []outOfSight {
	if !s.hides || s.after == nil || !isXLSX(s.after) || s.written.Len()+len(s.given) == 0 {
		return nil
	}
	on := map[string]bool{}
	for sheet := range s.written.Sheets() {
		on[sheet] = true
	}
	for _, g := range s.given {
		on[strings.ToLower(g.Sheet)] = true
	}
	want := func(name string) bool { return on[strings.ToLower(name)] }
	sights := map[string]*sheetSight{}
	filtered := map[string]bool{} // by which filter is not known yet
	if after != nil {
		for _, sh := range after.Sheets {
			if want(sh.Name) {
				sights[strings.ToLower(sh.Name)] = s.sightOf(after, sh)
			}
		}
	} else {
		lines, err := xlsx.ReadLines(s.after, want)
		if err != nil {
			return nil
		}
		for name, l := range lines {
			sights[name] = s.sightOf(nil, l.Sheet)
			if l.Filtered && len(l.HiddenRows) > 0 {
				filtered[name] = true
			}
		}
	}
	// The cells of the sheets asked for that are in lines hidden.
	find := func(only func(sheet string) bool) (out []sightCells) {
		for sheet, cells := range s.written.Sheets() {
			sh := sights[sheet]
			if sh == nil || !only(sheet) {
				continue
			}
			for row, col := range cells.All() {
				if w := sh.hiddenBy(row, col); w >= 0 {
					out = append(out, sightCells{sheet, false, w, row, col, col})
				}
			}
		}
		for _, g := range s.given {
			name := strings.ToLower(g.Sheet)
			sh := sights[name]
			if sh == nil || !only(name) {
				continue
			}
			for _, l := range sh.rows {
				for row := max(l.run.From, g.Range.R1); row <= min(l.run.To, g.Range.R2); row++ {
					out = append(out, sightCells{name, g.Copied, l.why, row, g.Range.C1, g.Range.C2})
				}
			}
			for _, l := range sh.cols {
				from, to := max(l.run.From, g.Range.C1), min(l.run.To, g.Range.C2)
				for row := g.Range.R1; from <= to && row <= g.Range.R2; row++ {
					if lineAt(sh.rows, row) < 0 {
						out = append(out, sightCells{name, g.Copied, l.why, row, from, to})
					}
				}
			}
		}
		return out
	}
	cells := find(func(string) bool { return true })
	if len(cells) == 0 {
		return nil
	}
	if len(filtered) > 0 { // now it matters
		if slices.ContainsFunc(cells, func(c sightCells) bool { return filtered[c.sheet] }) {
			if wb, err := xlsx.ReadSheets(s.after, func(sheet string) bool { return filtered[sheet] }); err == nil {
				for name := range filtered {
					sights[name] = s.sightOf(wb, wb.Sheet(name))
				}
				cells = find(func(string) bool { return true })
			}
		}
	}
	return s.groupSight(order, sights, cells, false)
}

func (s *session) groupSight(order map[string]int, sights map[string]*sheetSight, cells []sightCells, deleted bool) []outOfSight {
	slices.SortFunc(cells, func(a, b sightCells) int {
		copied := func(c sightCells) int { return map[bool]int{true: 1}[c.copied] }
		return cmp.Or(cmp.Compare(copied(a), copied(b)), cmp.Compare(order[a.sheet], order[b.sheet]), strings.Compare(a.sheet, b.sheet), cmp.Compare(a.why, b.why),
			cmp.Compare(a.row, b.row), cmp.Compare(a.c1, b.c1), cmp.Compare(a.c2, b.c2))
	})
	var out []outOfSight
	for i := 0; i < len(cells); {
		c := cells[i]
		sh := sights[c.sheet]
		o := sh.whys[c.why]
		o.Did = map[bool]string{true: "copied", false: "changed"}[c.copied]
		var rows, cols []grid.Run
		byRow := lineAt(sh.rows, c.row) == c.why
		row, to := 0, 0 // how far the cells of a row are counted
		for ; i < len(cells) && cells[i].sheet == c.sheet && cells[i].copied == c.copied && cells[i].why == c.why; i++ {
			x := cells[i]
			if x.row != row {
				row, to = x.row, 0
				if byRow {
					rows = grid.AddRun(rows, row, row)
				}
			}
			from := max(x.c1, to+1)
			for col := from; col <= x.c2 && len(o.First) < changeListed; col++ {
				o.First = append(o.First, grid.CellName(row, col))
			}
			if from <= x.c2 {
				o.Cells += x.c2 - from + 1
				to = x.c2
			}
			if !byRow {
				cols = append(cols, grid.Run{From: x.c1, To: x.c2})
			}
		}
		if !sh.Hidden {
			o.Rows, o.Cols = runNames(rows, strconv.Itoa), runNames(joined(cols), grid.ColName)
		}
		if deleted {
			o.Did, o.Show = "deleted", ""
		} else if o.Show == "" {
			lines := append(slices.Clone(o.Rows), o.Cols...)
			o.Show = fmt.Sprintf("sheets view %s %s", shellQuote(s.path), shellQuote(o.Sheet))
			for _, l := range lines[:min(len(lines), changeListed)] {
				o.Show += " --show " + l
			}
		}
		out = append(out, o)
	}
	return out
}

// joined puts runs in order, those that touch as one.
func joined(runs []grid.Run) (out []grid.Run) {
	slices.SortFunc(runs, func(a, b grid.Run) int { return cmp.Or(cmp.Compare(a.From, b.From), cmp.Compare(a.To, b.To)) })
	for _, r := range runs {
		if k := len(out) - 1; k >= 0 && r.From <= out[k].To+1 {
			out[k].To = max(out[k].To, r.To)
		} else {
			out = append(out, r)
		}
	}
	return out
}

func (a *app) printOutOfSight(os []outOfSight) {
	for i, o := range os {
		if i == changeListed {
			a.printf("out of sight: %s more like these\n", plural(len(os)-i, "line"))
			return
		}
		at := " on " + o.Sheet
		switch {
		case len(o.Rows) > 0:
			at += ", " + map[bool]string{true: "row ", false: "rows "}[len(o.Rows) == 1 && !strings.Contains(o.Rows[0], ":")] + listRuns(o.Rows)
		case len(o.Cols) > 0:
			at += ", " + map[bool]string{true: "column ", false: "columns "}[len(o.Cols) == 1 && !strings.Contains(o.Cols[0], ":")] + listRuns(o.Cols)
		}
		by := "hidden by " + o.By
		if strings.HasPrefix(o.By, "the fold of ") {
			by = "folded away in " + strings.TrimPrefix(o.By, "the fold of ")
		} else if len(o.Rows)+len(o.Cols) == 0 {
			by = "a hidden sheet"
		}
		if o.Show != "" {
			by += " (" + o.Show + ")"
		}
		a.printf("out of sight: %s %s (%s%s)%s, %s\n", plural(o.Cells, "cell"), o.Did, strings.Join(o.First, ", "), more(o.Cells, len(o.First)), at, by)
	}
}
