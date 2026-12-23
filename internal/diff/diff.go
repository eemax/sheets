// Package diff compares two versions of a workbook: sheets added, removed
// and renamed, rows and columns inserted and deleted, and the cells that
// changed (formulas, values, number formats). Rows and columns are aligned
// first, so an inserted row does not make every row below it look changed.
package diff

import (
	"fmt"
	"hash/fnv"
	"maps"
	"math"
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Result is the difference between two workbooks.
type Result struct {
	Sheets []Sheet      `json:"sheets"`
	Names  []NameChange `json:"names,omitempty"`
	Order  *OrderChange `json:"order,omitempty"`
	Same   bool         `json:"same"`
}

// Sheet is what changed on one sheet.
type Sheet struct {
	Name        string         `json:"name"`   // as in the new workbook; the old name when removed
	Status      string         `json:"status"` // added, removed, changed
	RenamedFrom string         `json:"renamed_from,omitempty"`
	Hidden      string         `json:"hidden,omitempty"`  // "hidden" or "shown" when that changed
	Outline     []string       `json:"outline,omitempty"` // rows and columns grouped, ungrouped, folded, unfolded
	Tables      []string       `json:"tables,omitempty"`  // Excel tables made, undone, renamed, resized, restyled
	Filters     []string       `json:"filters,omitempty"` // filters set, changed and cleared
	Merges      []string       `json:"merges,omitempty"`  // cells merged and unmerged
	Used        string         `json:"used,omitempty"`    // used range of an added or removed sheet
	RowsAdded   []Lines        `json:"rows_added,omitempty"`
	RowsRemoved []Lines        `json:"rows_removed,omitempty"`
	ColsAdded   []Lines        `json:"cols_added,omitempty"`
	ColsRemoved []Lines        `json:"cols_removed,omitempty"`
	RowsMoved   []Moved        `json:"rows_moved,omitempty"` // with Options.Moves
	Cells       []Change       `json:"cells,omitempty"`
	Formats     []FormatChange `json:"formats,omitempty"`
	MoreCells   int            `json:"more_cells,omitempty"`
}

// Lines is a run of added or removed rows or columns, with what they held.
type Lines struct {
	From    int    `json:"from"` // row number, or column index
	To      int    `json:"to"`
	Content string `json:"content,omitempty"` // first line's values, for rows
}

// Change is one cell that changed.
type Change struct {
	Cell    string `json:"cell"`               // in the new workbook
	OldCell string `json:"old_cell,omitempty"` // when the cell moved
	Old     string `json:"old"`                // "" when empty; formulas start with =, text is quoted
	New     string `json:"new"`
	Note    string `json:"note,omitempty"` // "result of =..." when only a formula's value changed
}

// FormatChange is a run of cells in one column whose number format changed.
type FormatChange struct {
	Range string `json:"range"`
	Old   string `json:"old"`
	New   string `json:"new"`
}

// NameChange is a defined name added, removed or redefined.
type NameChange struct {
	Name string `json:"name"`
	Old  string `json:"old,omitempty"`
	New  string `json:"new,omitempty"`
}

// OrderChange records a new sheet order.
type OrderChange struct {
	Old []string `json:"old"`
	New []string `json:"new"`
}

// Options limit the result.
type Options struct {
	MaxCells int // cell changes listed per sheet; 0 means all
	// Moves pairs rows that moved, as a sort moves them, with where they
	// were (RowsMoved), instead of reporting them removed and added, or
	// changed. sheets diff leaves it off; check --against turns it on.
	Moves bool
	// LostRefs pairs a formula that Excel rewrote with #REF! (it read what
	// was deleted) with its old self, so a column or row of them is the
	// same column or row, not one removed and another added. sheets diff
	// leaves it off; check --against turns it on.
	LostRefs bool
	// ColumnShifts pairs formulas by what they do, not which columns they
	// read, so a column inserted between the columns a formula reads
	// (=B2*C2 becomes =B2*D2) leaves it paired with its old self, not one
	// column removed and another added. sheets diff leaves it off; check
	// --against turns it on.
	ColumnShifts bool
	// Dates pairs dates by the date they are, whatever date system each
	// workbook uses (a Mac workbook counts from 1904, the rest from 1900):
	// rows holding the same dates are the same rows. sheets diff leaves it
	// off; check --against turns it on.
	Dates bool
	// Spills aligns rows without the values of array formulas' results (a
	// FILTER, SORT or SEQUENCE spilling, an array entered with
	// Ctrl+Shift+Enter): the cells of a result but its formula's are blank,
	// and the rows holding nothing else pair in order between the rows that
	// pair by what they hold. So a result that lost a row or was sorted again
	// (an input changed) moves no row, adds none and removes none, and rows
	// inserted through a result are the rows inserted. sheets diff leaves it
	// off; check --against turns it on.
	Spills bool
	// Ranges pairs formulas by what they do, not how far their ranges reach,
	// so a total whose range a row deleted or inserted shrank or grew
	// (=SUM(B2:B7) becomes =SUM(B2:B6), the formula a row up) keys its row
	// as before: a row whose cells held, and whose ranges Excel rewrote, is
	// the same row, not one removed and another added. sheets diff leaves it
	// off; check --against turns it on.
	Ranges bool
	// Rewrite gives an old formula (on the old version's sheet named) as
	// Excel would have rewritten it for what changed on other sheets (rows
	// added there, a sheet renamed), so rows whose formulas read another
	// sheet's shifted rows pair with their old selves. sheets diff leaves it
	// unset; check --against sets it.
	Rewrite func(sheet, formula string) string
}

// Moved is a run of rows that moved together: old rows From to
// From+Rows-1 are now rows To to To+Rows-1.
type Moved struct {
	From int `json:"from"`
	To   int `json:"to"`
	Rows int `json:"rows"`
}

// Alignment pairs two versions of a workbook: their sheets, and within
// each sheet in both, its rows and columns.
type Alignment struct {
	// Sheets in the new workbook's order, then those only the old one
	// has.
	Sheets []SheetPair
}

// SheetPair is a sheet in both versions, or in one (the other nil).
type SheetPair struct {
	Old, New *grid.Sheet
	// Rows and Cols pair line numbers of the old sheet with the new one's
	// (1-based); 0 on one side is a line only the other side has (added,
	// or removed). Rows paired out of the others' order come last: those
	// that moved, and those rows added or removed put where they are while
	// others moved.
	Rows, Cols []Pair
	// Moved are the rows that moved (with Options.Moves), as runs.
	Moved []Moved
	// Blocks are columns whose rows moved on their own (with Options.Moves):
	// a sort of a range with other cells beside it, which stay. In their
	// columns rows pair as each block has them; elsewhere as Rows.
	Blocks []Block
}

// Block is columns whose rows moved on their own, apart from the rest of
// the sheet's.
type Block struct {
	// Cols pair the block's columns of the old sheet with the new one's.
	Cols []Pair
	// Rows pair its rows, as SheetPair.Rows does the sheet's; Moved are the
	// rows that moved, as runs.
	Rows  []Pair
	Moved []Moved
}

// Pair is a line in the old version and the new one.
type Pair struct{ Old, New int }

// Align pairs the sheets of two versions of a workbook, then the rows
// and columns of each sheet both have, as Workbooks compares them.
func Align(a, b *grid.Workbook, opts Options) Alignment {
	matchA, _ := matchSheets(a, b)
	oldOf := map[*grid.Sheet]*grid.Sheet{}
	for sa, sb := range matchA {
		oldOf[sb] = sa
	}
	var al Alignment
	for _, sb := range b.Sheets {
		sa := oldOf[sb]
		if sa == nil {
			al.Sheets = append(al.Sheets, SheetPair{New: sb})
			continue
		}
		al.Sheets = append(al.Sheets, AlignSheet(a, sa, b, sb, opts))
	}
	for _, sa := range a.Sheets {
		if matchA[sa] == nil {
			al.Sheets = append(al.Sheets, SheetPair{Old: sa})
		}
	}
	return al
}

// AlignSheet pairs the rows and columns of a sheet in two versions of a
// workbook (sa of a, sb of b), as Align does.
func AlignSheet(a *grid.Workbook, sa *grid.Sheet, b *grid.Workbook, sb *grid.Sheet, opts Options) SheetPair {
	A, B := prepare(side{wb: a, s: sa}, side{wb: b, s: sb}, opts)
	sl := alignSheet(A, B, opts)
	if opts.Moves {
		sl = alignBlocks(A, B, opts, sl)
	}
	p := SheetPair{Old: sa, New: sb}
	for _, st := range sl.cols {
		p.Cols = append(p.Cols, Pair{st.a + 1, st.b + 1})
	}
	p.Rows = pairsOf(sl.rows, sl.placed, sl.moved)
	p.Moved = movedRuns(sl.moved)
	for _, bl := range sl.blocks {
		k := Block{Rows: pairsOf(bl.rows, bl.placed, bl.moved), Moved: movedRuns(bl.moved)}
		for _, c := range bl.cols {
			k.Cols = append(k.Cols, Pair{c[0], c[1]})
		}
		p.Blocks = append(p.Blocks, k)
	}
	return p
}

// pairsOf gives an alignment's rows as pairs, 1-based: the steps in order,
// then the rows paired out of it.
func pairsOf(rows []step, placed, moved [][2]int) []Pair {
	out := make([]Pair, 0, len(rows)+len(placed)+len(moved))
	for _, st := range rows {
		out = append(out, Pair{st.a + 1, st.b + 1})
	}
	for _, m := range append(append([][2]int{}, placed...), moved...) {
		out = append(out, Pair{m[0] + 1, m[1] + 1})
	}
	return out
}

// MovedRows finds, among the rows paired in both versions (a Pair with both
// numbers), those whose rank among the paired rows changed: the rows a sort
// moved, whatever rows added or removed did to their numbers. skip names the
// pairs that never move (blank rows). The runs come in the new numbering's
// order.
func MovedRows(rows []Pair, skip func(Pair) bool) []Moved {
	var ps []Pair
	for _, p := range rows {
		if p.Old > 0 && p.New > 0 {
			ps = append(ps, p)
		}
	}
	sort.Slice(ps, func(i, j int) bool { return ps[i].Old < ps[j].Old })
	byNew := make([]int, len(ps))
	for k := range byNew {
		byNew[k] = k
	}
	sort.Slice(byNew, func(x, y int) bool { return ps[byNew[x]].New < ps[byNew[y]].New })
	rankNew := make([]int, len(ps))
	for r, k := range byNew {
		rankNew[k] = r
	}
	var moved [][2]int
	for k, p := range ps {
		if k != rankNew[k] && (skip == nil || !skip(p)) {
			moved = append(moved, [2]int{p.Old - 1, p.New - 1})
		}
	}
	return movedRuns(moved)
}

// movedRuns joins moved rows into runs that moved together. A row keeps its
// number and moves all the same when rows added or removed shifted the
// others (the number says nothing: rank does, see findMoves).
func movedRuns(moved [][2]int) []Moved {
	ps := append([][2]int{}, moved...)
	sort.Slice(ps, func(i, j int) bool { return ps[i][1] < ps[j][1] })
	var out []Moved
	for _, p := range ps {
		if k := len(out) - 1; k >= 0 && out[k].From+out[k].Rows == p[0]+1 && out[k].To+out[k].Rows == p[1]+1 {
			out[k].Rows++
			continue
		}
		out = append(out, Moved{From: p[0] + 1, To: p[1] + 1, Rows: 1})
	}
	return out
}

// Workbooks compares two versions of a workbook.
func Workbooks(a, b *grid.Workbook, opts Options) Result {
	res := Result{}
	matchA, oneSheet := matchSheets(a, b)
	for _, sb := range b.Sheets {
		var sa *grid.Sheet
		for k, v := range matchA {
			if v == sb {
				sa = k
			}
		}
		if sa == nil {
			res.Sheets = append(res.Sheets, Sheet{Name: sb.Name, Status: "added", Used: usedString(sb)})
			continue
		}
		d := sheet(a, sa, b, sb, opts)
		if sa.Name != sb.Name && !oneSheet {
			d.RenamedFrom = sa.Name
		}
		if sa.Hidden != sb.Hidden {
			d.Hidden = map[bool]string{true: "hidden", false: "shown"}[sb.Hidden]
		}
		if d.RenamedFrom != "" || d.Hidden != "" || !d.empty() {
			d.Status = "changed"
			res.Sheets = append(res.Sheets, d)
		}
	}
	for _, sa := range a.Sheets {
		if matchA[sa] == nil {
			res.Sheets = append(res.Sheets, Sheet{Name: sa.Name, Status: "removed", Used: usedString(sa)})
		}
	}

	res.Names = names(a, b)
	oa, ob := commonOrder(a, b, matchA)
	if strings.Join(oa, "\x00") != strings.Join(ob, "\x00") {
		res.Order = &OrderChange{Old: a.SheetNames(), New: b.SheetNames()}
	}
	res.Same = len(res.Sheets) == 0 && len(res.Names) == 0 && res.Order == nil
	if res.Sheets == nil {
		res.Sheets = []Sheet{}
	}
	return res
}

// matchSheets pairs each old sheet with its new self, where it has one:
// by name, or renamed (most of its rows reappear in a new sheet). oneSheet
// tells that the two are CSV files' single sheets, the same sheet whatever
// their names.
func matchSheets(a, b *grid.Workbook) (matchA map[*grid.Sheet]*grid.Sheet, oneSheet bool) {
	matchA = map[*grid.Sheet]*grid.Sheet{}
	usedB := map[*grid.Sheet]bool{}
	for _, sa := range a.Sheets {
		if sb := b.Sheet(sa.Name); sb != nil && strings.EqualFold(sb.Name, sa.Name) {
			matchA[sa] = sb
			usedB[sb] = true
		}
	}
	// A CSV file's one sheet is named after the file: two files' sheets
	// are the same sheet whatever their names.
	oneSheet = len(a.Sheets) == 1 && len(b.Sheets) == 1 && (a.Format == "csv" || b.Format == "csv")
	if oneSheet && len(matchA) == 0 {
		matchA[a.Sheets[0]] = b.Sheets[0]
		usedB[b.Sheets[0]] = true
	}
	// Renamed sheets: an unmatched old sheet whose rows mostly reappear in
	// an unmatched new one.
	likely := func(_, _ *grid.Sheet) bool { return true }
	pair := func(asA, asB func(string) string) (any bool) {
		for _, sa := range a.Sheets {
			if matchA[sa] != nil {
				continue
			}
			best, score, samePlace := (*grid.Sheet)(nil), 0.0, false
			for _, sb := range b.Sheets {
				if usedB[sb] || !likely(sa, sb) {
					continue
				}
				if sc := rowOverlap(side{wb: a, s: sa, rewrite: asA}, side{wb: b, s: sb, rewrite: asB}); sc > score {
					best, score = sb, sc
					samePlace = indexOf(a, sa) == indexOf(b, sb)
				}
			}
			// Most rows in common; half will do for a sheet in the same place.
			if best != nil && (score >= 0.8 || samePlace && score >= 0.5) {
				matchA[sa] = best
				usedB[best] = true
				any = true
			}
		}
		return any
	}
	left := func() (old, now []string) {
		for _, s := range a.Sheets {
			if matchA[s] == nil {
				old = append(old, s.Name)
			}
		}
		for _, s := range b.Sheets {
			if !usedB[s] {
				now = append(now, s.Name)
			}
		}
		return old, now
	}
	if old, now := left(); len(old) == 0 || len(now) == 0 {
		return matchA, oneSheet
	}
	pair(nil, nil)
	// A sheet renamed renames itself in the formulas that read it: those of
	// another sheet renamed are the same once the sheets known by now have
	// their new names in them, and then once every sheet still unpaired is
	// just one of those (two renamed that read each other).
	for known := true; known; {
		old, now := left()
		if len(old) == 0 || len(now) == 0 {
			return matchA, oneSheet
		}
		known = pair(func(f string) string {
			for sa, sb := range matchA {
				if !strings.EqualFold(sa.Name, sb.Name) {
					f = formula.RenameSheet(f, sa.Name, sb.Name)
				}
			}
			return f
		}, nil)
	}
	old, now := left()
	any := func(names []string) func(string) string {
		return func(f string) string {
			for _, n := range names {
				f = formula.RenameSheet(f, n, "\u00a7")
			}
			return f
		}
	}
	known := func(f string) string {
		for sa, sb := range matchA {
			if !strings.EqualFold(sa.Name, sb.Name) {
				f = formula.RenameSheet(f, sa.Name, sb.Name)
			}
		}
		return any(old)(f)
	}
	pair(known, any(now))
	// Rows or columns that came or went on a sheet paired by now moved what
	// these read of it: then they pair whatever rows (or columns) they read,
	// when they say the same. A sheet put in another's place has its own text.
	rows, cols := false, false
	for sa, sb := range matchA {
		ua, ub := sa.Used(), sb.Used()
		rows, cols = rows || ua.R2 != ub.R2, cols || ua.C2 != ub.C2
	}
	if !rows && !cols {
		return matchA, oneSheet
	}
	bare := func(f string) string {
		return nameOrCell.ReplaceAllStringFunc(f, func(ref string) string {
			g := cellAddress.FindStringSubmatch(ref)
			if g == nil {
				return ref
			}
			if cols {
				g[1] = "\u00a7"
			}
			if rows {
				g[2] = "\u00a7"
			}
			return g[1] + g[2]
		})
	}
	likely = sameText
	pair(func(f string) string { return bare(known(f)) }, func(f string) string { return bare(any(now)(f)) })
	return matchA, oneSheet
}

// nameOrCell is a word of a formula, which may be a cell's address: the A1 in
// ÅA1 is not one.
var (
	nameOrCell  = regexp.MustCompile(`[$` + formula.NameChars + `]+`)
	cellAddress = regexp.MustCompile(`^(\$?[A-Z]{1,3})(\$?[0-9]+)$`)
)

// sameText tells whether two sheets have the same text typed into them, and
// some of it.
func sameText(a, b *grid.Sheet) bool {
	texts := func(s *grid.Sheet) map[string]bool {
		out := map[string]bool{}
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			if c.Formula == "" && c.Kind == grid.Text {
				out[c.Text] = true
			}
		})
		return out
	}
	ta, tb := texts(a), texts(b)
	return len(ta) > 0 && maps.Equal(ta, tb)
}

func indexOf(wb *grid.Workbook, s *grid.Sheet) int {
	for i, x := range wb.Sheets {
		if x == s {
			return i
		}
	}
	return -1
}

func (d Sheet) empty() bool {
	return len(d.RowsAdded)+len(d.RowsRemoved)+len(d.RowsMoved)+len(d.ColsAdded)+len(d.ColsRemoved)+len(d.Cells)+len(d.Formats)+len(d.Outline)+len(d.Tables)+len(d.Merges)+len(d.Filters)+d.MoreCells == 0
}

func usedString(s *grid.Sheet) string {
	if u := s.Used(); !u.Empty() {
		return u.String()
	}
	return ""
}

// commonOrder lists matched sheets in each workbook's order, by new name.
func commonOrder(a, b *grid.Workbook, match map[*grid.Sheet]*grid.Sheet) ([]string, []string) {
	var oa, ob []string
	in := map[*grid.Sheet]bool{}
	for _, sa := range a.Sheets {
		if sb := match[sa]; sb != nil {
			oa = append(oa, sb.Name)
			in[sb] = true
		}
	}
	for _, sb := range b.Sheets {
		if in[sb] {
			ob = append(ob, sb.Name)
		}
	}
	return oa, ob
}

func names(a, b *grid.Workbook) []NameChange {
	key := func(n grid.DefinedName) string { return strings.ToLower(n.Scope + "!" + n.Name) }
	old := map[string]grid.DefinedName{}
	for _, n := range a.Names {
		old[key(n)] = n
	}
	var out []NameChange
	seen := map[string]bool{}
	for _, n := range b.Names {
		k := key(n)
		seen[k] = true
		if o, ok := old[k]; !ok {
			out = append(out, NameChange{Name: n.Name, New: formula.Shown(n.Ref)})
		} else if o.Ref != n.Ref {
			out = append(out, NameChange{Name: n.Name, Old: formula.Shown(o.Ref), New: formula.Shown(n.Ref)})
		}
	}
	for _, n := range a.Names {
		if !seen[key(n)] {
			out = append(out, NameChange{Name: n.Name, Old: formula.Shown(n.Ref)})
		}
	}
	return out
}

// side is one version of a sheet being compared.
type side struct {
	wb *grid.Workbook
	s  *grid.Sheet
	// epoch counts the dates of a 1904 workbook as the 1900 system does,
	// for alignment; loose describes formulas without their columns, ranges
	// without the rows they span.
	epoch, loose, ranges bool
	// rewrite gives a formula as Excel would have rewritten it (the old
	// side's, with Options.Rewrite), worked out once per cell in rewritten.
	rewrite   func(string) string
	rewritten map[[2]int]string
	// results are the array formulas' results over several cells, by each
	// row they span (with Options.Spills): their cells but the formula's
	// key as blank.
	results map[int][]grid.Range
}

// resultsOf finds a sheet's array formulas' results over several cells, by
// each row they span.
func resultsOf(s *grid.Sheet) map[int][]grid.Range {
	out := map[int][]grid.Range{}
	for _, rg := range append(append([]grid.Range{}, s.Spills...), s.Arrays...) {
		if rg.Rows()*rg.Cols() < 2 {
			continue
		}
		for r := rg.R1; r <= rg.R2; r++ {
			out[r] = append(out[r], rg)
		}
	}
	return out
}

// inResult tells whether a cell is part of an array formula's result, not
// its formula's cell.
func (x side) inResult(row, col int) bool {
	for _, rg := range x.results[row] {
		if rg.Contains(row, col) && (row != rg.R1 || col != rg.C1) {
			return true
		}
	}
	return false
}

// fillers pairs again, in a sheet with array formulas' results (with
// Options.Spills), the rows that hold nothing but results' cells, or
// nothing: which of them pair says nothing (a result's cells are where its
// formula puts them, whatever rows were added or removed), so between each
// two rows paired by what they hold they pair in order from the top, and
// those left over are added or removed. matches pair rows in order; blank
// tells the rows that hold nothing else.
func fillers(matches [][2]int, blankA, blankB []bool) [][2]int {
	var out [][2]int
	pi, pj := 0, 0
	gap := func(i2, j2 int) {
		i, j := pi, pj
		for {
			for i < i2 && !blankA[i] {
				i++
			}
			for j < j2 && !blankB[j] {
				j++
			}
			if i >= i2 || j >= j2 {
				return
			}
			out = append(out, [2]int{i, j})
			i, j = i+1, j+1
		}
	}
	for _, m := range matches {
		if blankA[m[0]] || blankB[m[1]] {
			continue
		}
		gap(m[0], m[1])
		out = append(out, m)
		pi, pj = m[0]+1, m[1]+1
	}
	gap(len(blankA), len(blankB))
	return out
}

// formulaOf is a cell's formula, as rewritten.
func (x side) formulaOf(row, col int, f string) string {
	if x.rewrite == nil {
		return f
	}
	k := [2]int{row, col}
	g, ok := x.rewritten[k]
	if !ok {
		g = x.rewrite(f)
		x.rewritten[k] = g
	}
	return g
}

// epochDays are the days between the 1900 and the 1904 date systems.
const epochDays = 1462

// key describes a cell for alignment: constants by value, formulas by their
// pattern relative to the cell (so a formula moved with its row matches).
// columnRefs finds the columns in a formula's pattern (C[-2], C3).
var columnRefs = regexp.MustCompile(`C(?:\[-?\d+\]|\d+)`)

// rangeRows finds the rows of a range in a formula's pattern (C[-8]R[-1]:
// C[-8]R[4], its columns kept).
var rangeRows = regexp.MustCompile(`(C(?:\[-?\d+\]|\d+)?)R(?:\[-?\d+\]|\d+):(C(?:\[-?\d+\]|\d+)?)R(?:\[-?\d+\]|\d+)`)

func (x side) key(row, col int) string {
	c := x.s.At(row, col)
	if c == nil || c.IsEmpty() || len(x.results) > 0 && x.inResult(row, col) {
		return ""
	}
	if c.Formula != "" {
		k, _ := formula.Pattern(x.formulaOf(row, col, c.Formula), row, col)
		if x.loose {
			k = columnRefs.ReplaceAllString(k, "C")
		}
		if x.ranges {
			k = rangeRows.ReplaceAllString(k, "${1}R:${2}R")
		}
		return "=" + k
	}
	if x.epoch && c.Kind == grid.Number {
		if f := x.wb.FormatOf(c); f.Kind == grid.Date || f.Kind == grid.DateTime {
			shifted := *c
			shifted.Num += epochDays
			c = &shifted
		}
	}
	return strconv.Itoa(int(c.Kind)) + ":" + grid.Display(c, grid.Format{}, false)
}

func hash(parts ...string) uint64 {
	h := fnv.New64a()
	for _, p := range parts {
		h.Write([]byte(p))
		h.Write([]byte{0})
	}
	return h.Sum64()
}

// alike reports two formulas doing the same kind of thing (both a SUM,
// say), so a total whose range grew still pairs with its old self.
func alike(A side, ra, ca int, B side, rb, cb int) bool {
	x, y := A.s.At(ra, ca), B.s.At(rb, cb)
	if x == nil || y == nil || x.Formula == "" || y.Formula == "" {
		return false
	}
	fx, fy := formula.Calls(x.Formula), formula.Calls(y.Formula)
	return len(fx) > 0 && len(fy) > 0 && fx[0] == fy[0]
}

// rowOverlap is the share of rows two sheets have in common, for spotting
// a renamed sheet. Rows are compared by their contents regardless of
// column, so a column inserted at the same time does not hide the match.
func rowOverlap(A, B side) float64 {
	ua, ub := A.s.Used(), B.s.Used()
	if ua.Empty() || ub.Empty() {
		return 0
	}
	rows := func(x side, u grid.Range) map[uint64]int {
		x.rewritten = map[[2]int]string{}
		m := map[uint64]int{}
		for r := u.R1; r <= u.R2; r++ {
			var parts []string
			for c := u.C1; c <= u.C2; c++ {
				if k := x.key(r, c); k != "" {
					parts = append(parts, k)
				}
			}
			if len(parts) == 0 {
				continue // blank rows say nothing
			}
			sort.Strings(parts)
			m[hash(parts...)]++
		}
		return m
	}
	ma, mb := rows(A, ua), rows(B, ub)
	common, na, nb := 0, 0, 0
	for h, n := range ma {
		common += min(n, mb[h])
		na += n
	}
	for _, n := range mb {
		nb += n
	}
	// Measured against the smaller sheet, so rows added or changed since
	// do not hide that most of the old sheet is still there.
	if smaller := min(na, nb); smaller > 0 {
		return float64(common) / float64(smaller)
	}
	return 0
}

// sheetAlign is how a sheet's columns and rows pair up: steps in order,
// and the rows that moved (old and new index, 0-based).
type sheetAlign struct {
	cols, rows    []step
	moved, placed [][2]int
	// blocks are columns whose rows moved on their own (alignBlocks).
	blocks []blockAlign
}

// prepare sets how two sides key their cells for the options (once: a side
// prepared stays so).
func prepare(A, B side, opts Options) (side, side) {
	A.epoch, B.epoch = opts.Dates && A.wb.Date1904, opts.Dates && B.wb.Date1904
	A.loose, B.loose = opts.ColumnShifts, opts.ColumnShifts
	A.ranges, B.ranges = opts.Ranges, opts.Ranges
	if opts.Rewrite != nil && A.rewritten == nil {
		name := A.s.Name
		A.rewrite = func(f string) string { return opts.Rewrite(name, f) }
		A.rewritten = map[[2]int]string{}
	}
	if opts.Spills && A.results == nil {
		A.results, B.results = resultsOf(A.s), resultsOf(B.s)
	}
	return A, B
}

// alignSheet aligns a sheet's columns, then its rows over the columns
// both have.
func alignSheet(A, B side, opts Options) sheetAlign {
	A, B = prepare(A, B, opts)
	ua, ub := A.s.Used(), B.s.Used()
	ra, rb := max(ua.R2, 0), max(ub.R2, 0)
	ca, cb := max(ua.C2, 0), max(ub.C2, 0)

	// Columns: aligned only when the count changed; otherwise they pair up
	// in place.
	var colSteps []step
	if ca == cb {
		for c := 0; c < ca; c++ {
			colSteps = append(colSteps, step{c, c})
		}
	} else {
		colSteps = alignColumns(A, B, ra, rb, ca, cb, opts.LostRefs)
	}
	// Rows, over the matched columns that either side holds a cell in: a
	// column empty on both sides keys every row alike (a used range that
	// spans the grid, A1 and XFD1048576, holds two columns).
	pairs := held(A.s, B.s, matched(colSteps))
	sig := func(x side, rows int, pick int) ([]uint64, []bool) {
		out := make([]uint64, rows)
		blank := make([]bool, rows)
		parts := make([]string, len(pairs))
		for r := 1; r <= rows; r++ {
			empty := true
			for k, p := range pairs {
				parts[k] = x.key(r, p[pick])
				empty = empty && parts[k] == ""
			}
			out[r-1], blank[r-1] = hash(parts...), empty
		}
		return out, blank
	}
	sa1, blankA := sig(A, ra, 0)
	sb1, blankB := sig(B, rb, 1)
	similar := func(i, j int) bool {
		same, used := 0, 0
		for _, p := range pairs {
			ka, kb := A.key(i+1, p[0]), B.key(j+1, p[1])
			if ka == "" && kb == "" {
				continue
			}
			used++
			if ka == kb || alike(A, i+1, p[0], B, j+1, p[1]) || opts.LostRefs && lostRef(ka, kb) {
				same++
			}
		}
		return used > 0 && same*2 >= used
	}
	matches := align(sa1, sb1)
	var moved, placed [][2]int
	var skipA, skipB map[int]bool
	if opts.Moves {
		matches, moved, placed = findMoves(sa1, sb1, fillGaps(sa1, sb1, matches), blankA, blankB)
	}
	if opts.Spills && len(A.results)+len(B.results) > 0 {
		matches = fillers(matches, blankA, blankB)
		var kept [][2]int
		for _, p := range placed {
			if !blankA[p[0]] && !blankB[p[1]] {
				kept = append(kept, p)
			}
		}
		placed = kept
	}
	if opts.Moves {
		skipA, skipB = map[int]bool{}, map[int]bool{}
		for _, m := range append(append([][2]int{}, moved...), placed...) {
			skipA[m[0]], skipB[m[1]] = true, true
		}
	}
	return sheetAlign{cols: colSteps, rows: pairUpSkipping(ra, rb, matches, similar, skipA, skipB), moved: moved, placed: placed}
}

// held keeps the column pairs that hold a cell (a value, a formula or a
// format) on either side: those that hold none compare alike in every row.
func held(sa, sb *grid.Sheet, pairs [][2]int) [][2]int {
	ha, hb := Columns(sa), Columns(sb)
	out := pairs[:0:0]
	for _, p := range pairs {
		if ha[p[0]] || hb[p[1]] {
			out = append(out, p)
		}
	}
	return out
}

// Columns gives the columns of a sheet that hold a cell: a value, a formula
// or a format. It reads the cells stored, not the used range's rectangle.
func Columns(s *grid.Sheet) map[int]bool {
	out := map[int]bool{}
	u := s.Used()
	for r := u.R1; r <= u.R2; r++ {
		for c := 1; c <= s.RowLen(r); c++ {
			if x := s.At(r, c); !x.IsEmpty() || x.Fmt != 0 {
				out[c] = true
			}
		}
	}
	return out
}

// matched are the column pairs in both versions, 1-based.
func matched(colSteps []step) [][2]int {
	var pairs [][2]int
	for _, st := range colSteps {
		if st.a >= 0 && st.b >= 0 {
			pairs = append(pairs, [2]int{st.a + 1, st.b + 1})
		}
	}
	return pairs
}

func sheet(wa *grid.Workbook, sa *grid.Sheet, wb *grid.Workbook, sb *grid.Sheet, opts Options) Sheet {
	d := Sheet{Name: sb.Name}
	A, B := side{wb: wa, s: sa}, side{wb: wb, s: sb}
	ua, ub := sa.Used(), sb.Used()
	ca, cb := max(ua.C2, 0), max(ub.C2, 0)
	al := alignSheet(A, B, opts)
	for _, st := range al.cols {
		switch {
		case st.a >= 0 && st.b >= 0:
		case st.b >= 0:
			d.ColsAdded = addLine(d.ColsAdded, st.b+1, "")
		default:
			d.ColsRemoved = addLine(d.ColsRemoved, st.a+1, "")
		}
	}
	pairs := held(sa, sb, matched(al.cols))
	rowSteps := al.rows

	type colRun struct {
		r1, r2   int
		old, new string
	}
	runs := map[int]*colRun{}
	flushRun := func(c int) {
		if run := runs[c]; run != nil {
			rg := grid.Range{R1: run.r1, C1: c, R2: run.r2, C2: c}
			d.Formats = append(d.Formats, FormatChange{Range: rg.String(), Old: run.old, New: run.new})
			delete(runs, c)
		}
	}
	listed := 0
	for _, st := range rowSteps {
		switch {
		case st.a < 0:
			d.RowsAdded = addLine(d.RowsAdded, st.b+1, rowContent(B, st.b+1, cb))
			continue
		case st.b < 0:
			d.RowsRemoved = addLine(d.RowsRemoved, st.a+1, rowContent(A, st.a+1, ca))
			continue
		}
		oldRow, newRow := st.a+1, st.b+1
		for _, p := range pairs {
			ch, fmtOld, fmtNew, changed := compare(A, oldRow, p[0], B, newRow, p[1])
			if changed {
				if opts.MaxCells > 0 && listed >= opts.MaxCells {
					d.MoreCells++
				} else {
					d.Cells = append(d.Cells, ch)
					listed++
				}
			}
			if fmtOld != fmtNew {
				if run := runs[p[1]]; run != nil && run.r2 == newRow-1 && run.old == fmtOld && run.new == fmtNew {
					run.r2 = newRow
				} else {
					flushRun(p[1])
					runs[p[1]] = &colRun{newRow, newRow, fmtOld, fmtNew}
				}
			} else {
				flushRun(p[1])
			}
		}
	}
	cols := make([]int, 0, len(runs))
	for c := range runs {
		cols = append(cols, c)
	}
	sort.Ints(cols)
	for _, c := range cols {
		flushRun(c)
	}
	// Rows that moved, or were paired apart from the others: their cells
	// against where they were (number formats aside).
	for _, m := range append(append([][2]int{}, al.placed...), al.moved...) {
		for _, p := range pairs {
			if ch, _, _, changed := compare(A, m[0]+1, p[0], B, m[1]+1, p[1]); changed {
				if opts.MaxCells > 0 && listed >= opts.MaxCells {
					d.MoreCells++
				} else {
					d.Cells = append(d.Cells, ch)
					listed++
				}
			}
		}
	}
	d.RowsMoved = movedRuns(al.moved)
	d.Outline = append(outlineChanges(sa, sb, al.rows, false), outlineChanges(sa, sb, al.cols, true)...)
	d.Tables, d.Merges = tableChanges(sa, sb, al.rows, al.cols), mergeChanges(sa, sb, al.rows, al.cols)
	d.Filters = filterChanges(wa, sa, wb, sb, pairsOf(al.rows, al.placed, al.moved))
	sort.SliceStable(d.Formats, func(i, j int) bool {
		ri, _ := grid.ParseRange(d.Formats[i].Range)
		rj, _ := grid.ParseRange(d.Formats[j].Range)
		if ri.C1 != rj.C1 {
			return ri.C1 < rj.C1
		}
		return ri.R1 < rj.R1
	})
	return d
}

// alignColumns aligns columns by their first values (usually the header),
// which inserting rows further down does not disturb.
func alignColumns(A, B side, ra, rb, ca, cb int, lostRefs bool) []step {
	// The first values of each column, from the top: read off the cells
	// stored, row by row, so a column that holds nothing costs nothing.
	heads := func(x side, rows, cols int) [][]string {
		out := make([][]string, cols)
		full := 0
		for r := 1; r <= rows && full < cols; r++ {
			for c := 1; c <= min(cols, x.s.RowLen(r)); c++ {
				if len(out[c-1]) >= 20 {
					continue
				}
				if k := x.key(r, c); k != "" {
					if out[c-1] = append(out[c-1], k); len(out[c-1]) == 20 {
						full++
					}
				}
			}
		}
		return out
	}
	ha, hb := heads(A, ra, ca), heads(B, rb, cb)
	sa := make([]uint64, ca)
	sb := make([]uint64, cb)
	for c := 0; c < ca; c++ {
		sa[c] = hash(ha[c][:min(3, len(ha[c]))]...)
	}
	for c := 0; c < cb; c++ {
		sb[c] = hash(hb[c][:min(3, len(hb[c]))]...)
	}
	similar := func(i, j int) bool {
		count := map[string]int{}
		for _, v := range ha[i] {
			count[v]++
		}
		same, lost := 0, 0
		for _, v := range hb[j] {
			if count[v] > 0 {
				count[v]--
				same++
			} else if lostRefs && refLost(v) {
				lost++
			}
		}
		if lost > 0 {
			// Formulas that lost a reference pair with old formulas left over.
			left := 0
			for v, n := range count {
				if n > 0 && formulaKey(v) && !refLost(v) {
					left += n
				}
			}
			same += min(lost, left)
		}
		n := max(len(ha[i]), len(hb[j]))
		return n > 0 && same*2 >= n
	}
	return pairUp(ca, cb, align(sa, sb), similar)
}

// formulaKey tells whether a cell's key (as side.key gives it) is a
// formula's; refLost whether that formula reads what was deleted.
func formulaKey(k string) bool { return strings.HasPrefix(k, "=") }
func refLost(k string) bool    { return formulaKey(k) && strings.Contains(k, "#REF!") }

// lostRef tells whether a cell's key now is its old formula with a
// reference lost to #REF!.
func lostRef(old, now string) bool { return formulaKey(old) && !refLost(old) && refLost(now) }

func addLine(list []Lines, n int, content string) []Lines {
	if k := len(list); k > 0 && list[k-1].To == n-1 {
		list[k-1].To = n
		return list
	}
	return append(list, Lines{From: n, To: n, Content: content})
}

func rowContent(x side, row, cols int) string {
	var parts []string
	last := 0
	for c := 1; c <= min(cols, x.s.RowLen(row)); c++ { // the cells stored: past them all is empty
		r := repr(x, row, c)
		parts = append(parts, r)
		if r != "" {
			last = c
		}
	}
	return grid.Truncate(strings.Join(parts[:last], ", "), 120)
}

// repr shows a cell for a reader: formulas with =, text quoted.
func repr(x side, row, col int) string {
	c := x.s.At(row, col)
	if c == nil || c.IsEmpty() {
		return ""
	}
	if c.Formula != "" {
		return "=" + engine.Shown(x.wb, x.s, row, col)
	}
	return value(x, row, col)
}

// inArray tells whether a cell is in the range of an array formula: the same
// text gives other values there than in a plain one.
func (x side) inArray(row, col int) bool {
	return slices.ContainsFunc(x.s.Arrays, func(a grid.Range) bool { return a.Contains(row, col) })
}

func value(x side, row, col int) string {
	c := x.wb.Value(x.s, row, col)
	if c == nil {
		return ""
	}
	if c.Pending {
		return "?"
	}
	v := grid.Display(c, x.wb.FormatOf(c), x.wb.Date1904)
	if c.Kind == grid.Text {
		return strconv.Quote(v)
	}
	return v
}

func formatName(x side, row, col int) string {
	c := x.s.At(row, col)
	if c == nil || c.IsEmpty() || c.Kind != grid.Number {
		return ""
	}
	f := x.wb.FormatOf(c)
	name := f.Kind.String()
	if f.Kind == grid.Currency && f.Symbol != "" {
		name += " " + f.Symbol
	}
	return name
}

// compare reports whether a cell changed, and the number formats on both
// sides (compared separately: a cell can keep its value and change format).
func compare(A side, ra, ca int, B side, rb, cb int) (Change, string, string, bool) {
	ch := Change{Cell: grid.CellName(rb, cb)}
	if ra != rb || ca != cb {
		ch.OldCell = grid.CellName(ra, ca)
	}
	fa, fb := formatName(A, ra, ca), formatName(B, rb, cb)
	if fa == "" || fb == "" {
		fa, fb = "", "" // a format only matters on numbers present on both sides
	}
	x, y := A.s.At(ra, ca), B.s.At(rb, cb)
	xe, ye := x == nil || x.IsEmpty(), y == nil || y.IsEmpty()
	switch {
	case xe && ye:
		return ch, fa, fb, false
	case xe || ye || (x.Formula == "") != (y.Formula == ""):
		ch.Old, ch.New = repr(A, ra, ca), repr(B, rb, cb)
		return ch, fa, fb, true
	case x.Formula != "":
		ka, _ := formula.Pattern(x.Formula, ra, ca)
		kb, _ := formula.Pattern(y.Formula, rb, cb)
		if ka != kb && strings.Contains(x.Formula+y.Formula, "SINGLE(") {
			// An @ goes without saying in a plain formula: as they are shown.
			ka, _ = formula.Pattern(engine.Shown(A.wb, A.s, ra, ca), ra, ca)
			kb, _ = formula.Pattern(engine.Shown(B.wb, B.s, rb, cb), rb, cb)
		}
		if ka != kb || A.inArray(ra, ca) != B.inArray(rb, cb) && repr(A, ra, ca) != repr(B, rb, cb) {
			ch.Old, ch.New = repr(A, ra, ca), repr(B, rb, cb)
			return ch, fa, fb, true
		}
		va, vb := value(A, ra, ca), value(B, rb, cb)
		if va != vb && va != "?" && vb != "?" && !sameNumber(A, ra, ca, B, rb, cb) {
			ch.Old, ch.New, ch.Note = va, vb, "result of "+repr(B, rb, cb)
			return ch, fa, fb, true
		}
		return ch, fa, fb, false
	}
	if sameNumber(A, ra, ca, B, rb, cb) {
		return ch, fa, fb, false
	}
	va, vb := value(A, ra, ca), value(B, rb, cb)
	if va == vb && x.Kind == y.Kind {
		return ch, fa, fb, false
	}
	ch.Old, ch.New = va, vb
	return ch, fa, fb, true
}

func sameNumber(A side, ra, ca int, B side, rb, cb int) bool {
	x, y := A.wb.Value(A.s, ra, ca), B.wb.Value(B.s, rb, cb)
	if x == nil || y == nil || x.Kind != grid.Number || y.Kind != grid.Number || x.Pending || y.Pending {
		return false
	}
	return math.Abs(x.Num-y.Num) <= 1e-9*math.Max(1, math.Max(math.Abs(x.Num), math.Abs(y.Num)))
}

// Summary is a one-line account of a sheet's changes.
func (d Sheet) Summary() string {
	var parts []string
	count := func(ls []Lines, word string, added bool) {
		n := 0
		for _, l := range ls {
			n += l.To - l.From + 1
		}
		if n == 0 {
			return
		}
		verb := map[bool]string{true: "added", false: "removed"}[added]
		parts = append(parts, fmt.Sprintf("%s %s", plural(n, word), verb))
	}
	count(d.RowsAdded, "row", true)
	count(d.RowsRemoved, "row", false)
	count(d.ColsAdded, "column", true)
	count(d.ColsRemoved, "column", false)
	if n := movedCount(d.RowsMoved); n > 0 {
		parts = append(parts, plural(n, "row")+" moved")
	}
	if n := len(d.Cells) + d.MoreCells; n > 0 {
		parts = append(parts, plural(n, "cell")+" changed")
	}
	if n := len(d.Formats); n > 0 {
		parts = append(parts, plural(n, "number format change"))
	}
	parts = append(parts, d.Outline...)
	parts = append(parts, d.Tables...)
	parts = append(parts, d.Filters...)
	parts = append(parts, d.Merges...)
	if d.RenamedFrom != "" {
		parts = append([]string{"renamed from " + grid.QuoteSheet(d.RenamedFrom)}, parts...)
	}
	if d.Hidden != "" {
		parts = append(parts, d.Hidden)
	}
	return strings.Join(parts, ", ")
}

func plural(n int, word string) string {
	if n == 1 {
		return "1 " + word
	}
	return strconv.Itoa(n) + " " + word + "s"
}

func movedCount(ms []Moved) int {
	n := 0
	for _, m := range ms {
		n += m.Rows
	}
	return n
}
