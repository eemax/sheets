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
	// Rounded are results that differ only by what arithmetic with binary
	// fractions leaves in the last digits, sheet by sheet: no change, but told.
	Rounded []Rounded `json:"rounded,omitempty"`
}

// Rounded counts the results of a sheet that differ in their last digits
// alone, with the first of them.
type Rounded struct {
	Sheet string `json:"sheet"`
	Cells int    `json:"cells"`
	First string `json:"first"`
	Old   string `json:"old"`
	New   string `json:"new"`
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
	ColsMoved   []ColsMoved    `json:"cols_moved,omitempty"`
	NotCompared []Gap          `json:"not_compared,omitempty"` // what could not be told apart
	Cells       []Change       `json:"cells,omitempty"`
	Formats     []FormatChange `json:"formats,omitempty"`
	MoreCells   int            `json:"more_cells,omitempty"`
}

// Lines is a run of added or removed rows or columns, with what they held.
type Lines struct {
	From    int    `json:"from"` // row number, or column index
	To      int    `json:"to"`
	Columns string `json:"columns,omitempty"` // of rows, the columns alone that were added or removed
	Content string `json:"content,omitempty"` // first line's values, for rows
	// Rest is what the other rows of the run hold, where rows were both added and
	// removed: whether one became the other cannot be told.
	Rest []string `json:"rest,omitempty"`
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
	// Columns are the columns that moved, as A:D, when a sort of a range left
	// the cells beside it where they were; "" for whole rows.
	Columns string `json:"columns,omitempty"`
}

// ColsMoved is a run of columns that moved together: old columns From to
// From+Cols-1 are now columns To to To+Cols-1.
type ColsMoved struct {
	From int `json:"from"`
	To   int `json:"to"`
	Cols int `json:"cols"`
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
	// ColsMoved are the columns that moved among the others, as runs; Cols
	// has them last.
	ColsMoved []ColsMoved
	// Moved are the rows that moved (with Options.Moves), as runs.
	Moved []Moved
	// Crowded tells that rows were left over because too many changed, with
	// no value of their own, to compare each with each.
	Crowded bool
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
	sl := pairLines(A, B, opts)
	p := SheetPair{Old: sa, New: sb, ColsMoved: colRuns(sl.colsMoved), Crowded: sl.crowded}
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

// pairLines pairs a sheet's columns and rows, those of blocks that moved on
// their own apart (with Options.Moves). Rows that changed are known by their
// keys, unless columns that stayed where they are say that the rest of the
// table moved without them (alignBlocks).
func pairLines(A, B side, opts Options) sheetAlign {
	sl := alignSheet(A, B, opts)
	if !opts.Moves {
		return sl
	}
	keyed := sl.keyed
	apart, stayed := alignBlocks(A, B, opts, sl)
	if keyed == nil {
		return apart
	}
	if stayed == nil {
		return *keyed
	}
	rows := pairsAll(*keyed)
	if len(apart.blocks) > 0 {
		cost := cellsChanged(A, B, pairsAll(apart), stayed)
		for _, bl := range apart.blocks {
			cost += cellsChanged(A, B, append(append(stepPairs(bl.rows), bl.placed...), bl.moved...), bl.cols)
		}
		if cost < cellsChanged(A, B, rows, held(A.s, B.s, matched(keyed.cols))) {
			return apart
		}
		return *keyed
	}
	both := slices.DeleteFunc(slices.Clone(rows), func(q [2]int) bool { return q[0] < 0 || q[1] < 0 })
	for _, p := range stayed {
		of := rows
		if A.computes(p[0]) && B.computes(p[1]) {
			of = both // =B2*C2 all the way down stays whatever row is put in, and tells of none
		}
		if differs(A, B, of, p) {
			return apart
		}
	}
	return *keyed // what stayed is the same whichever way the rows went
}

// computes tells whether a column holds formulas, and no value but its heading.
func (x side) computes(col int) bool {
	formulas, typed := 0, 0
	for r := 1; r <= x.s.Used().R2; r++ {
		if k := x.key(r, col); formulaKey(k) {
			formulas++
		} else if k != "" {
			typed++
		}
	}
	return formulas > 0 && typed <= 1
}

// pairsAll gives all of an alignment's rows as pairs (0-based, -1 for a line
// only one side has).
func pairsAll(al sheetAlign) [][2]int {
	return append(append(stepPairs(al.rows), al.placed...), al.moved...)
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

// colRuns joins columns that moved together.
func colRuns(moved [][2]int) []ColsMoved {
	var out []ColsMoved
	for _, m := range movedRuns(moved) {
		out = append(out, ColsMoved{From: m.From, To: m.To, Cols: m.Rows})
	}
	return out
}

// Workbooks compares two versions of a workbook.
func Workbooks(a, b *grid.Workbook, opts Options) Result {
	res := Result{}
	matchA, oneSheet := matchSheets(a, b)
	// Pair all sheets first. A formula may read a column on a sheet
	// that comes after its own.
	paired := make(map[*grid.Sheet]comparison)
	var shifts []columnShift
	for _, sa := range a.Sheets {
		if sb := matchA[sa]; sb != nil {
			c := pairSheet(a, sa, b, sb, opts)
			paired[sb] = c
			if len(c.lines.colsMoved) == 0 && len(c.diff.ColsRemoved)+len(c.diff.ColsAdded) != 0 {
				cols := c.lines.cols
				shifts = append(shifts, columnShift{sa.Name, runs(c.diff.ColsRemoved), runs(c.diff.ColsAdded), cols[len(cols)-1].a < 0})
			}
		}
	}
	for _, sb := range b.Sheets {
		c, ok := paired[sb]
		if !ok {
			res.Sheets = append(res.Sheets, Sheet{Name: sb.Name, Status: "added", Used: usedString(sb)})
			continue
		}
		sa := c.old.s
		d, rounded := c.compare(opts, shifts)
		if rounded.Cells > 0 {
			res.Rounded = append(res.Rounded, rounded)
		}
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
	return len(d.RowsAdded)+len(d.RowsRemoved)+len(d.RowsMoved)+len(d.ColsMoved)+len(d.NotCompared)+len(d.ColsAdded)+len(d.ColsRemoved)+len(d.Cells)+len(d.Formats)+len(d.Outline)+len(d.Tables)+len(d.Merges)+len(d.Filters)+d.MoreCells == 0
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
		k := formula.PatternKey(x.formulaOf(row, col, c.Formula), row, col)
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
	// (Rows alike but in the last digits pair: compare tells them apart.)
	return strconv.Itoa(int(c.Kind)) + ":" + grid.Display(c, grid.Format{}, false)
}

// textKey begins the key of a text typed in.
var textKey = strconv.Itoa(int(grid.Text)) + ":"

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
	cols, rows    []step // the columns that moved come last in cols
	moved, placed [][2]int
	colsMoved     [][2]int
	crowded       bool // rows left over, too many to compare
	// keyed is the alignment with the rows that changed known by their keys
	// (keyRows); nil when that tells of none.
	keyed *sheetAlign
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
	not := map[[2]int]bool{}
	for {
		al, guessed := alignLines(A, B, opts, not)
		if !opts.Moves {
			return al
		}
		// A column taken for another by what it holds holds the same in most
		// rows, or it is not that one.
		rows, told := pairsAll(al), false
		if al.keyed != nil {
			rows = pairsAll(*al.keyed)
		}
		for _, g := range guessed {
			p := [2]int{g.a, g.b}
			same, used := 0, 0
			for _, q := range rows {
				if q[0] < 0 || q[1] < 0 {
					continue
				}
				x, y := A.key(q[0]+1, p[0]+1), B.key(q[1]+1, p[1]+1)
				if x == "" && y == "" {
					continue
				}
				used++
				if x == y || opts.LostRefs && lostRef(x, y) {
					same++
				}
			}
			if used > 3 && float64(same) < g.share*float64(used) && !not[p] {
				not[p], told = true, true
			}
		}
		if !told {
			return al
		}
	}
}

// alignLines is alignSheet once: guessed are the columns paired by what they
// hold, not those told apart by then.
func alignLines(A, B side, opts Options, not map[[2]int]bool) (al sheetAlign, guessed []guess) {
	ua, ub := A.s.Used(), B.s.Used()
	ra, rb := max(ua.R2, 0), max(ub.R2, 0)
	ca, cb := max(ua.C2, 0), max(ub.C2, 0)

	colSteps, colsMoved, guessed := alignColumns(A, B, ra, rb, ca, cb, opts.LostRefs, not)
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
	if !opts.Moves {
		return pairRows(A, B, opts, sheetAlign{cols: colSteps, colsMoved: colsMoved}, ra, rb, matches, nil, nil, similar, blankA, blankB), guessed
	}
	matches = fillGaps(sa1, sb1, matches)
	was := sheetAlign{cols: colSteps, colsMoved: colsMoved}
	inOrder, moved, placed := findMoves(sa1, sb1, matches, blankA, blankB, nil)
	var some bool
	var heads [2]int
	heads[0], _ = headingRow(A, ra, ca)
	heads[1], _ = headingRow(B, rb, cb)
	inOrder2, moved2, placed2 := findMoves(sa1, sb1, matches, blankA, blankB, func(known [][2]int) (ps [][2]int) {
		ps, was.crowded = keyRows(A, B, ra, rb, pairs, heads, known, blankA, blankB)
		some = len(ps) > 0
		return ps
	})
	out := pairRows(A, B, opts, was, ra, rb, inOrder, moved, placed, similar, blankA, blankB)
	if some {
		k := pairRows(A, B, opts, was, ra, rb, inOrder2, moved2, placed2, similar, blankA, blankB)
		out.keyed = &k
	}
	return out, guessed
}

// pairRows completes an alignment (its columns known) with its rows: those
// that match in order, moved and are in their place, and the rest between
// them.
func pairRows(A, B side, opts Options, al sheetAlign, ra, rb int, matches, moved, placed [][2]int, similar func(i, j int) bool, blankA, blankB []bool) sheetAlign {
	var skipA, skipB map[int]bool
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
	rows := pairUpSkipping(ra, rb, matches, similar, skipA, skipB)
	if ra == rb && ra > 0 && !slices.ContainsFunc(rows, func(st step) bool { return st.a >= 0 && st.b >= 0 }) && len(moved)+len(placed) == 0 {
		// Nothing is as it was: the rows are changed where they are.
		rows = rows[:0]
		for r := 0; r < ra; r++ {
			rows = append(rows, step{r, r})
		}
	}
	if opts.Moves && len(moved) == 0 {
		cols := matched(al.cols)
		rows = replaced(rows, func(i, j int) bool {
			for _, p := range cols {
				if near(A.s.At(i+1, p[0]), B.s.At(j+1, p[1])) {
					return true
				}
			}
			return false
		})
	}
	al.rows, al.moved, al.placed = rows, moved, placed
	return al
}

// replaced pairs, in order, as many rows removed as added in the same place
// that share something typed in, or nearly (some says so of two): rows changed
// where they are, though not half of a row is as it was.
func replaced(rows []step, some func(i, j int) bool) []step {
	var out []step
	for i := 0; i < len(rows); {
		if rows[i].a >= 0 && rows[i].b >= 0 {
			out = append(out, rows[i])
			i++
			continue
		}
		from := i
		var olds, news []int
		for ; i < len(rows) && (rows[i].a < 0 || rows[i].b < 0); i++ {
			if rows[i].a >= 0 {
				olds = append(olds, rows[i].a)
			} else {
				news = append(news, rows[i].b)
			}
		}
		if len(olds) != len(news) {
			out = append(out, rows[from:i]...)
			continue
		}
		for k := range olds {
			if some(olds[k], news[k]) {
				out = append(out, step{olds[k], news[k]})
			} else {
				out = append(out, step{olds[k], -1}, step{-1, news[k]})
			}
		}
	}
	return out
}

// near tells whether what was typed into two cells is the same or nearly: a
// number within a hundredth, a text that begins or ends as the other does for
// more than half of it.
func near(x, y *grid.Cell) bool {
	if x == nil || y == nil || x.Formula != "" || y.Formula != "" || x.Kind != y.Kind {
		return false
	}
	switch x.Kind {
	case grid.Number:
		return math.Abs(x.Num-y.Num) <= math.Abs(x.Num)/100
	case grid.Text:
		head, tail := sharedEnds(x.Text, y.Text)
		return max(head, tail)*2 > max(len(x.Text), len(y.Text))
	}
	return false
}

// sharedEnds is how much of two texts is the same from their start, and from their end.
func sharedEnds(x, y string) (head, tail int) {
	n := min(len(x), len(y))
	for head < n && x[head] == y[head] {
		head++
	}
	for tail < n && x[len(x)-1-tail] == y[len(y)-1-tail] {
		tail++
	}
	return head, tail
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
	sort.Slice(pairs, func(i, j int) bool { return pairs[i][1] < pairs[j][1] }) // columns moved stand last
	return pairs
}

// kinds of changes, the ones listed first when there are too many to list.
const (
	typedChanged   = iota // a value typed in
	formulaChanged        // a formula
	resultChanged         // what a formula gives
	changeKinds
)

type comparison struct {
	old, new side
	lines    sheetAlign
	diff     Sheet
}

type columnShift struct {
	sheet          string
	removed, added [][2]int
	edge           bool // the last run added is at the right edge
}

func runs(lines []Lines) (out [][2]int) {
	for _, l := range lines {
		out = append(out, [2]int{l.From, l.To})
	}
	return out
}

func pairSheet(wa *grid.Workbook, sa *grid.Sheet, wb *grid.Workbook, sb *grid.Sheet, opts Options) comparison {
	A, B := prepare(side{wb: wa, s: sa}, side{wb: wb, s: sb}, opts)
	al := pairLines(A, B, opts)
	d := Sheet{Name: sb.Name}
	for _, st := range al.cols {
		switch {
		case st.a >= 0 && st.b >= 0:
		case st.b >= 0:
			d.ColsAdded = addLine(d.ColsAdded, st.b+1, "")
		default:
			d.ColsRemoved = addLine(d.ColsRemoved, st.a+1, "")
		}
	}
	d.ColsMoved = colRuns(al.colsMoved)
	return comparison{A, B, al, d}
}

func (c comparison) compare(opts Options, shifts []columnShift) (Sheet, Rounded) {
	A, B, al, d := c.old, c.new, c.lines, c.diff
	wa, wb, sa, sb := A.wb, B.wb, A.s, B.s
	rounded := Rounded{Sheet: sb.Name}
	ua, ub := sa.Used(), sb.Used()
	ca, cb := max(ua.C2, 0), max(ub.C2, 0)
	if len(al.colsMoved) != 0 {
		shifts = nil // a column taken elsewhere is not an insertion or deletion
	}
	pairs := held(sa, sb, matched(al.cols))
	inBlock := map[int]bool{}
	for _, bl := range al.blocks {
		for _, c := range bl.cols {
			inBlock[c[0]] = true
		}
	}
	rest := pairs
	if len(inBlock) > 0 {
		rest = slices.DeleteFunc(slices.Clone(pairs), func(p [2]int) bool { return inBlock[p[0]] })
	}

	// The cells changed: of too many, those typed in are listed before
	// formulas, and those before what formulas give.
	type found struct {
		row, col int
		ch       Change
	}
	var cells [changeKinds][]found
	total := 0
	check := func(oldRow, newRow int, p [2]int) (string, string) {
		ch, fmtOld, fmtNew, how := compare(A, oldRow, p[0], B, newRow, p[1], shifts)
		switch how.is {
		case changed:
			total++
			if opts.MaxCells <= 0 || len(cells[how.kind]) < opts.MaxCells {
				cells[how.kind] = append(cells[how.kind], found{newRow, p[1], ch})
			}
		case roundedOff:
			if rounded.Cells++; rounded.Cells == 1 {
				rounded.First, rounded.Old, rounded.New = ch.Cell, ch.Old, ch.New
			}
		}
		return fmtOld, fmtNew
	}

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
	for _, st := range al.rows {
		switch {
		case st.a < 0:
			d.RowsAdded = addLine(d.RowsAdded, st.b+1, rowContent(B, st.b+1, 1, cb))
		case st.b < 0:
			d.RowsRemoved = addLine(d.RowsRemoved, st.a+1, rowContent(A, st.a+1, 1, ca))
		}
	}
	// walk compares some columns over the rows paired, in the new order: a run
	// of number formats changed is one of rows that stand together now.
	walk := func(rows [][2]int, cols [][2]int) {
		rows = slices.DeleteFunc(rows, func(q [2]int) bool { return q[0] < 0 || q[1] < 0 })
		sort.SliceStable(rows, func(i, j int) bool { return rows[i][1] < rows[j][1] })
		for _, q := range rows {
			newRow := q[1] + 1
			for _, p := range cols {
				fmtOld, fmtNew := check(q[0]+1, newRow, p)
				run := runs[p[1]]
				if run != nil && (fmtOld == fmtNew || run.r2 != newRow-1 || run.old != fmtOld || run.new != fmtNew) {
					flushRun(p[1])
					run = nil
				}
				switch {
				case fmtOld == fmtNew:
				case run != nil:
					run.r2 = newRow
				default:
					runs[p[1]] = &colRun{newRow, newRow, fmtOld, fmtNew}
				}
			}
		}
		for _, p := range cols {
			flushRun(p[1])
		}
	}
	walk(pairsAll(al), rest)
	d.RowsMoved = movedRuns(al.moved)
	if len(al.blocks) > 0 {
		gone, come := onlyIn(al.rows)
		for _, bl := range al.blocks {
			// Columns whose rows moved on their own.
			lo, hi := span(bl.cols, 0), span(bl.cols, 1)
			for _, q := range stepPairs(bl.rows) {
				switch {
				case q[0] >= 0 && q[1] >= 0:
				case q[1] < 0 && !gone[q[0]]:
					if c := rowContent(A, q[0]+1, lo[0], lo[1]); c != "" {
						d.RowsRemoved = append(d.RowsRemoved, Lines{From: q[0] + 1, To: q[0] + 1, Columns: grid.LineText(true, lo[0], lo[1]), Content: c})
					}
				case q[0] < 0 && !come[q[1]]:
					if c := rowContent(B, q[1]+1, hi[0], hi[1]); c != "" {
						d.RowsAdded = append(d.RowsAdded, Lines{From: q[1] + 1, To: q[1] + 1, Columns: grid.LineText(true, hi[0], hi[1]), Content: c})
					}
				}
			}
			walk(append(append(stepPairs(bl.rows), bl.placed...), bl.moved...), bl.cols)
			for _, m := range movedRuns(bl.moved) {
				m.Columns = grid.LineText(true, hi[0], hi[1])
				d.RowsMoved = append(d.RowsMoved, m)
			}
		}
	}
	if len(d.RowsRemoved) > 0 && len(d.RowsAdded) > 0 {
		theRest(A, d.RowsRemoved, ca, opts.MaxCells)
		theRest(B, d.RowsAdded, cb, opts.MaxCells)
	}
	tellRowsApart(A, B, d.RowsRemoved, d.RowsAdded, ca, cb)
	var list []found
	for _, k := range cells {
		if opts.MaxCells > 0 {
			k = k[:min(len(k), opts.MaxCells-len(list))]
		}
		list = append(list, k...)
	}
	sort.SliceStable(list, func(i, j int) bool {
		if list[i].row != list[j].row {
			return list[i].row < list[j].row
		}
		return list[i].col < list[j].col
	})
	for _, f := range list {
		d.Cells = append(d.Cells, f.ch)
	}
	d.MoreCells = total - len(list)
	p := SheetPair{Old: sa, New: sb, Rows: pairsOf(al.rows, al.placed, al.moved), Crowded: al.crowded}
	for _, st := range al.cols {
		p.Cols = append(p.Cols, Pair{st.a + 1, st.b + 1})
	}
	for range al.blocks {
		p.Blocks = append(p.Blocks, Block{})
	}
	d.NotCompared = NotCompared(p)
	d.Outline = append(outlineChanges(sa, sb, al.rows, false), outlineChanges(sa, sb, al.cols, true)...)
	d.Tables, d.Merges = tableChanges(sa, sb, al.rows, al.cols), mergeChanges(sa, sb, al.rows, al.cols)
	d.Filters = filterChanges(wa, sa, wb, sb, p.Rows)
	sort.SliceStable(d.Formats, func(i, j int) bool {
		ri, _ := grid.ParseRange(d.Formats[i].Range)
		rj, _ := grid.ParseRange(d.Formats[j].Range)
		if ri.C1 != rj.C1 {
			return ri.C1 < rj.C1
		}
		return ri.R1 < rj.R1
	})
	return d, rounded
}

// onlyIn are the rows (0-based) that only the old version has, and the new.
func onlyIn(rows []step) (gone, come map[int]bool) {
	gone, come = map[int]bool{}, map[int]bool{}
	for _, st := range rows {
		if st.b < 0 {
			gone[st.a] = true
		} else if st.a < 0 {
			come[st.b] = true
		}
	}
	return gone, come
}

// span is the first and the last of some columns, in the old version (0) or
// the new one (1).
func span(cols [][2]int, pick int) [2]int {
	s := [2]int{cols[0][pick], cols[0][pick]}
	for _, c := range cols {
		s[0], s[1] = min(s[0], c[pick]), max(s[1], c[pick])
	}
	return s
}

// tellRowsApart shows rows removed and added from where they differ, when
// what is shown of them, cut short, is the same.
func tellRowsApart(A, B side, removed, added []Lines, ca, cb int) {
	if len(removed) == 0 {
		return
	}
	at := map[string][]int{}
	for i, l := range added {
		if l.Columns == "" && l.Content != "" {
			at[l.Content] = append(at[l.Content], i)
		}
	}
	for i := range removed {
		l := &removed[i]
		js := at[l.Content]
		if len(js) == 0 || l.Columns != "" {
			continue
		}
		r := &added[js[0]]
		at[l.Content] = js[1:]
		l.Content, r.Content = rowsApart(A, l.From, ca, B, r.From, cb)
	}
}

func rowsApart(A side, ra, ca int, B side, rb, cb int) (string, string) {
	x, y := wholeRow(A, ra, 1, ca, repr), wholeRow(B, rb, 1, cb, repr)
	if x == y {
		x, y = wholeRow(A, ra, 1, ca, exactly), wholeRow(B, rb, 1, cb, exactly)
	}
	return grid.CutApart(x, y, contentWidth)
}

// exactly is repr with all that a number typed in holds, whatever its format
// hides.
func exactly(x side, row, col int) string {
	if c := x.s.At(row, col); c != nil && c.Formula == "" && c.Kind == grid.Number {
		return grid.Exactly(c.Num, x.wb.FormatOf(c), x.wb.Date1904)
	}
	return repr(x, row, col)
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

// contentWidth bounds what is shown of a row added or removed.
const contentWidth = 120

func rowContent(x side, row, from, to int) string {
	return CutRow(wholeRow(x, row, from, to, repr))
}

// theRest adds what the rows of a run after its first hold, of most rows in all; 0 is all.
func theRest(x side, ls []Lines, cols, most int) {
	n := 0
	for i := range ls {
		for r := ls[i].From + 1; r <= ls[i].To && ls[i].Columns == "" && (most <= 0 || n < most); r++ {
			ls[i].Rest = append(ls[i].Rest, rowContent(x, r, 1, cols))
			n++
		}
	}
}

// RowText is what a row holds in some columns, as a reader is shown it.
func RowText(wb *grid.Workbook, s *grid.Sheet, row, from, to int) string {
	return wholeRow(side{wb: wb, s: s}, row, from, to, repr)
}

// ColumnText is the first cell a column holds, its heading mostly.
func ColumnText(wb *grid.Workbook, s *grid.Sheet, col int) string {
	for r := 1; r <= s.Rows(); r++ {
		if t := repr(side{wb: wb, s: s}, r, col); t != "" {
			return t
		}
	}
	return ""
}

// CutRow shortens what a row holds to what is shown of it: its long texts first, so that
// what stands after them is seen.
func CutRow(text string) string {
	if len(text) > contentWidth {
		text = quoted.ReplaceAllStringFunc(text, func(t string) string {
			if r := []rune(t); len(r) > 36 {
				return string(r[:23]) + "…" + string(r[len(r)-7:])
			}
			return t
		})
	}
	return grid.Truncate(text, contentWidth)
}

// quoted is a text in its quotes: each is matched whole, or what stands between two of them
// would be taken for one.
var quoted = regexp.MustCompile(`"(?:[^"\\]|\\.)*"`)

func wholeRow(x side, row, from, to int, show func(side, int, int) string) string {
	var parts []string
	last := 0
	for c := from; c <= min(to, x.s.RowLen(row)); c++ { // the cells stored: past them all is empty
		r := show(x, row, c)
		parts = append(parts, r)
		if r != "" {
			last = len(parts)
		}
	}
	return strings.Join(parts[:last], ", ")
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

// verdict is what comparing two cells found.
type verdict struct {
	is   int // unchanged, changed or roundedOff
	kind int // of a change: typedChanged and so on
}

const (
	unchanged = iota
	changed
	roundedOff // results that differ in their last digits alone
)

// compare tells whether a cell changed, and the number formats on both
// sides (compared separately: a cell can keep its value and change format).
func compare(A side, ra, ca int, B side, rb, cb int, shifts []columnShift) (Change, string, string, verdict) {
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
		return ch, fa, fb, verdict{}
	case xe || ye || (x.Formula == "") != (y.Formula == ""):
		ch.Old, ch.New = repr(A, ra, ca), repr(B, rb, cb)
		kind := formulaChanged
		if (xe || x.Formula == "") && (ye || y.Formula == "") {
			kind = typedChanged
		}
		return ch, fa, fb, verdict{changed, kind}
	case x.Formula != "":
		// Replay the columns as check --against does, then allow a sort
		// to have copied the formula to another row. Its old relative
		// column offsets are not evidence: deleting C takes =B2*D2 in
		// E2 to =B2*C2 in D2, not =A2*C2.
		expected := ""
		same := func(old, now string) bool {
			unchanged := ra == rb && ca == cb && old == now
			col := ca
			if len(shifts) > 0 {
				for _, e := range shifts {
					added := e.added
					if unchanged && e.edge {
						// New inputs to a formula already reading them need
						// not be an insertion. Still replay interior shifts.
						added = added[:len(added)-1]
					}
					old = ShiftLines(old, A.s.Name, e.sheet, true, e.removed, added)
				}
				col = cb
				if ra == rb {
					if unchanged && old != now {
						expected = old
					}
					return old == now
				}
			} else if unchanged {
				return true
			}
			return formula.PatternKey(old, ra, col) == formula.PatternKey(now, rb, cb)
		}
		held := same(x.Formula, y.Formula)
		if !held && (strings.Contains(x.Formula, "SINGLE(") || strings.Contains(y.Formula, "SINGLE(")) {
			// An @ goes without saying in a plain formula: as they are shown.
			held = same(engine.Shown(A.wb, A.s, ra, ca), engine.Shown(B.wb, B.s, rb, cb))
		}
		if !held || A.inArray(ra, ca) != B.inArray(rb, cb) && repr(A, ra, ca) != repr(B, rb, cb) {
			ch.Old, ch.New = repr(A, ra, ca), repr(B, rb, cb)
			if expected != "" && !held {
				ch.Note = "columns changed; Excel writes =" + formula.ShowAt(expected)
			}
			return ch, fa, fb, verdict{changed, formulaChanged}
		}
	}
	computed := x.Formula != "" || A.inSpill(ra, ca) && B.inSpill(rb, cb)
	is := sameValue(A, ra, ca, B, rb, cb, computed)
	if is == unchanged {
		return ch, fa, fb, verdict{}
	}
	ch.Old, ch.New = values(A, ra, ca, B, rb, cb)
	if x.Formula != "" {
		ch.Note = "result of " + repr(B, rb, cb)
	}
	if computed {
		return ch, fa, fb, verdict{is, resultChanged}
	}
	return ch, fa, fb, verdict{is, typedChanged}
}

// inSpill tells whether a cell holds part of an array formula's result.
func (x side) inSpill(row, col int) bool {
	in := func(rg grid.Range) bool { return rg.Contains(row, col) }
	return slices.ContainsFunc(x.s.Spills, in) || slices.ContainsFunc(x.s.Arrays, in)
}

// sameValue compares the values of two cells: typed numbers as they are
// stored, to the last bit; results (computed) as far as arithmetic is exact.
// A result unknown on either side tells nothing.
func sameValue(A side, ra, ca int, B side, rb, cb int, computed bool) int {
	x, y := A.wb.Value(A.s, ra, ca), B.wb.Value(B.s, rb, cb)
	if x == nil || y == nil {
		if (x == nil || x.Kind == grid.Empty) && (y == nil || y.Kind == grid.Empty) {
			return unchanged
		}
		return changed
	}
	if x.Pending || y.Pending {
		if computed || x.Pending && y.Pending {
			return unchanged
		}
		return changed
	}
	if x.Kind != y.Kind {
		return changed
	}
	same := true
	switch x.Kind {
	case grid.Text, grid.Error:
		same = x.Text == y.Text
	case grid.Bool:
		same = x.Bool == y.Bool
	case grid.Number:
		a, b := x.Num, y.Num
		if A.wb.Date1904 != B.wb.Date1904 { // the same day has another number
			a, b = a+shiftOf(A, x), b+shiftOf(B, y)
			if a != x.Num || b != y.Num {
				same = grid.SameButRounding(a, b)
				break
			}
		}
		switch {
		case a == b:
		case computed && grid.SameButRounding(a, b):
			return roundedOff
		default:
			same = false
		}
	}
	if same {
		return unchanged
	}
	return changed
}

// shiftOf is what a date of a workbook that counts from 1904 lacks to the
// number of the same day counted from 1900.
func shiftOf(x side, c *grid.Cell) float64 {
	if f := x.wb.FormatOf(c); x.wb.Date1904 && (f.Kind == grid.Date || f.Kind == grid.DateTime) {
		return epochDays
	}
	return 0
}

// values shows two values that differ so that they can be told apart.
func values(A side, ra, ca int, B side, rb, cb int) (string, string) {
	x, y := A.wb.Value(A.s, ra, ca), B.wb.Value(B.s, rb, cb)
	va, vb := value(A, ra, ca), value(B, rb, cb)
	if va == vb && x != nil && y != nil && x.Kind == grid.Number && y.Kind == grid.Number {
		return grid.NumbersApart(x.Num, A.wb.FormatOf(x), A.wb.Date1904, y.Num, B.wb.FormatOf(y), B.wb.Date1904)
	}
	return va, vb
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
	if n := 0; len(d.ColsMoved) > 0 {
		for _, m := range d.ColsMoved {
			n += m.Cols
		}
		parts = append(parts, plural(n, "column")+" moved")
	}
	if n := len(d.Cells) + d.MoreCells; n > 0 {
		parts = append(parts, plural(n, "cell")+" changed")
	}
	if n := len(d.Formats); n > 0 {
		parts = append(parts, plural(n, "number format change"))
	}
	if len(d.NotCompared) > 0 {
		parts = append(parts, "not all compared")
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
