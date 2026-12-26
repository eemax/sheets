package xlsx

import (
	"slices"
	"strconv"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// thinRows are the rows of a held workbook while the full editor changes it, in place of
// excelize's (see sheetFile): the cells as the workbook's version has them, which other
// versions share until a row is written to, and their looks.
//
// What they do not know, they say (whole). That is kept until the command is done, and
// nobody has to look at what they are given instead: the command is then run again the
// full way, whatever it said and did.
type thinRows struct {
	by     *Thin
	sheets map[string]*thinSheet  // by lower-cased name
	names  map[string]*thinSheet  // as spelled, most often asked for so
	looks  map[string]*sheetLooks // as they were when it began
	was    *grid.Workbook         // as it was then
	from   *State                 // the version it began with
	files  bool                   // the file is written at once (see splice)
	metas  bool                   // a cell carries value metadata, which only the file has
}

// Thin is whether the edits of a run may leave out the rows of the workbook a program
// holds, and once one asked for what is only in the file, why they may not.
type Thin struct {
	mu   sync.Mutex
	why  string
	kept string // why the workbook was opened with its rows
	file bool   // the file is written when they are done (see splice)
	open bool   // it was opened without
	// batch: the file of what they leave is made by them all in one go, so none leaves it
	// to be written of typed cells alone.
	batch bool
	// Of a batch written to a file (see Batch.Line): the line it is at, and the commands
	// that were found to need the rows.
	line []string
	rows map[string]bool
	more int
}

// Again readies for another run of a batch of which a line needed the rows: that command
// has them then, and the others still go without. False where it was tried enough.
func (t *Thin) Again() bool {
	t.mu.Lock()
	defer t.mu.Unlock()
	if len(t.line) == 0 || t.rows[t.line[0]] || t.more == linesAgain {
		return false
	}
	if t.rows == nil {
		t.rows = map[string]bool{}
	}
	t.rows[t.line[0]] = true
	t.why, t.open, t.line, t.more = "", false, nil, t.more+1
	return true
}

// linesAgain is how many commands of a batch may turn out to need the rows before all are
// given them: what came before each is done once more.
const linesAgain = 3

// wrote is told of a file written with its rows, or so it seems: none may be once the
// workbook was opened without.
func (t *Thin) wrote() {
	if t != nil && t.opened() {
		t.whole("a file is written in the midst of acts without its rows")
	}
}

func (t *Thin) opened() bool {
	t.mu.Lock()
	defer t.mu.Unlock()
	return t.open
}

// Kept says why the edits had the whole file from the first, "" where they had not.
func (t *Thin) Kept() string {
	t.mu.Lock()
	defer t.mu.Unlock()
	return t.kept
}

func (t *Thin) not(why string) {
	if t == nil {
		return
	}
	t.mu.Lock()
	defer t.mu.Unlock()
	t.kept = why
}

// Why says what needed the file, "" for nothing.
func (t *Thin) Why() string {
	if t == nil {
		return ""
	}
	t.mu.Lock()
	defer t.mu.Unlock()
	return t.why
}

func (t *Thin) whole(why string) {
	if t == nil {
		return
	}
	t.mu.Lock()
	defer t.mu.Unlock()
	if t.why == "" {
		t.why = why
	}
}

func (r *thinRows) whole(why string) {
	if r != nil {
		r.by.whole(why)
	}
}

func (r *thinRows) sheet(name string) *thinSheet {
	if s, ok := r.names[name]; ok {
		return s
	}
	return r.sheets[strings.ToLower(name)]
}

// thinSheet is a sheet's rows. Its cells and looks are those of the version the edit
// began with but for the rows that are its own.
type thinSheet struct {
	by   *Thin
	sh   *grid.Sheet
	made grid.Own
	own  []uint8 // by row: which of what it holds is this edit's alone
	// looks are by row, from 1; what a file says of its columns is the head's.
	looks   []lineLook
	lent    bool // the list looks is a version's: see ownList
	touched bool // something was changed at all
	// clean tells that the looks were what a save leaves of them (see kept) but for the rows
	// written to since.
	clean bool
	// moved tells that rows, or what they hold, went elsewhere: which of them were written
	// to does not tell any more which are otherwise.
	moved  bool
	loaded bool // excelize would have read it, and written it anew
	// sizes are the rows whose height is what their text took when Excel last showed it.
	sizes []RowSize
	// restyled tells that cells have other styles than the version's: their number
	// formats are read again (see thinNext).
	restyled bool
	moves    []lineMove // whole rows and columns put in and taken out
	// far and long are how far excelize would hold cells in a row, and how many rows,
	// where it made some to look at them: what is given to a whole row or column goes to
	// those too.
	far  map[int]int
	long int

	merges      []grid.Range
	mergesKnown bool
	cols        map[int]int // the styles of columns asked for
}

// lineMove is n rows, or columns, put in before at, or -n taken out from it on.
type lineMove struct {
	cols  bool
	at, n int
}

const (
	ownCellsOf uint8 = 1 << iota
	ownLooksOf
	changedOf // something of it was written, whose it is by now
)

func newThinSheet(by *Thin, sh *grid.Sheet, looks *sheetLooks) *thinSheet {
	s := &thinSheet{by: by, sh: sh.Lend(), far: map[int]int{}}
	if looks != nil {
		s.looks, s.lent, s.clean = looks.flat().rows, true, looks.clean && len(looks.over) == 0
	}
	s.own = make([]uint8, max(sh.Rows(), len(s.looks)))
	return s
}

// ownList has the list of looks be this edit's alone, before it is changed.
func (s *thinSheet) ownList() {
	if s.lent {
		s.looks, s.lent = slices.Clone(s.looks), false
	}
}

// first is where the value of a cell is: in the first of the merged cells it lies in.
func (s *thinSheet) first(x *sheetFile, row, col int) (int, int) {
	if !s.mergesKnown {
		s.merges, s.mergesKnown = nil, true
		list, err := x.f.GetMergeCells(s.sh.Name, true)
		if err != nil {
			x.rows.whole("merged cells cannot be read")
		}
		for _, m := range list {
			if r, err := grid.ParseRange(m.GetStartAxis() + ":" + m.GetEndAxis()); err == nil {
				s.merges = append(s.merges, r)
			}
		}
	}
	for _, m := range s.merges {
		if m.Contains(row, col) {
			return m.R1, m.C1
		}
	}
	return row, col
}

// rowsHeld is how many rows excelize would hold.
func (s *thinSheet) rowsHeld() int { return max(s.long, len(s.looks), s.lastLine()) }

// wide is the last column with a cell.
func (s *thinSheet) wide() int {
	n := 0
	for i := range s.looks {
		n = max(n, len(s.looks[i].cells))
	}
	for _, far := range s.far {
		n = max(n, far)
	}
	return n
}

// reach notes a cell excelize makes to look at it.
func (s *thinSheet) reach(row, col int) {
	s.long = max(s.long, row)
	if col > 0 && (row > len(s.looks) || col > len(s.looks[row-1].cells)) && col > s.far[row] {
		s.far[row] = col
	}
}

// trimmed is after excelize wrote its sheets and read them again: only what holds
// something is left.
func (s *thinSheet) trimmed() {
	clear(s.far)
	s.long = 0
}

func (s *thinSheet) mark(row int, what uint8) (had bool) {
	for len(s.own) < row {
		s.own = append(s.own, ownCellsOf|ownLooksOf)
	}
	had = s.own[row-1]&what != 0
	s.own[row-1] |= what | changedOf
	s.touched = true
	return had
}

func (s *thinSheet) set(row, col int, c grid.Cell) {
	if !s.mark(row, ownCellsOf) {
		s.sh.OwnRowOf(&s.made, row, col)
	}
	if c.IsEmpty() && col > s.sh.RowLen(row) {
		return
	}
	if c.Kind != grid.Empty || c.Formula != "" {
		s.restyled = true // its number format is its style's
	}
	s.sh.Set(row, col, c)
}

func (s *thinSheet) setFormula(row, col int, text string) {
	c := s.sh.Get(row, col)
	if text == "" && c.Formula == "" {
		return
	}
	c.Formula, c.Shared, c.Computed = formula.FromFile(text), false, false
	c.Unprefixed = text != "" && len(formula.Unprefixed(text)) > 0
	c.Pending = text != "" && (c.Kind == grid.Empty || c.Unprefixed)
	s.set(row, col, c)
	if col > len(s.look(row).cells) || s.look(row).cells[col-1] < 0 {
		s.style(grid.Range{R1: row, C1: col, R2: row, C2: col}, 0)
	}
}

func (s *thinSheet) formula(row, col int) string {
	c := s.sh.At(row, col)
	if c == nil || c.Formula == "" {
		return ""
	}
	return formula.ToFile(c.Formula)
}

// formulaAt tells whether a cell may show a formula, its own or that of the first of
// those it is merged with.
func (s *thinSheet) formulaAt(x *sheetFile, row, col int) bool {
	s.first(x, row, col)
	c := s.sh.At(row, col)
	return len(s.merges) > 0 || c != nil && c.Formula != ""
}

// text is what GetCellValue gives: raw, as the file has it.
func (s *thinSheet) text(row, col int, raw bool) string {
	c := s.sh.At(row, col)
	if c == nil {
		return ""
	}
	switch c.Kind {
	case grid.Text, grid.Error:
		return c.Text
	case grid.Bool:
		if raw {
			return map[bool]string{true: "1", false: "0"}[c.Bool]
		}
		return map[bool]string{true: "TRUE", false: "FALSE"}[c.Bool]
	case grid.Number:
		return strconv.FormatFloat(c.Num, 'f', -1, 64)
	}
	return ""
}

func (s *thinSheet) kind(row, col int) excelize.CellType {
	c := s.sh.At(row, col)
	switch {
	case c == nil || c.IsEmpty():
		return excelize.CellTypeUnset
	case c.Kind == grid.Bool:
		return excelize.CellTypeBool
	case c.Kind == grid.Error:
		return excelize.CellTypeError
	case c.Kind == grid.Text && c.Formula != "":
		return excelize.CellTypeFormula
	case c.Kind == grid.Text:
		return excelize.CellTypeSharedString
	}
	return excelize.CellTypeUnset
}

// Looks.

func (s *thinSheet) look(row int) lineLook {
	if row < 1 || row > len(s.looks) {
		return lineLook{style: -1}
	}
	return s.looks[row-1]
}

// ownLook is a row's look to change, its cells reaching to column to.
func (s *thinSheet) ownLook(row, to int) *lineLook {
	s.ownList()
	for len(s.looks) < row {
		s.looks = append(s.looks, lineLook{style: -1})
	}
	l := &s.looks[row-1]
	if !s.mark(row, ownLooksOf) {
		cells := make([]int32, len(l.cells), max(len(l.cells), to))
		copy(cells, l.cells)
		l.cells = cells
	}
	for len(l.cells) < to {
		l.cells = append(l.cells, -1)
	}
	return l
}

// styleOf is the style a cell shows, as GetCellStyle gives it.
func (s *thinSheet) styleOf(x *sheetFile, row, col int) (int, error) {
	s.reach(row, col)
	l := s.look(row)
	if col <= len(l.cells) && l.cells[col-1] > 0 {
		return int(l.cells[col-1]), nil
	}
	if l.style > 0 {
		return int(l.style), nil
	}
	if id, ok := s.cols[col]; ok {
		return id, nil
	}
	id, err := x.f.GetColStyle(s.sh.Name, grid.ColName(col))
	if err != nil {
		return 0, err
	}
	if s.cols == nil {
		s.cols = map[int]int{}
	}
	s.cols[col] = id
	return id, nil
}

// style gives cells a style. One of style 0 that holds nothing is not kept in a file, and
// left out where the next version is made (see thinNext).
func (s *thinSheet) style(r grid.Range, id int32) {
	s.restyled = true
	s.long = max(s.long, r.R2)
	for row := r.R1; row <= r.R2; row++ {
		l := s.ownLook(row, r.C2)
		for col := r.C1; col <= r.C2; col++ {
			l.cells[col-1] = id
		}
	}
}

func (s *thinSheet) styleRow(row int, id int32) {
	s.reach(row, 0)
	l := s.ownLook(row, s.far[row])
	l.style = id
	for i := range l.cells {
		l.cells[i] = id
	}
	s.restyled = true
}

func (s *thinSheet) height(row int, height float64) {
	if s.sh.RowFlat(row) || height == 0 {
		s.by.whole("a row of no height is given one, or another none")
	}
	s.ownLook(row, 0).height = strconv.FormatFloat(height, 'f', -1, 64)
	s.moveSizes(func(z RowSize) []RowSize { // it is no longer what its text takes
		if row < z.From || row > z.To {
			return []RowSize{z}
		}
		before, after := z, z
		before.To, after.From = row-1, row+1
		return []RowSize{before, after}
	})
}

// heightOf is the height the file gives a row, if any.
func (s *thinSheet) heightOf(row int) (float64, bool) {
	if s.sh.RowFlat(row) {
		return 0, true
	}
	if ht, err := strconv.ParseFloat(s.look(row).height, 64); err == nil {
		return ht, true
	}
	for _, z := range s.sizes {
		if z.From <= row && row <= z.To {
			return z.Height, true
		}
	}
	return 0, false
}

func (s *thinSheet) moveSizes(move func(z RowSize) []RowSize) {
	if len(s.sizes) == 0 {
		return
	}
	var out []RowSize
	for _, z := range s.sizes {
		for _, m := range move(z) {
			if m.From <= m.To {
				out = append(out, m)
			}
		}
	}
	s.sizes = out
}

func (s *thinSheet) hidden(row int) bool { return s.sh.RowHidden(row) && !s.sh.RowFlat(row) }

func (s *thinSheet) show(row int, visible bool) {
	if visible && s.sh.RowFlat(row) {
		return // it is as low as it was
	}
	s.touched = true
	s.sh.HiddenRows = grid.PutRun(s.sh.HiddenRows, row, !visible)
}

// Lines.

func (s *thinSheet) putRows(at, n int) {
	if last := grid.MaxRows - n; s.rowsHeld() > last { // they hold a look or a height at most, and go off the end
		s.takeRows(max(at, last+1), grid.MaxRows)
	}
	s.moved = true
	s.ownList()
	s.moves = append(s.moves, lineMove{false, at, n})
	s.touched, s.mergesKnown = true, false
	s.sh.PutRows(at, n)
	if at <= len(s.looks) {
		s.looks = slices.Insert(s.looks, at-1, slices.Repeat([]lineLook{{style: -1}}, n)...)
	}
	if at <= len(s.own) {
		s.own = slices.Insert(s.own, at-1, make([]uint8, n)...)
	}
	s.moveRows(at, n)
}

func (s *thinSheet) takeRows(from, to int) {
	s.moved = true
	s.ownList()
	s.moves = append(s.moves, lineMove{false, from, from - to - 1})
	s.touched, s.mergesKnown = true, false
	s.sh.TakeRows(from, to)
	if from <= len(s.looks) {
		s.looks = slices.Delete(s.looks, from-1, min(to, len(s.looks)))
	}
	if from <= len(s.own) {
		s.own = slices.Delete(s.own, from-1, min(to, len(s.own)))
	}
	s.moveRows(from, from-to-1)
}

// moveRows moves what is said of rows: n put in before at, or taken out from it.
func (s *thinSheet) moveRows(at, n int) {
	sh := s.sh
	sh.HiddenRows, sh.FlatRows = grid.MoveLines(sh.HiddenRows, at, n), grid.MoveLines(sh.FlatRows, at, n)
	sh.Outline.Rows = grid.MoveLevels(sh.Outline.Rows, at, n)
	move := func(row int) (int, bool) {
		switch {
		case row < at:
			return row, true
		case n < 0 && row < at-n:
			return 0, false
		}
		return row + n, true
	}
	s.moveSizes(func(z RowSize) (out []RowSize) {
		for _, r := range grid.MoveLines([]grid.Run{{From: z.From, To: z.To}}, at, n) {
			z.From, z.To = r.From, r.To
			out = append(out, z)
		}
		return out
	})
	var folded []int
	for _, row := range sh.Outline.FoldedRows {
		if row, ok := move(row); ok {
			folded = append(folded, row)
		}
	}
	sh.Outline.FoldedRows = folded
	if s.long >= at {
		s.long = max(s.long+n, at-1)
	}
	far := map[int]int{}
	for row, col := range s.far {
		if row, ok := move(row); ok {
			far[row] = col
		}
	}
	s.far = far
}

func (s *thinSheet) putCols(at, n int) {
	s.moves = append(s.moves, lineMove{true, at, n})
	s.sh = s.eachCols(func(sh *grid.Sheet, from, to int) {
		sh.PutCols(at, n, from, to)
	}, at, func(cells []int32) []int32 {
		out := make([]int32, 0, len(cells)+n)
		out = append(out, cells[:at-1]...)
		for range n {
			out = append(out, -1)
		}
		return append(out, cells[at-1:]...)
	})
	for row, col := range s.far {
		if col >= at {
			s.far[row] = col + n
		}
	}
}

func (s *thinSheet) takeCols(c1, c2 int) {
	s.moves = append(s.moves, lineMove{true, c1, c1 - c2 - 1})
	s.sh = s.eachCols(func(sh *grid.Sheet, from, to int) {
		sh.TakeCols(c1, c2, from, to)
	}, c1, func(cells []int32) []int32 {
		return append(slices.Clone(cells[:c1-1]), cells[min(c2, len(cells)):]...)
	})
	for row, col := range s.far {
		if col >= c1 {
			s.far[row] = max(col-(c2-c1+1), c1-1)
		}
	}
}

// eachCols changes the rows that reach column at, several at once.
func (s *thinSheet) eachCols(cells func(sh *grid.Sheet, from, to int), at int, looks func([]int32) []int32) *grid.Sheet {
	s.touched, s.moved, s.mergesKnown, s.cols = true, true, false, nil
	s.sh.OwnList()
	sideBySideIn(s.sh.Rows(), 4096, func(from, to int) { cells(s.sh, from+1, to) })
	s.eachLooks(func(l *lineLook, kept func([]int32, func([]int32) []int32) []int32) {
		if len(l.cells) >= at {
			l.cells = kept(l.cells, looks)
		}
	})
	return s.sh
}

// eachLooks changes the looks of all rows, several at once. Rows that look the same hold
// one list between them: kept gives what fn makes of such a list, made once.
func (s *thinSheet) eachLooks(fn func(l *lineLook, kept func(cells []int32, make func([]int32) []int32) []int32)) {
	s.moved = true
	s.ownList()
	sideBySideIn(len(s.looks), 4096, func(from, to int) {
		made := map[*int32][]int32{}
		lines := &lineStyles{}
		kept := func(cells []int32, make func([]int32) []int32) []int32 {
			if len(cells) == 0 {
				return cells
			}
			out, ok := made[&cells[0]]
			if !ok || len(out) == 0 {
				out = lines.keep(make(cells))
				made[&cells[0]] = out
			}
			return out
		}
		for i := from; i < to; i++ {
			fn(&s.looks[i], kept)
			if i < len(s.own) {
				s.own[i] &^= ownLooksOf // its list may be another row's too
			}
		}
	})
}

// flat gives a sheet's looks with those laid over them in their rows.
func (l *sheetLooks) flat() *sheetLooks {
	if len(l.over) == 0 {
		return l
	}
	rows := slices.Clone(l.rows)
	own := map[int]bool{}
	for pos, id := range l.over {
		for len(rows) < pos[0] {
			rows = append(rows, lineLook{style: -1})
		}
		rl := &rows[pos[0]-1]
		if !own[pos[0]] {
			own[pos[0]], rl.cells = true, slices.Clone(rl.cells)
		}
		for len(rl.cells) < pos[1] {
			rl.cells = append(rl.cells, -1)
		}
		rl.cells[pos[1]-1] = id
	}
	for row := range own { // as reading them has it: to the last cell there is
		rl := &rows[row-1]
		for n := len(rl.cells); n > 0 && rl.cells[n-1] < 0; n-- {
			rl.cells = rl.cells[:n-1]
		}
	}
	return &sheetLooks{cols: l.cols, rows: rows}
}

// plain gives the cells without a style, in columns or rows that have one, style id, as
// markPlain does in a file; it tells whether there are any. With 0 it only looks.
func (s *thinSheet) plain(looks *sheetLooks, id int32) bool {
	pl := &partLooks{}
	if looks != nil {
		pl.cols = looks.cols
	}
	cols := map[int]bool{}
	bare := func(l *lineLook, c int) bool {
		if l.cells[c] != 0 {
			return false
		}
		if l.style > 0 {
			return true
		}
		has, ok := cols[c]
		if !ok {
			has = pl.col(c+1) != 0
			cols[c] = has
		}
		return has
	}
	any := false
	for i := range s.looks {
		for c := range s.looks[i].cells {
			if bare(&s.looks[i], c) {
				if any = true; id == 0 {
					return true
				}
				s.ownLook(i+1, 0).cells[c] = id
			}
		}
	}
	return any
}

// lastStyle is the number of the last cell format of a workbook.
func lastStyle(f *excelize.File) (int, error) {
	if _, err := CellStyle(f, 0); err != nil {
		return 0, err
	}
	return len(f.Styles.CellXfs.Xf) - 1, nil
}

// lineState and setLine are what a row has to do with groups (see lines).
func (s *thinSheet) lineState(row int) lineState {
	return lineState{s.sh.Outline.LevelOf(false, row), s.hidden(row), slices.Contains(s.sh.Outline.FoldedRows, row)}
}

func (s *thinSheet) setLine(row int, st lineState) {
	s.reach(row, 0)
	s.touched = true
	o := &s.sh.Outline
	o.Rows = grid.PutLevel(o.Rows, row, st.level)
	s.show(row, !st.hidden)
	i, there := slices.BinarySearch(o.FoldedRows, row)
	if st.folded && !there {
		o.FoldedRows = slices.Insert(slices.Clone(o.FoldedRows), i, row)
	} else if !st.folded && there {
		o.FoldedRows = slices.Delete(slices.Clone(o.FoldedRows), i, i+1)
	}
}

// lastLine is the last row with a state, and deepest the deepest level of any.
func (s *thinSheet) lastLine() int {
	last := 0
	if o := s.sh.Outline.Rows; len(o) > 0 {
		last = o[len(o)-1].To
	}
	if h := s.sh.HiddenRows; len(h) > 0 {
		last = max(last, h[len(h)-1].To)
	}
	for _, row := range s.sh.Outline.FoldedRows {
		last = max(last, row)
	}
	return last
}

func (s *thinSheet) deepest() int {
	deep := 0
	for _, l := range s.sh.Outline.Rows {
		deep = max(deep, l.Level)
	}
	return deep
}
