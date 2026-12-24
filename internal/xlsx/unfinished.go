package xlsx

import (
	"cmp"
	"fmt"
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
)

// What an edit left to be finished: the new cells that do not look or work
// like the ones they stand next to, each with the command that puts it
// right. Excel leaves them so too (a row put in at a block's edge has not
// the borders its neighbours have, a name does not take in a line below its
// list), so sheets does, and says it. It is worked out from the two files,
// before and after, whatever editor, batch or script made the change: what a
// later step finished is not named.

// Added is what a session put in, by where it is in the file it left.
type Added struct {
	Lines []AddedLines
	Cells []AddedCell // written
	// Was is where a cell stood in the file before; false for one of a line
	// put in since, or a sheet that was not there.
	Was func(sheet string, row, col int) (string, int, int, bool)
	// Named is what a sheet was called before.
	Named func(sheet string) string
	// Typed is how a cell's number was typed (2.10, 007), "" for as it is
	// written out; false where that is not known.
	Typed func(sheet string, row, col int, num float64) (string, bool)
}

// AddedLines are whole rows or columns put in.
type AddedLines struct {
	Sheet    string
	Cols     bool
	From, To int
}

// AddedCell is a cell written.
type AddedCell struct {
	Sheet    string
	Row, Col int
}

// Unfinished is one thing left to do. Commands are the arguments of the
// sheets commands that do it, "" standing for the file.
type Unfinished struct {
	What     string
	Commands [][]string
}

// Findings are what an edit left to be finished.
type Findings struct {
	Left []Unfinished
	// Check are things only who asked can settle: a value a cell's own check
	// refuses is a slip, or the check is out of date.
	Check []string
	// Unread says what was not looked at, and why.
	Unread []string
	// Took says of the lines put in which took the look of the one before
	// them.
	Took []string
}

// addedBlock is lines new to a block of cells, next to one that was there.
// Along is what counts the lines (rows, or columns), across what crosses
// them.
type addedBlock struct {
	sheet    string
	cols     bool
	from, to int
	lo, hi   int
	whole    bool // put in, not only written
	over     bool // written over a total, which now stands after them
	left     *Unfinished
}

type finisher struct {
	was, now *linesBook
	add      Added
	fs       []Feature // of the file now
	Findings
	cells map[string]map[[2]int]bool // written, by lower-cased sheet
	fresh map[string]bool            // the sheets there were not, lower-cased
	moved map[string]int             // months the dates in the rules of those are to move
	tried int                        // bytes of sheets read to try commands
	runs  map[struct {
		s   *sheetLines
		col int
	}]*columnRuns
	untried map[string]bool   // commands given for their form alone (see sure)
	movedOf map[string]period // and which dates
}

// Lines is a saved workbook opened to look for what is unfinished in it.
type Lines struct {
	*linesBook
	err error
}

// OpenLines opens a workbook, and reads the sheets an edit was on: the slow
// part on a large one, which can go on beside other work. long are those an
// edit was on from top to bottom, or nearly.
func OpenLines(data []byte, sheets []string, long ...string) *Lines {
	return Unpack(data).Lines(sheets, long...)
}

func openLines(u *Unpacked, sheets, long []string) *Lines {
	b, err := readLines(u.data)
	if err != nil {
		return &Lines{err: err}
	}
	b.p.shared = u
	for _, n := range sheets {
		b.sheet(n)
	}
	if len(sheets) > 0 {
		b.strings()
	}
	for _, n := range long {
		if s := b.sheet(n); s != nil {
			s.readAll()
		}
	}
	return &Lines{linesBook: b}
}

// Long are the sheets with a column put in, or cells written on many rows.
func (a Added) Long() []string {
	n := map[string]int{}
	for _, l := range a.Lines {
		if l.Cols {
			n[l.Sheet] += manyRows
		}
	}
	for i, c := range a.Cells {
		if i == 0 || a.Cells[i-1].Row != c.Row {
			n[c.Sheet]++
		}
	}
	var out []string
	for name, rows := range n {
		if rows >= manyRows {
			out = append(out, name)
		}
	}
	return out
}

const manyRows = 5000

// Sheets are the sheets with new lines and cells, as they are called now.
func (a Added) Sheets() []string {
	var out []string
	add := func(n string) {
		if !slices.Contains(out, n) {
			out = append(out, n)
		}
	}
	for _, l := range a.Lines {
		add(l.Sheet)
	}
	for _, c := range a.Cells {
		add(c.Sheet)
	}
	return out
}

// FindUnfinished lists what is left to do. It closes both workbooks.
func FindUnfinished(before, after *Lines, add Added, features []Feature) (Findings, error) {
	var err error
	for _, l := range []*Lines{before, after} {
		if l.err != nil {
			err = l.err
			continue
		}
		defer l.close()
	}
	if err != nil {
		return Findings{}, err
	}
	was, now := before.linesBook, after.linesBook
	f := &finisher{was: was, now: now, add: add, fs: features, cells: map[string]map[[2]int]bool{}, fresh: map[string]bool{}, moved: map[string]int{}, movedOf: map[string]period{}}
	for _, c := range add.Cells {
		k := strings.ToLower(c.Sheet)
		if f.cells[k] == nil {
			f.cells[k] = map[[2]int]bool{}
		}
		f.cells[k][[2]int{c.Row, c.Col}] = true
	}
	for _, n := range now.names() {
		f.fresh[strings.ToLower(n)] = !slices.ContainsFunc(was.names(), func(o string) bool { return strings.EqualFold(o, add.Named(n)) })
	}
	f.fixedDates()
	blocks := f.blocks()
	whole := slices.Clone(blocks) // what a look is compared over stops at merged cells
	for i := range blocks {
		b := &blocks[i]
		if b.over {
			f.lookOver(b)
		} else {
			f.look(b)
		}
		f.rules(b)
		if b.left != nil {
			f.Left = append(f.Left, *b.left)
		} else if b.whole {
			f.says(b)
		}
	}
	f.formulas(whole)
	f.reads(whole)
	f.refused()
	f.codes()
	f.judge()
	for _, n := range now.unread {
		f.Unread = append(f.Unread, grid.QuoteSheet(n)+", whose cells are written in a way sheets does not read here")
	}
	return f.Findings, nil
}

// at reads a cell by line and place across it.
func at(s *sheetLines, cols bool, line, pos int) lineCell {
	if cols {
		return s.cell(pos, line)
	}
	return s.cell(line, pos)
}

// sides gives a format's borders as before, after, low and high of a line.
func (l *linesBook) sides(cols bool, id int) lineSides {
	s, ok := l.drawn[id]
	if !ok {
		s = l.x.lines(id)
		if l.drawn == nil {
			l.drawn = map[int]lineSides{}
		}
		l.drawn[id] = s
	}
	if cols {
		return lineSides{s[2], s[3], s[0], s[1]}
	}
	return s
}

// before gives a line's number in the file before, and its sheet, where what
// crosses the line goes by its number now.
func (f *finisher) before(b *addedBlock, line int) (*sheetLines, int, bool) {
	row, col := line, b.lo
	if b.cols {
		row, col = b.lo, line
	}
	sheet, r, c, ok := f.add.Was(b.sheet, row, col)
	if !ok {
		return nil, 0, false
	}
	s := f.was.sheet(sheet)
	if s == nil {
		return nil, 0, false
	}
	view := *s
	view.cross = func(row, col int) (int, int, bool) {
		if b.cols {
			_, at, _, ok := f.add.Was(b.sheet, row, line)
			return at, col, ok
		}
		_, _, to, ok := f.add.Was(b.sheet, line, col)
		return row, to, ok
	}
	if b.cols {
		return &view, c, true
	}
	return &view, r, true
}

// blocks finds the lines new to a block.
func (f *finisher) blocks() []addedBlock {
	var out []addedBlock
	put := map[string][]AddedLines{}
	for _, l := range f.add.Lines {
		k := strings.ToLower(l.Sheet)
		put[k] = append(put[k], l)
		s := f.now.sheet(l.Sheet)
		if s == nil || l.From < 2 {
			continue
		}
		// The runs of cells of the line before, each a block of its own.
		last := s.line(l.From - 1).last
		if l.Cols {
			last = s.final
		}
		for lo := 1; lo <= last; lo++ {
			if !f.there(s, l.Cols, l.From-1, lo) {
				continue
			}
			hi := lo
			for hi < last && f.there(s, l.Cols, l.From-1, hi+1) {
				hi++
			}
			out = append(out, addedBlock{sheet: s.name, cols: l.Cols, from: l.From, to: l.To, lo: lo, hi: hi, whole: true})
			lo = hi
		}
	}
	bySheet := map[string][]AddedCell{}
	var names []string
	for _, c := range f.add.Cells {
		k := strings.ToLower(c.Sheet)
		if bySheet[k] == nil {
			names = append(names, k)
		}
		bySheet[k] = append(bySheet[k], c)
	}
	sort.Strings(names)
	for _, k := range names {
		s := f.now.sheet(k)
		if s == nil || f.fresh[k] {
			continue
		}
		var fresh []AddedCell
		for _, c := range bySheet[k] {
			if slices.ContainsFunc(put[k], func(l AddedLines) bool {
				return l.Cols && c.Col >= l.From && c.Col <= l.To || !l.Cols && c.Row >= l.From && c.Row <= l.To
			}) {
				continue
			}
			if sheet, r, col, ok := f.add.Was(s.name, c.Row, c.Col); ok {
				if w := f.was.sheet(sheet); w != nil && !w.cell(r, col).blank() {
					continue
				}
			}
			fresh = append(fresh, c)
		}
		for _, r := range freshBlocks(s, fresh) {
			for r.R1 <= r.R2 && f.emptyRow(s, r) {
				r.R1++
			}
			if r.R1 > r.R2 {
				continue
			}
			if b, ok := f.beside(s, r); ok {
				f.overTotal(&b, s)
				out = append(out, b)
			}
		}
	}
	return out
}

// overTotal turns a total written anew below the one there was into the lines
// it made room for: the first of them stands where the total did.
func (f *finisher) overTotal(b *addedBlock, now *sheetLines) {
	// Where the total had blank cells, the block begins on its line.
	if was, m, ok := f.before(b, b.from); ok && !b.cols && b.from > 2 && b.to > b.from && ends(was, false, m, b.lo, b.hi) &&
		!ends(now, false, b.from, b.lo, b.hi) && ends(now, false, b.to, b.lo, b.hi) {
		b.to, b.over = b.to-1, true
		return
	}
	was, m, ok := f.before(b, b.from-1)
	if !ok || b.cols || b.from < 3 || !ends(was, false, m, b.lo, b.hi) || ends(now, false, b.from-1, b.lo, b.hi) || !ends(now, false, b.to, b.lo, b.hi) {
		return
	}
	b.from, b.to, b.over = b.from-1, b.to-1, true
}

// lookOver finds the look a total left on the line now in its place.
func (f *finisher) lookOver(b *addedBlock) {
	now := f.now.sheet(b.sheet)
	was, m, ok := f.before(b, b.from)
	if !ok || !b.clear(now, b.from-1) {
		return
	}
	left, lacks := false, false
	for p := b.lo; p <= b.hi; p++ {
		show := func(l *linesBook, s *sheetLines, line int) string {
			id := s.cell(line, p).style
			return l.x.face(id) + fmt.Sprint(l.x.lines(id))
		}
		total := show(f.was, was, m)
		if total == show(f.was, was, m-1) {
			continue
		}
		left = left || show(f.now, now, b.from) == total
		lacks = lacks || show(f.now, now, b.to+1) != total
	}
	if !left {
		return
	}
	u := &Unfinished{What: b.ref(b.from, b.from) + " still has the look of the total that stood there"}
	if lacks {
		u.What += ", which " + b.ref(b.to+1, b.to+1) + " lacks"
		u.Commands = append(u.Commands, []string{"copy", "", b.ref(b.from, b.from), b.ref(b.to+1, b.to+1), "--look"})
	}
	u.Commands = append(u.Commands, []string{"copy", "", b.ref(b.from-1, b.from-1), b.ref(b.from, b.to), "--look"})
	// The total's number format goes too, where nothing typed there has one.
	for p := b.lo; p <= b.hi; p++ {
		code := f.now.x.code(now.cell(b.from, p).style)
		if as := f.now.x.code(now.cell(b.from-1, p).style); code != "General" && code != as && code == f.was.x.code(was.cell(m, p).style) {
			c := *b
			c.lo, c.hi = p, p
			u.Commands = append(u.Commands, []string{"style", "", c.ref(b.from, b.from), "format=" + as})
		}
	}
	// What closed the block now closes it after the new lines.
	for p := b.lo; p <= b.hi && b.from > 3 && !blankLine(was, false, m-2, b.lo, b.hi); p++ {
		if last, inner := f.was.x.lines(was.cell(m-1, p).style)[1], f.was.x.lines(was.cell(m-2, p).style)[1]; lineWeight[last] > lineWeight[inner] {
			u.Commands = append(u.Commands, []string{"copy", "", b.ref(b.from-2, b.from-2), b.ref(b.from-1, b.to-1), "--borders"})
			break
		}
	}
	b.left = u
}

func (f *finisher) emptyRow(s *sheetLines, r grid.Range) bool {
	for c := r.C1; c <= r.C2; c++ {
		if !s.cell(r.R1, c).blank() {
			return false
		}
	}
	return true
}

func (f *finisher) there(s *sheetLines, cols bool, line, pos int) bool {
	c := at(s, cols, line, pos)
	return !c.blank() || !s.book.x.isPlain(c.style)
}

// freshBlocks joins cells into blocks: runs of a row (a cell left out in
// between is of it), and rows under each other that meet. A new row and a new
// column that cross are two: the column stands beside what was there.
func freshBlocks(s *sheetLines, cells []AddedCell) []grid.Range {
	sort.Slice(cells, func(i, j int) bool {
		a, b := cells[i], cells[j]
		return a.Row < b.Row || a.Row == b.Row && a.Col < b.Col
	})
	var out []grid.Range
	for i := 0; i < len(cells); {
		r := grid.Range{R1: cells[i].Row, C1: cells[i].Col, R2: cells[i].Row, C2: cells[i].Col}
		for i++; i < len(cells) && cells[i].Row == r.R1 && cells[i].Col <= r.C2+2; i++ {
			r.C2 = cells[i].Col
		}
		joined := false
		for j := len(out) - 1; j >= 0 && j >= len(out)-20; j-- {
			o := out[j]
			if o.R2 != r.R1-1 || o.C1 > r.C2 || r.C1 > o.C2 {
				continue
			}
			joined = true
			if r.C1 < o.C1 && !s.cell(o.R2, o.C1-1).blank() || r.C2 > o.C2 && !s.cell(o.R2, o.C2+1).blank() {
				out[j].R2 = r.R1
				if r.C1 < o.C1 {
					out = append(out, grid.Range{R1: r.R1, C1: r.C1, R2: r.R1, C2: o.C1 - 1})
				}
				if r.C2 > o.C2 {
					out = append(out, grid.Range{R1: r.R1, C1: o.C2 + 1, R2: r.R1, C2: r.C2})
				}
				break
			}
			// One under a row and a column that crossed is of the narrower.
			best := j
			for k := j - 1; k >= 0 && k >= j-20; k-- {
				if p := out[k]; p.R2 == r.R1-1 && p.C1 <= r.C1 && p.C2 >= r.C2 && p.Cols() < out[best].Cols() {
					best = k
				}
			}
			out[best] = out[best].Union(r)
			break
		}
		if !joined {
			out = append(out, r)
		}
	}
	return out
}

// run is the run of cells of a line a new block goes on, and how many of
// them hold something, all and beside the block.
func (f *finisher) run(s *sheetLines, cols bool, line, lo, hi int) (from, to, held, met int) {
	if cols {
		if c := f.columnRuns(s, line); c != nil && hi <= s.final {
			from, to = lo, hi
			if lo > 1 && c.first[lo-1] > 0 {
				from = int(c.first[lo-1])
			}
			if hi < s.final && c.last[hi+1] > 0 {
				to = int(c.last[hi+1])
			}
			return from, to, int(c.held[to] - c.held[from-1]), int(c.held[hi] - c.held[lo-1])
		}
	}
	from, to = lo, hi
	// The format of a whole column, or row, goes on past the cells there are.
	end := s.final
	if !cols {
		end = max(s.line(line).last, s.line(line-1).last, s.line(line+1).last)
	}
	for from > 1 && f.there(s, cols, line, from-1) {
		from--
	}
	for to < end && f.there(s, cols, line, to+1) {
		to++
	}
	for p := from; p <= to; p++ {
		if !at(s, cols, line, p).blank() {
			held++
			if p >= lo && p <= hi {
				met++
			}
		}
	}
	return
}

// columnRuns is where the runs of cells of a column begin and end, and how many hold
// something down to each row.
type columnRuns struct {
	asked             int
	first, last, held []int32 // by row; first and last are 0 where no cell is
}

// columnRuns gives the runs of a column many blocks ask for (a sort's), nil for the first
// few: one block needs its own run alone.
func (f *finisher) columnRuns(s *sheetLines, col int) *columnRuns {
	type key = struct {
		s   *sheetLines
		col int
	}
	if f.runs == nil {
		f.runs = map[key]*columnRuns{}
	}
	c := f.runs[key{s, col}]
	if c == nil {
		c = &columnRuns{}
		f.runs[key{s, col}] = c
	}
	if c.asked++; c.asked < 4 {
		return nil
	}
	if c.held != nil {
		return c
	}
	n := s.final
	c.first, c.last, c.held = make([]int32, n+2), make([]int32, n+2), make([]int32, n+2)
	for row := 1; row <= n; row++ {
		if c.held[row] = c.held[row-1]; !at(s, true, col, row).blank() {
			c.held[row]++
		}
		if f.there(s, true, col, row) {
			if c.first[row] = c.first[row-1]; c.first[row] == 0 {
				c.first[row] = int32(row)
			}
		}
	}
	for row := n; row >= 1; row-- {
		if c.first[row] > 0 {
			if c.last[row] = c.last[row+1]; c.last[row] == 0 {
				c.last[row] = int32(row)
			}
		}
	}
	return c
}

// beside tells which block new cells go on: the one above them, or the one
// left of them. They are most of a line of it, or they are something else (a
// source under a table, a remark beside it).
func (f *finisher) beside(s *sheetLines, r grid.Range) (addedBlock, bool) {
	fits := func(cols bool) (addedBlock, bool) {
		b := addedBlock{sheet: s.name, cols: cols, from: r.R1, to: r.R2, lo: r.C1, hi: r.C2}
		if cols {
			b.from, b.to, b.lo, b.hi = r.C1, r.C2, r.R1, r.R2
		}
		if b.from < 2 {
			return b, false
		}
		lo, hi, held, met := f.run(s, cols, b.from-1, b.lo, b.hi)
		if met == 0 || 2*met < held {
			return b, false
		}
		b.lo, b.hi = lo, hi
		return b, true
	}
	if b, ok := fits(false); ok || r.Rows() == 1 {
		return b, ok
	}
	return fits(true)
}

// endLabel is what a line that closes a block is called, and endStart what it
// begins with where a formula on it adds up: a supplier may be Total Energies.
var (
	endWord  = `(?i)^\s*(?:grand\s+)?(?:total|totals|totalt|sum|summa|subtotal|sub-total|average)`
	endLabel = regexp.MustCompile(endWord + `\s*(?:\d{4}\s*)?[:.]?\s*$|(?i)^\s*(?:source|sources|note|notes)\s*(?::|$)`)
	endStart = regexp.MustCompile(endWord + `\b`)
)

// ends tells whether a line closes a block: a total, or a label for one.
func ends(s *sheetLines, cols bool, line, lo, hi int) bool {
	label, start, sums, held := false, false, 0, 0
	for p := lo; p <= hi; p++ {
		c := at(s, cols, line, p)
		if c.blank() {
			continue
		}
		if held == 0 && c.kind == grid.Text && c.formula == "" {
			label, start = endLabel.MatchString(c.text), endStart.MatchString(c.text)
		}
		held++
		if c.sums(cols, line) {
			sums++
		}
	}
	return label || sums > 0 && (start || 2*sums >= held-1)
}

// textAlone tells whether a line holds text and nothing else.
func textAlone(s *sheetLines, cols bool, line, lo, hi int) bool {
	held := false
	for p := lo; p <= hi; p++ {
		c := at(s, cols, line, p)
		if c.formula != "" || c.kind == grid.Number || c.kind == grid.Bool {
			return false
		}
		held = held || !c.blank()
	}
	return held
}

func blankLine(s *sheetLines, cols bool, line, lo, hi int) bool {
	for p := lo; p <= hi; p++ {
		if !at(s, cols, line, p).blank() {
			return false
		}
	}
	return true
}

// body is what a line's look is without what only its place gives it.
func (l *linesBook) alike(s *sheetLines, cols bool, a, b, lo, hi int, format bool) bool {
	n, same := 0, 0
	for p := lo; p <= hi; p++ {
		x, y := at(s, cols, a, p).style, at(s, cols, b, p).style
		n++
		if x == y || l.x.faceKey(x) == l.x.faceKey(y) || !format && l.x.face(x) == l.x.face(y) {
			same++
		}
	}
	return n > 0 && same == n
}

// lineRef is a reference to lines of a block: whole rows or columns, or the
// cells of the block.
func (b *addedBlock) ref(from, to int) string {
	r := grid.Range{R1: from, R2: to, C1: b.lo, C2: b.hi}
	if b.cols {
		r = grid.Range{R1: b.lo, R2: b.hi, C1: from, C2: to}
	}
	return grid.QuoteSheet(b.sheet) + "!" + r.String()
}

func (b *addedBlock) cell(line, pos int) (row, col int) {
	if b.cols {
		return pos, line
	}
	return line, pos
}

func (b *addedBlock) name(line int) string {
	if b.cols {
		return "column " + grid.ColName(line)
	}
	return "row " + strconv.Itoa(line)
}

// label names the new lines: Sheet!7 or Sheet!F, or the cells written.
func (b *addedBlock) label() string {
	if !b.whole {
		return b.ref(b.from, b.to)
	}
	one := strconv.Itoa
	if b.cols {
		one = grid.ColName
	}
	out := grid.QuoteSheet(b.sheet) + "!" + one(b.from)
	if b.to > b.from {
		out += ":" + one(b.to)
	}
	return out
}

// clear narrows a block to its longest stretch with no merged cells from a
// line on: a look copied over a title merged across, or a label merged down,
// would cut through it or merge the new cells.
func (b *addedBlock) clear(s *sheetLines, from int) bool {
	in := make([]bool, b.hi-b.lo+1)
	for _, m := range s.merged() {
		l1, l2, p1, p2 := m.R1, m.R2, m.C1, m.C2
		if b.cols {
			l1, l2, p1, p2 = p1, p2, l1, l2
		}
		if l2 < from || l1 > b.to {
			continue
		}
		for p := max(p1, b.lo); p <= min(p2, b.hi); p++ {
			in[p-b.lo] = true
		}
	}
	lo, best, at := b.lo, 0, 0
	for i, merged := range append(in, true) {
		if !merged {
			continue
		}
		if i-at > best {
			lo, best = b.lo+at, i-at
		}
		at = i + 1
	}
	b.lo, b.hi = lo, lo+best-1
	return best > 0
}

// look compares the new lines with the ones they go on.
func (f *finisher) look(b *addedBlock) {
	now := f.now.sheet(b.sheet)
	was, m, ok := f.before(b, b.from-1)
	if !ok || now == nil {
		return
	}
	model := b.from - 1
	if blankLine(was, b.cols, m, b.lo, b.hi) {
		return
	}
	next := m + 1 // the line after the block's last, as it was
	prev := m - 1
	hasPrev := prev >= 1 && !blankLine(was, b.cols, prev, b.lo, b.hi)
	alike := hasPrev && f.was.alike(was, b.cols, m, prev, b.lo, b.hi, false)
	// A header is text that looks like nothing above it; the last line of a
	// list of text has others like each other above.
	list := hasPrev && prev > 1 && !blankLine(was, b.cols, prev-1, b.lo, b.hi) && textAlone(was, b.cols, prev, b.lo, b.hi) && f.was.alike(was, b.cols, prev, prev-1, b.lo, b.hi, false)
	head := textAlone(was, b.cols, m, b.lo, b.hi) && !alike && !list && !b.cols
	if head || ends(was, b.cols, m, b.lo, b.hi) && !b.cols {
		return
	}
	endsNew := ends(now, b.cols, b.to, b.lo, b.hi)
	if endsNew && !b.cols {
		return
	}
	if b.whole && blankLine(was, b.cols, next, b.lo, b.hi) && blankLine(now, b.cols, b.to, b.lo, b.hi) {
		return // a space after the block
	}
	if !b.clear(now, b.from-3) {
		return
	}
	n := b.to - b.from + 1
	period := f.period(was, b, m)
	if period > 2 && !b.clear(now, b.from-period) {
		return
	}
	if !b.whole && b.cols && period == 0 {
		// A column takes the look of the one it is like.
		model = f.columnLike(b, now)
		if model == 0 {
			return
		}
		if model < b.from-3 && !b.clear(now, model) {
			return
		}
		if s, k, ok := f.before(b, model); ok && s.name == was.name {
			m = k
		}
	}
	// What each new line should show, by the line of the file before it is
	// like.
	like := func(i int) int {
		if period > 0 {
			return m - period + 1 + i%period
		}
		return m
	}
	last := b.from - 1 // where the new lines join on, in both files
	_, wasLast, _ := f.before(b, last)
	type gaps struct{ look, first, last, sides, between, heavy int }
	own := map[int]bool{} // the cells across with a look of their own, which stays
	var g gaps
	shown := 0
	// Of many lines, one like another before it is not looked at again.
	seen, above := map[string]bool{}, ""
	for i := 0; i < n; i++ {
		line := b.from + i
		if n > 50 {
			var k strings.Builder
			for p := b.lo; p <= b.hi; p++ {
				c := at(now, b.cols, line, p)
				fmt.Fprint(&k, c.style, c.blank(), ";")
			}
			key := above + "|" + k.String()
			if period > 0 {
				key += strconv.Itoa(i % period)
			}
			above = k.String()
			if i > 0 && i < n-2 && seen[key] {
				continue
			}
			seen[key] = true
		}
		for p := b.lo; p <= b.hi; p++ {
			c := at(now, b.cols, line, p)
			w := at(was, b.cols, like(i), p)
			if !b.whole && c.blank() && w.blank() {
				continue
			}
			shown++
			cs, ws := f.now.sides(b.cols, c.style), f.was.sides(b.cols, w.style)
			if f.now.x.face(c.style) == f.now.x.face(0) && f.was.x.face(w.style) != f.was.x.face(0) {
				g.look++
			} else if face := f.now.x.face(c.style); face != f.now.x.face(0) && face != f.was.x.face(w.style) && b.lo < b.hi {
				own[p] = true
			}
			// Low and high of the line, where the cell next to it may
			// draw them too.
			for k, step := range [2]int{-1, 1} {
				want, got := ws[2+k], cs[2+k]
				if p+step >= 1 {
					want = heavier(want, f.was.sides(b.cols, at(was, b.cols, like(i), p+step).style)[3-k])
					got = heavier(got, f.now.sides(b.cols, at(now, b.cols, line, p+step).style)[3-k])
				}
				if want != "" && got == "" {
					g.sides++
				}
			}
			edge := func(l *linesBook, s *sheetLines, line int) string { // after a line
				return heavier(l.sides(b.cols, at(s, b.cols, line, p).style)[1], l.sides(b.cols, at(s, b.cols, line+1, p).style)[0])
			}
			closing := edge(f.was, was, wasLast) // what closed the block
			inner := closing
			if period > 0 {
				inner = edge(f.was, was, like(i))
			} else if hasPrev && (alike || b.cols) {
				inner = edge(f.was, was, wasLast-1)
			}
			if i == n-1 {
				want := closing
				if period > 0 {
					want = heavier(inner, "")
				}
				if got := edge(f.now, now, line); want != "" && got == "" {
					g.last++
				} else if lineWeight[want] > lineWeight[got] && (period > 0 || f.sameLine(was, now, b, wasLast, last, p)) {
					g.last++
				} else if period == 0 && alike && !b.cols && cs[1] == "" && ws[1] != "" && ws[1] == f.was.sides(b.cols, at(was, b.cols, wasLast-1, p).style)[1] && lineWeight[got] > lineWeight[ws[1]] {
					// Every row has the line, this one not: a total's own heavier
					// line hides it, until a row comes in between.
					g.last++
				}
			} else if got := edge(f.now, now, line); inner != "" && got == "" {
				g.first++
			} else if period > 0 && lineWeight[inner] > lineWeight[got] {
				g.last++
			} else if period > 0 && lineWeight[inner] < lineWeight[got] {
				g.heavy++
			}
			if i == 0 && period == 0 {
				got := edge(f.now, now, last)
				switch {
				case inner != "" && got == "":
					g.first++
				case got == closing && lineWeight[got] > lineWeight[inner]:
					g.between++
				}
			}
		}
	}
	if shown == 0 {
		return
	}
	same := g == gaps{}
	if same || g.look+g.first+g.last+g.sides == 0 && g.between > 0 && !b.whole && f.now.sides(b.cols, at(now, b.cols, b.from, b.lo).style) != (lineSides{}) {
		return
	}
	of := b.name(model)
	if period > 0 {
		of = "the " + map[bool]string{true: "columns", false: "rows"}[b.cols] + " before it"
	}
	var lacks []string
	if g.look > 0 {
		lacks = append(lacks, "the look")
	}
	names := [2]string{"top", "bottom"}
	if b.cols {
		names = [2]string{"left", "right"}
	}
	switch {
	case g.sides > 0 && g.first+g.last > 0, g.look > 0 && g.sides+g.first+g.last > 0:
		lacks = append(lacks, "the borders")
	case g.sides > 0:
		lacks = append(lacks, "the "+map[bool]string{true: "top and bottom", false: "side"}[b.cols]+" borders")
	case g.last > 0:
		lacks = append(lacks, "the "+names[1]+" border")
	case g.first > 0:
		lacks = append(lacks, "the "+names[0]+" border")
	}
	what := ""
	if len(lacks) == 0 && g.heavy > 0 {
		what = fmt.Sprintf("%s has a heavier line where %s have a light one", b.label(), of)
	} else if len(lacks) > 0 {
		what = fmt.Sprintf("%s lacks %s of %s", b.label(), strings.Join(lacks, " and "), of)
	} else {
		what = fmt.Sprintf("the line that closed the block still stands between %s and %s", b.name(b.from-1), b.name(b.from))
	}
	b.left = &Unfinished{What: what}
	add := func(c []string) { b.left.Commands = append(b.left.Commands, c) }
	// What is copied is what is lacking: the borders, or the look with them.
	flag := "--borders"
	if g.look > 0 {
		flag = "--look"
	}
	// Cells with a look of their own are left out of it.
	put := func(from1, from2, to1, to2 int, flag string) {
		for lo := b.lo; lo <= b.hi; lo++ {
			if flag == "--look" && own[lo] {
				continue
			}
			part := *b
			part.lo, part.hi = lo, lo
			for part.hi < b.hi && !(flag == "--look" && own[part.hi+1]) {
				part.hi++
			}
			lo = part.hi
			add([]string{"copy", "", part.ref(from1, from2), part.ref(to1, to2), flag})
		}
	}
	switch {
	case period > 0:
		for i := 0; i < n; i += period {
			k := min(period, n-i)
			put(b.from-period, b.from-period+k-1, b.from+i, b.from+i+k-1, flag)
		}
	case g.between > 0 && n == 1 && model == b.from-1 && f.was.alike(was, b.cols, m, prev, b.lo, b.hi, true):
		// Each takes the place of the one before it.
		put(model-1, model, model, model+1, flag)
	case g.between > 0:
		put(model, model, b.from, b.to, flag)
		if model != b.from-1 {
			put(b.from-1, b.from-1, b.to, b.to, "--borders")
		}
		put(b.from-2, b.from-2, b.from-1, b.to-1, "--borders")
	default:
		put(model, model, b.from, b.to, flag)
	}
	if flag == "--look" && period == 0 && (model != b.from-1 || !b.whole && b.cols) {
		if code := f.codeOf(b, now); code != "" && code != f.codeAt(b, now, model) && (code != "General" || f.divides(b, now)) {
			lo := b.lo
			for lo < b.hi && at(now, b.cols, b.from, lo).kind != grid.Number && at(now, b.cols, b.from, lo).formula == "" {
				lo++
			}
			x := *b
			x.lo = lo
			add([]string{"style", "", x.ref(b.from, b.to), "format=" + code})
		}
	}
}

// sameLine tells whether what closed a block still does so on the line it
// was on.
func (f *finisher) sameLine(was, now *sheetLines, b *addedBlock, wasLine, line, p int) bool {
	return f.was.sides(b.cols, at(was, b.cols, wasLine, p).style)[1] == f.now.sides(b.cols, at(now, b.cols, line, p).style)[1] && f.was.sides(b.cols, at(was, b.cols, wasLine, p).style)[1] != ""
}

// says tells which line the ones put in took their look from: all of it, or
// all but the borders the line after them has not, which Excel leaves out.
func (f *finisher) says(b *addedBlock) {
	now := f.now.sheet(b.sheet)
	whole, plain := true, true
	for p := b.lo; p <= b.hi; p++ {
		x, y := at(now, b.cols, b.from-1, p).style, at(now, b.cols, b.from, p).style
		plain = plain && f.now.x.isPlain(y)
		if f.now.x.faceKey(x) != f.now.x.faceKey(y) {
			return // it has a look of its own
		}
		whole = whole && f.now.x.key(x) == f.now.x.key(y)
	}
	if plain || !b.cols && textAlone(now, false, b.from-1, b.lo, b.hi) && !textAlone(now, false, b.to+1, b.lo, b.hi) {
		return // the report names a row that took a header's look
	}
	less := ""
	if !whole {
		less = " but for the borders its neighbours do not share"
	}
	line := fmt.Sprintf("%s took the look of %s%s, as Excel does", b.label(), b.name(b.from-1), less)
	if !slices.Contains(f.Took, line) {
		f.Took = append(f.Took, line)
	}
}

// codeOf is the number format most figures of the new lines show, "" for none
// of their own; codeAt of one line.
func (f *finisher) codeOf(b *addedBlock, s *sheetLines) string { return f.codeAt(b, s, b.from) }

// divides tells whether the new lines' formulas give another unit than what
// they read (a share, a price each).
func (f *finisher) divides(b *addedBlock, s *sheetLines) bool {
	for p := b.lo; p <= b.hi; p++ {
		if c := at(s, b.cols, b.from, p); c.formula != "" {
			return strings.Contains(c.formula, "/")
		}
	}
	return true
}

func (f *finisher) codeAt(b *addedBlock, s *sheetLines, line int) string {
	n, best := map[string]int{}, ""
	for p := b.lo; p <= b.hi; p++ {
		c := at(s, b.cols, line, p)
		if c.kind != grid.Number && c.formula == "" {
			continue
		}
		k := f.now.x.code(c.style)
		if n[k]++; best == "" || n[k] > n[best] {
			best = k
		}
	}
	return best
}

// columnLike is the column whose look new ones beside a block should have:
// the one their formulas read, or the nearest that shows its figures as they
// do; else the one next to them.
func (f *finisher) columnLike(b *addedBlock, s *sheetLines) int {
	code := f.codeOf(b, s)
	if code == "General" {
		for p := b.lo; p <= b.hi; p++ {
			c := s.cell(p, b.from)
			if c.formula == "" || strings.ContainsAny(c.formula, "/") {
				continue
			}
			for _, r := range formula.Refs(c.formula) {
				if r.Sheet == "" && r.Range.C1 == r.Range.C2 && r.Range.C1 < b.from && r.Range.C1 >= b.from-20 && r.Range.R1 == p && !blankLine(s, true, r.Range.C1, b.lo, b.hi) {
					return r.Range.C1
				}
			}
			break
		}
	}
	for c := b.from - 1; c >= max(1, b.from-8); c-- {
		if !blankLine(s, true, c, b.lo, b.hi) && f.codeAt(b, s, c) == code {
			return c
		}
	}
	return b.from - 1
}

// period is how many lines the look of a block goes round in, over the lines
// up to m (days in weeks, each week opened or closed by a heavier line): 0 when it
// does not.
func (f *finisher) period(s *sheetLines, b *addedBlock, m int) int {
	if p := f.rounds(s, b, m, false); p > 0 {
		return p
	}
	return f.rounds(s, b, m, true)
}

// rounds is period by each line's own look and what follows it, or with
// opens, by the line drawn before it too: a week may open with the heavier
// line, whichever of the two cells has it.
func (f *finisher) rounds(s *sheetLines, b *addedBlock, m int, opens bool) int {
	sig := map[int]string{}
	of := func(line int) string {
		if k, ok := sig[line]; ok {
			return k
		}
		var k strings.Builder
		if line < 1 || blankLine(s, b.cols, line, b.lo, b.hi) {
			sig[line] = "none " + strconv.Itoa(line)
			return sig[line]
		}
		for p := b.lo; p <= b.hi && p < b.lo+60; p++ {
			st := at(s, b.cols, line, p).style
			sd := f.was.sides(b.cols, st)
			if opens {
				open := sd[0]
				if line > 1 {
					open = heavier(open, f.was.sides(b.cols, at(s, b.cols, line-1, p).style)[1])
				}
				k.WriteString(open + "|")
			}
			k.WriteString(f.was.x.face(st) + "|" + sd[1] + "|" + sd[2] + "|" + sd[3] + ";")
		}
		sig[line] = k.String()
		return sig[line]
	}
	if !opens && of(m) == of(m-1) && of(m) == of(m-2) {
		return 0
	}
	for p := 2; p <= 31; p++ {
		round := true
		for i := 0; i < p && round; i++ {
			round = of(m-i) == of(m-i-p)
		}
		if !round {
			continue
		}
		for i := 1; i < p; i++ {
			if of(m-i) != of(m) {
				return p
			}
		}
		// All alike so far back: a week that opens with its heavier line
		// ends on days that are.
	}
	return 0
}

// rules finds the conditional formats and validations that end on the line
// before the new ones.
func (f *finisher) rules(b *addedBlock) {
	now := f.now.sheet(b.sheet)
	if now == nil || ends(now, b.cols, b.from, b.lo, b.hi) || b.from < 3 {
		return
	}
	if ends(now, b.cols, b.from-1, b.lo, b.hi) {
		return
	}
	type rule struct {
		word string
		on   func(line, p int) bool
		cond bool
		bad  bool // Excel cannot load it, and sheets saves no more of it
	}
	var rs []rule
	for _, fe := range f.fs {
		if fe.Kind != FeatureCond && fe.Kind != FeatureValidation || !strings.EqualFold(fe.Sheet, b.sheet) || strings.Contains(fe.Rule, "MOD(ROW()") {
			continue
		}
		areas := sqrefRanges(fe.Where)
		bad := slices.ContainsFunc(strings.Split(fe.Rule, "|"), func(x string) bool { return formula.Loadable(formula.ToFile(x)) != nil })
		r := rule{bad: bad, cond: fe.Kind == FeatureCond, on: func(line, p int) bool {
			row, col := b.cell(line, p)
			return slices.ContainsFunc(areas, func(r grid.Range) bool { return r.Contains(row, col) })
		}}
		switch {
		case r.cond && fe.Type == "dataBar":
			r.word = "data bars"
		case r.cond && (fe.Type == "colorScale" || fe.Type == "iconSet"):
			r.word = fe.What
		case r.cond:
			r.word = "conditional format"
		case fe.Type == "list":
			r.word = "dropdown"
		default:
			r.word = "check on what is typed"
		}
		rs = append(rs, r)
	}
	// Where a new cell has a check of its own, it keeps it.
	checked := func(p int) bool {
		return slices.ContainsFunc(rs, func(r rule) bool { return !r.cond && r.on(b.from, p) })
	}
	ends := func(r rule, p int) bool { // on the line before, and not on this one
		return r.on(b.from-1, p) && !r.on(b.from, p) && (r.cond || !checked(p))
	}
	var says []string
	any, last, first := false, false, false
	for _, r := range rs {
		for p := b.lo; p <= b.hi; p++ {
			if !ends(r, p) {
				first = first || r.on(b.from-2, p) && !r.on(b.from-1, p) && !r.on(b.from, p)
				continue
			}
			if !r.on(b.from-2, p) {
				last = true // the last line's alone (its highest, say): not the list's
				continue
			}
			any = any || !at(now, b.cols, b.from, p).blank()
			if !slices.Contains(says, r.word) {
				says = append(says, r.word)
			}
		}
	}
	if !any {
		return
	}
	words, model := strings.Join(says, " and "), b.from-1
	if last {
		if model = b.from - 2; first {
			f.Check = append(f.Check, fmt.Sprintf("%s is outside the %s of %s, which has rules of its own too: no one line has the list's alone to copy", b.label(), words, b.name(b.from-1)))
			return
		}
	}
	for p := b.lo; p <= b.hi; p++ {
		if slices.ContainsFunc(rs, func(r rule) bool { return r.bad && r.on(model, p) }) {
			f.Check = append(f.Check, fmt.Sprintf("%s is outside the %s of %s, which Excel cannot load as it stands", b.label(), words, b.name(b.from-1)))
			return
		}
	}
	from, to := b.ref(model, model), b.ref(b.from, b.to)
	if b.left == nil {
		b.left = &Unfinished{What: fmt.Sprintf("%s is outside the %s of %s", b.label(), words, b.name(b.from-1))}
	} else {
		b.left.What += ", and its " + words
		for i, c := range b.left.Commands {
			if c[0] == "copy" && c[2] == from && c[3] == to {
				b.left.Commands[i] = append(c, "--rules")
				return
			}
		}
	}
	b.left.Commands = append(b.left.Commands, []string{"copy", "", from, to, "--rules"})
}

// span gives a range by lines and places across them.
func (b *addedBlock) span(r grid.Range) (from, to, lo, hi int) {
	if b.cols {
		return r.C1, r.C2, r.R1, r.R2
	}
	return r.R1, r.R2, r.C1, r.C2
}

func (l *linesBook) names() []string {
	var out []string
	for n := range l.parts {
		out = append(out, n)
	}
	sort.Strings(out)
	return out
}

// codes finds numbers written into a column of codes kept as text (4.1, 4.2,
// 007), which Excel does not take for the text beside them.
func (f *finisher) codes() {
	// A run written down a column stands beside the same cells, all of it.
	all := slices.Clone(f.add.Cells)
	slices.SortFunc(all, func(a, b AddedCell) int {
		return cmp.Or(cmp.Compare(a.Sheet, b.Sheet), cmp.Compare(a.Col, b.Col), cmp.Compare(a.Row, b.Row))
	})
	var cs []AddedCell
	for i := 0; i < len(all); {
		n := i + 1
		for n < len(all) && all[n].Sheet == all[i].Sheet && all[n].Col == all[i].Col && all[n].Row == all[n-1].Row+1 {
			n++
		}
		run := all[i:n]
		i = n
		s := f.now.sheet(run[0].Sheet)
		if s == nil || !f.amongCodes(s, run[0], run[len(run)-1]) {
			continue
		}
		for _, c := range run {
			if v := s.cell(c.Row, c.Col); v.kind == grid.Number && v.formula == "" {
				cs = append(cs, c)
			}
		}
	}
	if len(cs) > 0 {
		sort.Slice(cs, func(i, j int) bool {
			a, b := cs[i], cs[j]
			return a.Sheet < b.Sheet || a.Sheet == b.Sheet && (a.Col < b.Col || a.Col == b.Col && a.Row < b.Row)
		})
		cmd, known := []string{"set", ""}, true
		var where []string
		for i, c := range cs {
			at := grid.FormatRef(c.Sheet, grid.Range{R1: c.Row, C1: c.Col, R2: c.Row, C2: c.Col})
			if i < 5 {
				where = append(where, at)
			}
			if i < codesListed {
				n := f.now.sheet(c.Sheet).cell(c.Row, c.Col).num
				typed, ok := f.add.Typed(c.Sheet, c.Row, c.Col, n)
				known = known && ok
				if typed == "" {
					typed = num(n)
				}
				cmd = append(cmd, at, typed)
			}
		}
		more, are := "", "is a number"
		if len(cs) > 5 {
			more = fmt.Sprintf(" and %d more", len(cs)-5)
		}
		if len(cs) > 1 {
			are = "are numbers"
		}
		rest := ""
		if len(cs) > codesListed {
			rest = fmt.Sprintf("; write them again with --raw, or these %d", codesListed)
		}
		what := fmt.Sprintf("%s%s %s, among codes kept as text, which look-ups do not take for the same", strings.Join(where, ", "), more, are)
		if !known {
			f.Check = append(f.Check, what+": write them again with --raw, as they were typed (2.5 or 2.50)")
			return
		}
		f.give(Unfinished{What: what + rest, Commands: [][]string{append(cmd, "--raw")}})
	}
}

// amongCodes tells whether the cells above and below a run of a column are
// codes kept as text.
func (f *finisher) amongCodes(s *sheetLines, first, last AddedCell) bool {
	texts, others := 0, 0
	for _, step := range []int{-1, 1} {
		from := first
		if step > 0 {
			from = last
		}
		blanks := 0
		for r, n := from.Row+step, 0; r >= 1 && r <= s.final && n < 5 && blanks < 3 && texts+others < 5; r += step {
			if f.cells[strings.ToLower(from.Sheet)][[2]int{r, from.Col}] {
				continue
			}
			x := s.cell(r, from.Col)
			switch {
			case x.blank():
				blanks++
				continue
			case x.kind == grid.Text && x.formula == "" && textCode.MatchString(x.text):
				texts++
			case x.kind == grid.Text && x.formula == "" && step < 0 && n > 0:
				n = 5 // the header
				continue
			default:
				others++
			}
			n++
		}
	}
	return texts >= 3 && others == 0
}

// codesListed is how many codes one command writes again.
const codesListed = 40

var textCode = regexp.MustCompile(`^\s*\d[\d.\-/]*\s*$`)

var plainRef = regexp.MustCompile(`^'([\pL\pN][\pL\pN _.&()+#-]*)'!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)$`)

// OutlinedAbove tells whether a row's cells are closed by a heavier line above
// than below, as the first row of an outlined block is.
func (l *Lines) OutlinedAbove(sheet string, row int) bool {
	if l.err != nil {
		return false
	}
	s := l.sheet(sheet)
	if s == nil {
		return false
	}
	for _, col := range s.line(row).cols {
		if d := l.x.lines(s.cell(row, col).style); lineWeight[d[0]] > lineWeight[d[1]] && !s.cell(row, col).blank() && !s.cell(row+1, col).blank() {
			return true
		}
	}
	return false
}

// OwnCodes are the cells of a row whose number format is one of their own,
// unlike those of another row: a run of them by the format the other row has.
func (l *Lines) OwnCodes(sheet string, row, like int) (cells []grid.Range, codes []string) {
	if l.err != nil || l.sheet(sheet) == nil {
		return nil, nil
	}
	s := l.sheet(sheet)
	for _, col := range s.line(like).cols {
		own, as := l.x.code(s.cell(row, col).style), l.x.code(s.cell(like, col).style)
		if own == "General" || own == as {
			continue
		}
		if n := len(cells) - 1; n >= 0 && cells[n].C2 == col-1 && codes[n] == as {
			cells[n].C2 = col
			continue
		}
		cells, codes = append(cells, grid.Range{R1: row, C1: col, R2: row, C2: col}), append(codes, as)
	}
	return cells, codes
}

// RulesOnly are the kinds of rules that the lines from a row down have, and a
// row above them has not: "dropdown", "conditional format". ok is false where
// the first of them has one of its own.
func RulesOnly(features []Feature, sheet string, row, below int) (says []string, ok bool) {
	ok = true
	for _, fe := range features {
		if fe.Kind != FeatureCond && fe.Kind != FeatureValidation || !strings.EqualFold(fe.Sheet, sheet) {
			continue
		}
		areas := sqrefRanges(fe.Where)
		on := func(row, col int) bool {
			return slices.ContainsFunc(areas, func(r grid.Range) bool { return r.Contains(row, col) })
		}
		for _, r := range areas {
			if !on(below, r.C1) || on(row, r.C1) {
				continue
			}
			ok = ok && on(below+1, r.C1)
			word := "conditional format"
			switch {
			case fe.Kind == FeatureValidation && fe.Type == "list":
				word = "dropdown"
			case fe.Kind == FeatureValidation:
				word = "check on what is typed"
			}
			if !slices.Contains(says, word) {
				says = append(says, word)
			}
		}
	}
	return says, ok
}

// Close lets go of what the workbook holds.
func (l *Lines) Close() {
	if l.err == nil {
		l.close()
	}
}

// Line is an unfinished thing as printed, for the file as the command named
// it.
func (u Unfinished) Line(path string) string { return u.What + ": " + u.Command(path) }

// Command is what finishes it, as one line for a shell.
func (u Unfinished) Command(path string) string {
	var cs []string
	for _, c := range u.Commands {
		c = slices.Clone(c)
		for i, w := range c {
			if w == "" {
				c[i] = path
				break
			}
		}
		for i, w := range c {
			// 'Two words'!A1 is 'Two words!A1' to a shell, not
			// ''\''Two words'\''!A1'.
			c[i] = plainRef.ReplaceAllString(w, "$1!$2")
		}
		cs = append(cs, "sheets "+words.Join(c))
	}
	return strings.Join(cs, " && ")
}
