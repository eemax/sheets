package xlsx

import (
	"bytes"
	"math"
	"slices"
	"sync"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
)

// A large workbook is unpacked and read in a tenth of a second or a few, and its
// first rows are there long before. early is a file while it is read (State.BeginReading):
// what of it is there. It is told by the one reading there is (parse), and gives
// nothing that reading could still change: a formula whose result is to be
// worked out, or doubted, waits for all of the workbook.
type early struct {
	mu   sync.Mutex
	more sync.Cond

	book   *grid.Workbook // its sheets without cells; nil until they are known
	stale  bool           // the results the file holds stand only where stamp says
	said   bool           // by stamp
	stamp  *stamp
	sheets map[string]*earlySheet
	done   bool // all is read, or it failed
}

// earlySheet is a sheet while it is read.
type earlySheet struct {
	in     *early
	name   string
	part   string
	pieces []*rowsRead // those read, with all before them
	wait   map[int]*rowsRead
	ended  *sightPart // once all of its part is read
}

func newEarly() *early {
	e := &early{sheets: map[string]*earlySheet{}}
	e.more.L = &e.mu
	return e
}

func (e *early) sheet(sh *grid.Sheet, part string) *earlySheet {
	if e == nil {
		return nil
	}
	s := &earlySheet{in: e, name: sh.Name, part: part, wait: map[int]*rowsRead{}}
	if e.sheets[sh.Name] == nil { // of two the first, as ever
		e.sheets[sh.Name] = s
	}
	return s
}

// find gives a sheet by the name asked for, as the workbook does once it is read; nil
// where there is none. book is known, and mu held.
func (e *early) find(name string) *earlySheet {
	if sh := e.book.Sheet(name); sh != nil {
		return e.sheets[sh.Name]
	}
	return nil
}

// named says which sheets there are, before any is read.
func (e *early) named(wb *grid.Workbook, names []*grid.Sheet, stale bool) {
	if e == nil {
		return
	}
	book := &grid.Workbook{Format: wb.Format, Formats: slices.Clone(wb.Formats), Date1904: wb.Date1904}
	for _, s := range names {
		one := grid.NewSheet(s.Name)
		one.Hidden = s.Hidden
		book.Sheets = append(book.Sheets, one)
	}
	e.mu.Lock()
	defer e.mu.Unlock()
	e.book, e.stale = book, stale
	e.more.Broadcast()
}

// judged says which results of a file that says to work them out anew stand all the
// same; nil: none.
func (e *early) judged(s *stamp) {
	if e == nil {
		return
	}
	e.mu.Lock()
	defer e.mu.Unlock()
	e.said, e.stamp = true, s
}

// end says that the reading is over.
func (e *early) end() {
	if e == nil {
		return
	}
	e.mu.Lock()
	defer e.mu.Unlock()
	e.done = true
	e.more.Broadcast()
}

// read says that piece n of a sheet is read.
func (s *earlySheet) read(n int, rd *rowsRead) {
	if s == nil {
		return
	}
	s.in.mu.Lock()
	defer s.in.mu.Unlock()
	s.wait[n] = rd
	for next := s.wait[len(s.pieces)]; next != nil; next = s.wait[len(s.pieces)] {
		delete(s.wait, len(s.pieces))
		s.pieces = append(s.pieces, next)
	}
	s.in.more.Broadcast()
}

// given tells whether any row of the sheet may have been told of.
func (s *earlySheet) given() bool {
	if s == nil {
		return false
	}
	s.in.mu.Lock()
	defer s.in.mu.Unlock()
	return len(s.pieces) > 0
}

func (s *earlySheet) whole(p *sightPart) {
	if s == nil {
		return
	}
	s.in.mu.Lock()
	defer s.in.mu.Unlock()
	s.ended = p
	s.in.more.Broadcast()
}

// upTo is the last row of those read.
func (s *earlySheet) upTo() int {
	if n := len(s.pieces); n > 0 {
		return s.pieces[n-1].to
	}
	return 0
}

// row gives the cells of a row that was read.
func (s *earlySheet) row(row int) []grid.Cell {
	i, _ := slices.BinarySearchFunc(s.pieces, row, func(p *rowsRead, row int) int { return p.to - row })
	return s.pieces[i].cells.Row(row - s.pieces[i].base)
}

// BeginReading has a file read beside: Names, EarlyRow and EarlySight give what is there
// before all is; Grid waits for all, and says what was wrong.
func (st *State) BeginReading() {
	st.early.Store(newEarly())
	fault.Go("reading a workbook", func() { _, _ = st.Grid() }, func(f *fault.Fault) {
		st.gridMu.Lock()
		defer st.gridMu.Unlock()
		if st.grid == nil && st.gridErr == nil {
			st.gridErr = f
			st.broken.Store(true)
		}
		st.early.Load().end()
		st.early.Store(nil)
	})
}

// Broken tells whether the file was found to be at fault.
func (st *State) Broken() bool { return st.broken.Load() }

// Names waits for the names of a workbook's sheets.
func (st *State) Names() ([]string, error) {
	if e := st.early.Load(); e != nil {
		e.mu.Lock()
		defer e.mu.Unlock()
		for e.book == nil && !e.done {
			e.more.Wait()
		}
		if e.book != nil {
			return e.book.SheetNames(), nil
		}
	}
	wb, err := st.Grid()
	if err != nil {
		return nil, err
	}
	return wb.SheetNames(), nil
}

// EarlyEnd is the last row of a sheet that holds something, where that is known before
// all of the workbook is read, else math.MaxInt; 0 for a sheet there is not.
func (st *State) EarlyEnd(sheet string) int {
	e := st.early.Load()
	if e == nil {
		return math.MaxInt
	}
	e.mu.Lock()
	defer e.mu.Unlock()
	if e.done || e.book == nil {
		return math.MaxInt
	}
	s := e.find(sheet)
	if s == nil {
		return 0
	}
	if s.upTo() < grid.MaxRows {
		return math.MaxInt
	}
	for _, p := range slices.Backward(s.pieces) {
		if n := p.cells.Rows(); n > 0 {
			return p.base + n
		}
	}
	return 0
}

// EarlyRow gives the cells of a row, and the workbook their formats are of; none for a
// sheet there is not. ok is false once all of the workbook is read: Grid has
// the row then. With wait, it waits for one or the other; without, known tells whether
// the row is there.
func (st *State) EarlyRow(sheet string, row int, wait bool) (wb *grid.Workbook, name string, cells []grid.Cell, known, ok bool) {
	e := st.early.Load()
	if e == nil {
		return nil, "", nil, true, false
	}
	e.mu.Lock()
	defer e.mu.Unlock()
	for !e.done {
		if e.book != nil {
			s := e.find(sheet)
			if s == nil {
				return e.book, "", nil, true, true
			}
			if row <= s.upTo() {
				return e.book, s.name, s.row(row), true, true
			}
		}
		if !wait {
			return nil, "", nil, false, false
		}
		e.more.Wait()
	}
	return nil, "", nil, true, false
}

// EarlyValue tells whether what a cell EarlyRow gave holds is known before all of the
// workbook is read. Of a formula it is not once that is so: Grid may hold it in doubt.
func (st *State) EarlyValue(sheet string, row, col int, c *grid.Cell) bool {
	if c.Pending {
		return false
	}
	if c.Formula == "" {
		return true
	}
	e := st.early.Load()
	if e == nil {
		return false
	}
	e.mu.Lock()
	defer e.mu.Unlock()
	if e.done {
		return false
	}
	if !e.stale {
		return true
	}
	if !e.said || e.stamp == nil || e.stamp.early { // see doubtHidden
		return false
	}
	doubt := e.stamp.doubts(sheet)
	return doubt == nil || !doubt(row, col)
}

// EarlySight is what a sheet looks like as far as it is read, down to row upTo. When whole,
// it lacks nothing: rules are its conditional formats then. ok is false once all
// of the workbook is read (see Sight), or it has no such sheet.
func (st *State) EarlySight(sheet string, whole bool) (s *Sight, rules []Rule, upTo int, ended, ok bool, err error) {
	e := st.early.Load()
	if e == nil {
		return nil, nil, 0, false, false, nil
	}
	e.mu.Lock()
	var es *earlySheet
	for !e.done {
		if e.book != nil {
			if es = e.find(sheet); es == nil || es.ended != nil || !whole && es.upTo() > 1 {
				break
			}
		}
		e.more.Wait()
	}
	if e.done || es == nil {
		e.mu.Unlock()
		return nil, nil, 0, false, false, nil
	}
	part, upTo := es.ended, es.upTo()
	pieces := slices.Clone(es.pieces)
	e.mu.Unlock()
	data, err := st.now()
	if err != nil {
		return nil, nil, 0, false, true, err
	}
	if part == nil {
		part = &sightPart{}
		for _, rd := range pieces {
			part.take(rd.sight)
		}
		part.close()
		if !part.whole {
			s, err = sightsOf(data, map[string]*sightPart{es.name: part}, es.name, false)
			return s, nil, upTo, false, true, err
		}
	}
	if s, err = sightsOf(data, map[string]*sightPart{es.name: part}, es.name, true); err == nil {
		rules, err = rulesOf(data, part)
	}
	return s, rules, grid.MaxRows, true, true, err
}

// sightPart is what of a sheet's part a sight is made of: what stands before its cells
// and after them, and the formats of its rows and cells.
type sightPart struct {
	head, tail []byte
	cells      sightCells
	err        error
	whole      bool // it was read, to its end
}

// readSight reads a sheet's part, or a piece of one that begins with the row after
// base: every tells that rows not listed are hidden, which the part's head says.
func readSight(b []byte, first bool, base int, every, last bool) *sightPart {
	p := &sightPart{whole: last}
	p.cells.every, p.cells.within, p.cells.row, p.cells.cut = every, !first, base, !last
	p.head, p.tail, p.err = p.cells.read(b)
	p.head, p.tail = bytes.Clone(p.head), bytes.Clone(p.tail)
	p.cells.seen, p.cells.runs, p.cells.bytes = nil, nil, nil
	return p
}

// take adds the piece that follows.
func (p *sightPart) take(o *sightPart) {
	if p.err != nil {
		return
	}
	if p.err = o.err; p.err != nil {
		return
	}
	if p.head == nil {
		p.head = o.head
	}
	p.tail, p.whole = o.tail, o.whole
	p.cells.take(&o.cells)
}

// close ends the part after its last piece; one not read to its end ends as if it
// had no more.
func (p *sightPart) close() {
	if p.err != nil {
		return
	}
	p.cells.sort()
	if !p.whole {
		if at := bytes.IndexByte(p.head, '<'); at >= 0 {
			p.tail = rootEnd(p.head)
		}
	}
}

// rootEnd is the end tag of the element a part's head begins.
func rootEnd(head []byte) []byte {
	for i := 0; i+1 < len(head); i++ {
		if head[i] != '<' || head[i+1] == '?' || head[i+1] == '!' {
			continue
		}
		name := head[i+1:]
		if n := bytes.IndexAny(name, " \t\r\n/>"); n >= 0 {
			name = name[:n]
		}
		return []byte("</" + string(name) + ">")
	}
	return nil
}
