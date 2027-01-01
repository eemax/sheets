package xlsx

import (
	"errors"
	"io/fs"
	"maps"
	"slices"
	"sync"
	"sync/atomic"
	"weak"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
)

// A State is a file as it is at one moment, held in memory. It never changes:
// what a command saves is another State. So one can be kept, read from several
// goroutines, and gone back to.
//
// What is worked out of a state stays with it: its parsed cells, and what the
// next edit has to know of the workbook (see facts.go). Its bytes may not be
// written yet: a typed cell gives the cells and results of the next state at
// once, and the file when somebody asks for it (see quick.go).
type State struct {
	fileMu sync.Mutex // held while its file is written, which nothing else waits for
	mu     sync.Mutex
	data   []byte
	texts  map[uint32][]byte // parts of the file and of the one before, for Commit (see guard)
	loose  []byte            // the file not put together yet, or still at hand so (see loose.go)
	err    error
	sound  bool       // known to hold nothing Excel refuses
	quick  *quickEdit // what writes data; nil when only data itself is known
	// rowless is the package without its rows, of a version an act made without the
	// file (see thin_next.go), and by whether that is allowed still. again is that act
	// on the version before: its file, or, where that is not asked for, its cells.
	rowless []byte
	by      *Thin
	again   func(file bool) (*State, error)
	since   *madeSince // what the acts since the file did to its rows, where that is written around them

	gridMu  sync.Mutex
	grid    *grid.Workbook
	gridErr error
	tries   fault.Tries           // of a grid read again
	lays    map[string]*layout    // read with grid, where that was read
	early   atomic.Pointer[early] // while a program that does not wait has it read
	broken  atomic.Bool           // gridErr is not nil

	factsMu sync.Mutex
	facts   *facts
	reads   atomic.Pointer[reading] // what the edit that made it knew of its formulas, until its facts are known
	// still tells that the act that made it left every formula as it was, and reads is what
	// they read then: they are not gone through again to find that out.
	still bool

	usedMu sync.Mutex
	used   map[string]grid.Range // what of its sheets is in use, by name, as it was asked for

	sightMu  sync.Mutex // see sight_state.go
	sight    *Sight
	sightErr error
	rulesMu  sync.Mutex
	rules    map[string][]Rule // by lower-cased sheet

	shelf *shelf

	// late tells that results were left out for want of time in what made it: they are not
	// tried again unless a program gives more time (work.Work.More). settled: what made it
	// went through all formulas without a result, so that late is of now, not of before.
	late, settled bool

	// manner is how a file of values is written (its separator, its decimal
	// comma), where the version it was made from told: this one may hold too little
	// to tell it by. Set before the state is given away.
	manner any
}

// Manner is how a CSV file is written, as SetManner was told; nil where the file
// alone tells.
func (st *State) Manner() any {
	if st == nil {
		return nil
	}
	return st.manner
}

// SetManner notes how the file just written to a path is written, where memory
// holds it: on the disk the file alone tells.
func SetManner(path string, manner any) {
	if st, ok := HeldState(path); ok && st != nil {
		st.manner = manner
	}
}

// SetManner tells it of a state not given away yet.
func (st *State) SetManner(manner any) { st.manner = manner }

// NewState is a file read into memory.
func NewState(data []byte) *State {
	if data == nil {
		data = []byte{} // an empty file: nil is one not written yet
	}
	return &State{data: data}
}

// newLoose is a file a command of a run left for the next.
func newLoose(data []byte) *State {
	if isLoose(data) {
		return &State{loose: data}
	}
	return NewState(data)
}

// Data is the file, written now if it was not yet.
func (st *State) Data() ([]byte, error) { return st.file(true) }

// now is Data for who only reads in it: a loose file as it is.
func (st *State) now() ([]byte, error) { return st.file(false) }

func (st *State) file(whole bool) ([]byte, error) {
	if st == nil {
		return nil, fs.ErrNotExist
	}
	st.fileMu.Lock()
	defer st.fileMu.Unlock()
	st.mu.Lock()
	data, loose, err, quick, again := st.data, st.loose, st.err, st.quick, st.again
	st.mu.Unlock()
	if data == nil && loose == nil && err == nil {
		var b []byte
		switch {
		case quick != nil:
			b, err = quick.write()
		case again != nil:
			var made *State
			if made, err = again(true); err == nil {
				b, err = made.file(whole)
			}
		default:
			st.by.whole("the file is asked for before the act is done")
			return nil, errThin
		}
		if fault.Ended(err) || errors.Is(err, errThin) {
			// Who asks next has it written: a cell typed over a version whose act is not
			// done yet, which one that lays versions down beside may ask for, as well.
			return nil, err
		}
		if err == nil && isLoose(b) {
			loose = b
		} else if err == nil {
			data = b
		}
		st.mu.Lock()
		st.data, st.loose, st.err = data, loose, err
		if quick != nil && quick.depth >= quickDepth {
			st.quick = nil // the states before it need not be kept for it
		}
		st.mu.Unlock()
		st.onShelf().use(st)
	}
	if whole && data == nil && err == nil {
		if data, err = tight(loose); fault.Ended(err) {
			return nil, err
		}
		st.mu.Lock()
		st.data, st.err = data, err
		st.mu.Unlock()
	}
	if !whole && loose != nil {
		return loose, nil
	}
	return data, err
}

// side is the file for who does not look at the rows of its sheets: without them where
// it was not written.
func (st *State) side() (data []byte, rowless bool, err error) {
	if st != nil && st.rowless != nil {
		return st.rowless, true, nil
	}
	data, err = st.now()
	return data, false, err
}

// Rowless tells whether edits of the version may leave its rows out of what they read and
// write: they may of a workbook that was read, not of a file still to be made.
func (st *State) Rowless() bool { return st != nil }

// Again tells how the version is made of the one before it, where its file was not
// written: an act that is not run again on a file gives none.
func (st *State) Again(fn func(file bool) (*State, error)) {
	st.mu.Lock()
	defer st.mu.Unlock()
	if st.rowless != nil && st.again == nil {
		st.again = fn
	}
}

// quickDepth is how many typed edits may stand one on the other before a file is
// written to go on from.
const quickDepth = 200

// A shelf holds what is worked out of the versions of one workbook that were
// used last. A program keeps a long history of them, and each may hold its file
// (a typed cell's can be written again), its cells and what is known of its
// formulas, tens of megabytes: of the others only what that comes from is kept.
type shelf struct {
	mu   sync.Mutex
	list []weak.Pointer[State] // the last used last; one its program let go is gone
	warm *warmer
	// first is the version all others come from, which stays at hand beside them: what is
	// taken back or taken out leads there, and its rows are mostly theirs.
	first weak.Pointer[State]
}

// shelved is how many versions stay at hand whole.
const shelved = 6

// Follow puts a version of a workbook on the shelf of the one it was made from.
func (st *State) Follow(before *State) {
	if st == nil || st.onShelf() != nil {
		return
	}
	sh := before.onShelf()
	if sh != nil {
		sh.use(before) // others may be made from it: a program tries things
	} else {
		sh = &shelf{warm: &warmer{}, first: weak.Make(st)}
	}
	st.mu.Lock()
	st.shelf = sh
	st.mu.Unlock()
	sh.use(st)
}

func (st *State) onShelf() *shelf {
	if st == nil {
		return nil
	}
	st.mu.Lock()
	defer st.mu.Unlock()
	return st.shelf
}

func (sh *shelf) use(st *State) {
	if sh == nil {
		return
	}
	sh.mu.Lock()
	var off *State
	own := weak.Make(st)
	if own == sh.first {
		sh.mu.Unlock()
		return
	}
	sh.list = slices.DeleteFunc(sh.list, func(p weak.Pointer[State]) bool { return p == own || p.Value() == nil })
	if len(sh.list) >= shelved {
		off = sh.list[0].Value()
		sh.list = slices.Delete(sh.list, 0, 1)
	}
	sh.list = append(sh.list, own)
	sh.mu.Unlock()
	if off != nil {
		fault.Go("letting go of a version", off.unload, func(*fault.Fault) {}) // it may be at work: not for this one to wait for
	}
}

// others are the versions at hand whose cells are read, but for st.
func (sh *shelf) others(st *State) (out []*grid.Workbook) {
	if sh == nil {
		return nil
	}
	sh.mu.Lock()
	list := slices.Clone(sh.list)
	sh.mu.Unlock()
	for _, p := range slices.Backward(append([]weak.Pointer[State]{sh.first}, list...)) {
		if o := p.Value(); o != nil && o != st {
			if wb := o.read(); wb != nil {
				out = append(out, wb)
			}
		}
	}
	return out
}

// unload drops what can be worked out again. Who uses it now has it already.
func (st *State) unload() {
	st.mu.Lock()
	typed := st.quick != nil
	if st.rowless != nil {
		if st.data == nil && st.loose == nil && st.again == nil {
			st.mu.Unlock()
			return // nothing else tells of it yet
		}
	} else if typed {
		st.data, st.loose = nil, nil
	} else if st.data != nil {
		st.loose = nil
	}
	st.mu.Unlock()
	if typed {
		return // its cells are those of the state before but for a few rows
	}
	st.gridMu.Lock()
	st.grid, st.lays = nil, nil
	st.gridMu.Unlock()
	st.factsMu.Lock()
	st.facts = nil
	st.reads.Store(nil)
	st.factsMu.Unlock()
	st.sightMu.Lock()
	st.sight = nil
	st.sightMu.Unlock()
	// Its rules stay: they are few, and each typed cell after it asks for them.
}

// told is what is known already of what the state's formulas read.
func (st *State) told() *reading {
	if st == nil {
		return nil
	}
	if !st.factsMu.TryLock() { // being worked out: not for an edit to wait for
		return st.reads.Load()
	}
	defer st.factsMu.Unlock()
	if st.facts != nil {
		if st.facts.reads != nil {
			return st.facts.reads
		}
		return st.facts.told
	}
	return st.reads.Load()
}

// from has a state take what the edit that made it knew of its formulas.
func (st *State) from(res *calcResult) *State {
	if res != nil && res.reads != nil {
		r := *res.reads // it may be that of the state before, which others read
		if !r.acyclic && !r.outside {
			r.acyclic = !res.cycle && !r.linked
		}
		st.reads.Store(&r)
		st.still = res.still
	}
	if res != nil && !res.untouched {
		st.late, st.settled = res.late, true
	}
	return st
}

// LateAs has a state not given away yet leave out what the one it stands for left out for
// want of time.
func (st *State) LateAs(before *State) *State {
	if before != nil && before.late && !st.settled {
		st.late = true
	}
	if st.grid != nil {
		st.grid.Late = st.late
	}
	return st
}

// usedOf is what of a sheet is in use, found once.
func (st *State) usedOf(s *grid.Sheet) grid.Range {
	st.usedMu.Lock()
	defer st.usedMu.Unlock()
	r, ok := st.used[s.Name]
	if !ok {
		if r = s.Used(); st.used == nil {
			st.used = map[string]grid.Range{}
		}
		st.used[s.Name] = r
	}
	return r
}

// as has a state take what is known of the one before, whose cells it has.
func (st *State) as(before *State) *State {
	before.usedMu.Lock()
	defer before.usedMu.Unlock()
	st.used = maps.Clone(before.used)
	return st
}

// bytes is Data for a caller that can do nothing about an error: nil then.
func (st *State) bytes() []byte {
	if st == nil {
		return nil
	}
	b, _ := st.Data()
	return b
}

// Written is written, for the package cli.
func (st *State) Written() bool { return st.written() }

// FromFile tells whether what is known of the version was read from its file, and not
// what an act or a typed cell left of the version before.
func (st *State) FromFile() bool {
	st.mu.Lock()
	defer st.mu.Unlock()
	return st.quick == nil && st.rowless == nil
}

// whole tells whether the file is there, put together, without doing it.
func (st *State) whole() bool {
	st.mu.Lock()
	defer st.mu.Unlock()
	return st.data != nil
}

// size is how large the file is, where it is there, put together.
func (st *State) size() (n int64, there bool) {
	st.mu.Lock()
	defer st.mu.Unlock()
	return int64(len(st.data)), st.data != nil
}

// written tells whether the file is there without writing it.
func (st *State) written() bool {
	st.mu.Lock()
	defer st.mu.Unlock()
	return st.data != nil || st.loose != nil || st.quick == nil && st.rowless == nil
}

// Grid is the workbook's cells, for reading only: whoever keeps the state
// shares them. Cells is a copy of one's own.
func (st *State) Grid() (*grid.Workbook, error) {
	wb, _, err := st.readGrid(false)
	return wb, err
}

// laid is Grid with the layouts read with it, nil where the version has none (one typed
// into). They are asked for at once: a version put aside in between has neither.
func (st *State) laid() (*grid.Workbook, map[string]*layout, error) { return st.readGrid(false) }

// ahead is Grid for who reads the cells before anybody asks for them. A fault of
// sheets' own is not kept then: nobody was told of it, and who asks reads again.
func (st *State) ahead() error {
	_, _, err := st.readGrid(true)
	return err
}

func (st *State) readGrid(ahead bool) (*grid.Workbook, map[string]*layout, error) {
	st.gridMu.Lock()
	defer st.gridMu.Unlock()
	if st.grid == nil && st.gridErr == nil {
		e := st.early.Load()
		err := st.parse(e)
		if err != nil {
			st.grid, st.lays = nil, nil
		}
		// A version whose cells were let go is as it was once they are read again. One that is
		// read for the first time, while a program waits, is given up at once.
		if ahead && fault.Is(err) || e == nil && !st.tries.Keep(err) {
			return nil, nil, err
		}
		if err == nil {
			// Most rows are those of the version it was made from.
			if from := st.onShelf().others(st); len(from) > 0 {
				st.grid.ShareRows(from[0])
			}
		}
		if st.grid != nil {
			st.grid.Late = st.late || st.grid.Late
		}
		if st.gridErr = err; err != nil {
			st.broken.Store(true)
		}
		e.end()
		st.early.Store(nil)
		st.onShelf().use(st)
	}
	return st.grid, st.lays, st.gridErr
}

// HasCells tells whether the cells are at hand, or a fault that is kept; for tests.
func (st *State) HasCells() bool {
	st.gridMu.Lock()
	defer st.gridMu.Unlock()
	return st.grid != nil || st.gridErr != nil
}

// parse reads the file into st, whose gridMu is held.
func (st *State) parse(e *early) (err error) {
	defer fault.Caught(&err)
	if st.rowless != nil && !st.written() {
		made, err := st.again(false) // its act again, which leaves the same
		if err != nil {
			return err
		}
		st.grid, st.lays, err = made.laid()
		return err
	}
	data, err := st.now()
	if err != nil {
		return err
	}
	p, err := packageOf(data)
	if err != nil {
		return err
	}
	p.withLooks, p.early = true, e
	st.grid, st.lays, _, err = p.parse()
	// A held cell lookup has no channel for the warning a CLI read gives.
	if err == nil && p.broken.address != "" {
		return errors.New(p.broken.address)
	}
	return err
}

// read is the workbook's cells where they were read already, else nil.
func (st *State) read() *grid.Workbook {
	if st == nil || !st.gridMu.TryLock() {
		return nil
	}
	defer st.gridMu.Unlock()
	return st.grid
}

// Cells is the workbook as ReadBytes gives it: the caller may change it, as
// reading a formula without a result does.
func (st *State) Cells() (*grid.Workbook, error) {
	wb, err := st.Grid()
	if err != nil {
		return nil, err
	}
	return ownCells(wb), nil
}

// layouts are the layouts of the sheets (see layout), one's own copy.
func (st *State) layouts() map[string]*layout {
	_, lays, err := st.laid()
	if err != nil {
		return nil
	}
	for _, l := range lays {
		if l.looks != nil && len(l.cells) > 0 {
			lays = nil // a cell's style is no number: the looks do not tell
			break
		}
	}
	if lays == nil { // of a state typed into, whose file is read for them alone
		data, err := st.now()
		if err != nil {
			return nil
		}
		if _, lays, _, err = parse(data); err != nil {
			return nil
		}
		return lays
	}
	out := make(map[string]*layout, len(lays))
	for name, l := range lays {
		c := *l
		c.cells, c.rows, c.tables, c.links = slices.Clone(l.cells), slices.Clone(l.rows), slices.Clone(l.tables), slices.Clone(l.links)
		if l.looks != nil {
			c.runs = &styledRuns{looks: l.looks}
		}
		c.spills, c.wide, c.looks, c.sight, c.unseen, c.fitted = maps.Clone(l.spills), nil, nil, nil, nil, nil
		out[name] = &c
	}
	return out
}

func ownCells(wb *grid.Workbook) *grid.Workbook {
	c := wb.Copy()
	if wb.Resolver != nil {
		c.Resolver = &calc{wb: c}
	}
	return c
}

// stateOf is the state a running batch holds whose file is data: what is
// known of it need not be worked out again.
func stateOf(data []byte) *State {
	if len(data) == 0 {
		return nil
	}
	batchMu.Lock()
	defer batchMu.Unlock()
	for _, b := range batches {
		for _, st := range [2]*State{b.state, b.start} {
			if st != nil && st.mu.TryLock() {
				same := sameBytes(st.data, data) || sameBytes(st.loose, data)
				st.mu.Unlock()
				if same {
					return st
				}
			}
		}
	}
	return nil
}

// sameBytes tells whether a and b are one and the same slice.
func sameBytes(a, b []byte) bool { return len(a) == len(b) && len(a) > 0 && &a[0] == &b[0] }
