package xlsx

import (
	"io/fs"
	"maps"
	"slices"
	"sync"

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
	mu    sync.Mutex
	data  []byte
	err   error
	quick *quickEdit // what writes data, while it is nil

	gridOnce sync.Once
	grid     *grid.Workbook
	gridErr  error
	lays     map[string]*layout // read with grid, where that was read

	factsMu sync.Mutex
	facts   *facts

	sightOnce sync.Once // see sight_state.go
	sight     *Sight
	sightErr  error
	rulesMu   sync.Mutex
	rules     map[string][]Rule // by lower-cased sheet
}

// NewState is a file read into memory.
func NewState(data []byte) *State { return &State{data: data} }

// Data is the file, written now if it was not yet.
func (st *State) Data() ([]byte, error) {
	if st == nil {
		return nil, fs.ErrNotExist
	}
	st.mu.Lock()
	defer st.mu.Unlock()
	if st.data == nil && st.err == nil {
		if st.data, st.err = st.quick.write(); st.err == nil {
			st.quick = nil // the states before it need not be kept for it
		}
	}
	return st.data, st.err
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

// written tells whether the file is there without writing it.
func (st *State) written() bool {
	st.mu.Lock()
	defer st.mu.Unlock()
	return st.data != nil
}

// Grid is the workbook's cells, for reading only: whoever keeps the state
// shares them. Cells is a copy of one's own.
func (st *State) Grid() (*grid.Workbook, error) {
	st.gridOnce.Do(func() {
		if st.grid != nil {
			return
		}
		data, err := st.Data()
		if err != nil {
			st.gridErr = err
			return
		}
		st.grid, st.lays, _, st.gridErr = parse(data)
	})
	return st.grid, st.gridErr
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
	if _, err := st.Grid(); err != nil {
		return nil
	}
	lays := st.lays
	if lays == nil { // of a state typed into, whose file is read for them alone
		data, err := st.Data()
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
		c.spills = maps.Clone(l.spills)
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
				same := len(st.data) == len(data) && &st.data[0] == &data[0]
				st.mu.Unlock()
				if same {
					return st
				}
			}
		}
	}
	return nil
}
