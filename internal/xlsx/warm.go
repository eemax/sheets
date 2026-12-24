package xlsx

import (
	"sync"
	"sync/atomic"
	"time"
	"weak"

	"github.com/eemax/sheets/internal/fault"
)

// What a typed cell has to know of a workbook (see facts.go) is worked out
// beside, as soon as a change of a program made another version of it: the
// program goes on at once, and what it types next waits for the rest of that at
// most. One version at a time, the one made last: a change that begins stops
// what is still to be done for the version it begins on, which it asks for
// itself what it needs of. The command line never has it done.

// A warmer does so for the versions of one workbook. It keeps none of them:
// a workbook a program let go is gone.
type warmer struct {
	mu   sync.Mutex
	next weak.Pointer[State]   // to be made ready
	rest []weak.Pointer[State] // versions in the middle of a run, to be laid down
	busy bool
	idle *time.Timer // until the file of the version made last is written
}

// WriteAfter is how long nothing is done to a workbook before the file of its last
// version is written ahead, where an act left it to be: an act that comes meanwhile does
// not wait for it, and has less of the machine. For tests to change.
var WriteAfter atomic.Int64

func init() { WriteAfter.Store(int64(2 * time.Second)) }

// warmed is told of each version made ready beside, in tests.
var warmed func(*State)

// Warming has what is known of a version worked out beside. made are those the
// run went through before: they are kept as they were made, and laid down now.
func (st *State) Warming(made []*State) {
	if sh := st.onShelf(); sh != nil {
		sh.warm.start(st, made)
	}
}

func (w *warmer) start(st *State, made []*State) {
	w.mu.Lock()
	defer w.mu.Unlock()
	w.next = weak.Make(st)
	w.rested()
	for _, m := range made {
		w.rest = append(w.rest, weak.Make(m))
	}
	if !w.busy {
		w.busy = true
		fault.Go("what the next edit needs", w.work, func(*fault.Fault) {
			// The edit that needs it says what is wrong; nothing more is done ahead.
			w.mu.Lock()
			defer w.mu.Unlock()
			w.next, w.rest, w.busy = weak.Pointer[State]{}, nil, false
		})
	}
}

// Begin stops the warming of a version a run begins on. It tells whether there
// was any to go on with after a run that changes nothing.
func (st *State) Begin() bool {
	sh := st.onShelf()
	if sh == nil {
		return false
	}
	w := sh.warm
	w.mu.Lock()
	defer w.mu.Unlock()
	had := w.next.Value() != nil
	w.rested()
	w.next = weak.Pointer[State]{}
	return had
}

// rested ends the wait for a quiet moment; w.mu is held.
func (w *warmer) rested() {
	if w.idle != nil {
		w.idle.Stop()
		w.idle = nil
	}
}

// later has the file of a version written, should nothing come between; w.mu is held.
func (w *warmer) later(st *State) {
	w.rested()
	act := st.act()
	if act == nil || act.written() {
		return
	}
	at := weak.Make(act)
	w.idle = time.AfterFunc(time.Duration(WriteAfter.Load()), func() {
		fault.Go("a file written ahead", func() {
			if act := at.Value(); act != nil {
				_, _ = act.Data()
			}
		}, func(*fault.Fault) {}) // who asks for it writes it again, and is told
	})
}

// act is the version whose file an act left to be written, under cells typed since: those
// are quick to write. nil where there is none.
func (st *State) act() *State {
	for st != nil && st.rowless == nil {
		st.mu.Lock()
		q := st.quick
		st.mu.Unlock()
		if q == nil {
			return nil
		}
		st = q.prev
	}
	return st
}

func (w *warmer) work() {
	for w.step() {
	}
}

// step does one piece of what is to be done, false when there is no more. Only
// for its time does it hold a version.
func (w *warmer) step() bool {
	w.mu.Lock()
	st := w.next.Value()
	var down *State
	if st == nil {
		for len(w.rest) > 0 && down == nil {
			down, w.rest = w.rest[0].Value(), w.rest[1:]
		}
		if down == nil {
			w.busy = false
			w.mu.Unlock()
			return false
		}
	}
	w.mu.Unlock()
	if down != nil {
		down.layDown()
		return true
	}
	if !st.warmStep() {
		w.mu.Lock()
		if w.next == weak.Make(st) {
			w.next = weak.Pointer[State]{}
			w.later(st)
		}
		w.mu.Unlock()
		if warmed != nil {
			warmed(st)
		}
	}
	return true
}

// warmStep works out the next thing not known of a version, false when all is.
func (st *State) warmStep() bool {
	st.gridMu.Lock()
	cells := st.grid != nil || st.gridErr != nil
	st.gridMu.Unlock()
	if !cells {
		return st.ahead() == nil
	}
	st.factsMu.Lock()
	known := st.facts != nil
	st.factsMu.Unlock()
	if !known {
		_, err := st.factsOf()
		return err == nil
	}
	st.mu.Lock()
	loose := st.loose != nil
	st.mu.Unlock()
	if loose {
		return st.putTogether() == nil
	}
	return false
}

// putTogether has a loose file be as it is to be kept, and what is known of
// the workbook go by that one.
func (st *State) putTogether() error {
	data, err := st.Data()
	if err != nil {
		return err
	}
	st.factsMu.Lock()
	defer st.factsMu.Unlock()
	st.mu.Lock()
	loose := st.loose
	st.loose = nil
	st.mu.Unlock()
	if f := st.facts; f != nil && f.slow == "" && sameBytes(f.data, loose) {
		s := &StreamEditor{}
		if err := s.openZip(data); err != nil {
			return err
		}
		now := *f
		now.zr, now.data = s.zr, s.data
		p := *f.p
		p.files = s.p.files
		now.p = &p
		st.facts = &now
	}
	return nil
}

// layDown keeps of a version its file alone, as small as it is: a program goes
// back to one in the middle of a run only to make the run again.
func (st *State) layDown() {
	if st.onShelf() != nil {
		return // one of its own by now
	}
	if st.written() || st.rowless == nil {
		if _, err := st.Data(); err != nil {
			return
		}
	}
	st.unload()
}
