// Package work lets a program end what it asked for. The calls of the package at the root
// take no context, and what they set to work goes through the engine, the editors and
// libraries that know of none either. So who works for whom is known here by goroutine: In
// notes it, fault.Group hands it on to those it starts, and what may take long asks now and
// then (Poll) whether it was ended. While nothing is ended that costs one look at a number.
package work

import (
	"context"
	"runtime"
	"strconv"
	"sync"
	"sync/atomic"
	"time"
)

// A Work is something a program asked for and may end.
type Work struct {
	// Time is how long a calculation may take, 0 for what is usual. More tells that the
	// program gave it, so that what was left out for want of time before is tried again.
	Time time.Duration
	More bool

	used *sync.Map // of what was asked, how long was calculated for it

	ended    *atomic.Bool
	ctx      context.Context // done once it is ended, or over
	stop     context.CancelFunc
	done, of *atomic.Int64
}

// Ended is what Poll raises. It is no fault: see fault.Ended.
type Ended struct{}

func (Ended) String() string { return "ended before it was done" }

var (
	by     sync.Map     // the *Work of a goroutine, by its number
	noted  atomic.Int64 // how many there are
	ending atomic.Int64 // of works that were ended and have not stopped yet
)

// New is a work not begun.
func New(limit time.Duration) *Work {
	ctx, stop := context.WithCancel(context.Background())
	return &Work{ctx: ctx, stop: stop, Time: limit, More: limit > 0, used: &sync.Map{}, ended: &atomic.Bool{}, done: &atomic.Int64{}, of: &atomic.Int64{}}
}

// With is the same work, with another limit; More stays as it was.
func (w *Work) With(limit time.Duration) *Work {
	if w == nil {
		w = New(0)
	}
	c := *w
	c.Time = limit
	return &c
}

// Used is how long was calculated in w already for one thing asked of, by one caller at a
// time; Use adds to it.
func (w *Work) Used(of any) time.Duration {
	d, _ := w.used.Load(of)
	used, _ := d.(time.Duration)
	return used
}

func (w *Work) Use(of any, d time.Duration) { w.used.Store(of, w.Used(of)+d) }

// Run is In for the goroutine a program's question is answered in: once it returns, the
// work is over, ended or not.
func (w *Work) Run(fn func()) {
	defer w.stop()
	defer func() {
		if !w.ended.CompareAndSwap(false, true) {
			ending.Add(-1)
		}
	}()
	In(w, fn)
}

// End has what works for w stop where it next asks. One that is over stays so.
func (w *Work) End() {
	// Counted before it is told, so that nobody finds it ended and none counted.
	ending.Add(1)
	if !w.ended.CompareAndSwap(false, true) {
		ending.Add(-1)
	}
	w.stop()
}

// Context is done once what this goroutine works for is ended, for a library that takes
// one. Poll tells it from what else goes wrong there.
func Context() context.Context {
	if w := Now(); w != nil {
		return w.ctx
	}
	return context.Background()
}

// Ending is how many works were ended and are not over yet, for tests.
func Ending() int { return int(ending.Load()) }

// In runs fn as part of w, nil for none.
func In(w *Work, fn func()) {
	if w == nil && noted.Load() == 0 {
		fn()
		return
	}
	id := goroutine()
	was, had := by.Load(id)
	if w != nil {
		by.Store(id, w)
	} else {
		by.Delete(id)
	}
	noted.Add(1)
	defer func() {
		noted.Add(-1)
		if had {
			by.Store(id, was)
		} else {
			by.Delete(id)
		}
	}()
	fn()
}

// Now is what this goroutine works for, nil where no program may end it.
func Now() *Work {
	if noted.Load() == 0 {
		return nil
	}
	if w, ok := by.Load(goroutine()); ok {
		return w.(*Work)
	}
	return nil
}

// polled is told of each Poll, in tests.
var polled atomic.Pointer[func()]

// Polled has a test told of each Poll.
func Polled(fn func()) (back func()) {
	was := polled.Swap(&fn)
	return func() { polled.Store(was) }
}

// Poll stops what this goroutine does, if the program ended it, by a panic that fault
// knows for what it is. It is asked wherever work may go on for long, and never
// while something is half done that others see and nobody puts right.
func Poll() {
	if fn := polled.Load(); fn != nil && *fn != nil {
		(*fn)()
	}
	if ending.Load() == 0 {
		return
	}
	if w := Now(); w != nil && w.ended.Load() {
		panic(Ended{})
	}
}

// Begin tells that a calculation of n formulas begins.
func (w *Work) Begin(n int) {
	if w != nil {
		w.of.Store(0) // no moment has the formulas done of one and the number of another
		w.done.Store(0)
		w.of.Store(int64(n))
	}
}

// Did tells of one more of them.
func (w *Work) Did() {
	if w != nil {
		w.done.Add(1)
	}
}

// Progress is how many formulas are worked out of how many; of is 0 before any are.
func (w *Work) Progress() (done, of int) {
	n := w.of.Load()
	return int(min(w.done.Load(), n)), int(n)
}

// goroutine is the number of this goroutine, which Go gives only in the head of a stack.
func goroutine() int64 {
	var b [40]byte
	s := b[len("goroutine "):runtime.Stack(b[:], false)]
	for i, c := range s {
		if c < '0' || c > '9' {
			s = s[:i]
			break
		}
	}
	n, err := strconv.ParseInt(string(s), 10, 64)
	if err != nil {
		panic("the head of a stack is written otherwise than it was: " + string(b[:]))
	}
	return n
}

// Child has its own stop, but shares the calculation budget and progress of
// this call. The caller runs it with Run and passes on the parent's End.
func Child() *Work {
	w := New(0)
	if p := Now(); p != nil {
		w.Time, w.More, w.used = p.Time, p.More, p.used
		w.done, w.of = p.done, p.of
	}
	return w
}
