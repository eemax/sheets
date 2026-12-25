// Package fault keeps a fault of sheets' own, a panic, from ending a program that
// holds workbooks. One in a goroutine cannot be recovered from by who started it, so
// no goroutine is started but here (TestNoBareGoroutines): what goes wrong in one is
// raised again in who waits for it (Group), or handed on (Go). Where a program asks
// something of a workbook, Caught makes an error of it.
package fault

import (
	"errors"
	"fmt"
	"runtime/debug"
	"sync"
	"sync/atomic"

	"github.com/eemax/sheets/internal/work"
)

// A Fault is a panic, as an error.
type Fault struct {
	Value any
	Stack []byte // where it was met
}

func (f *Fault) Error() string {
	if f.ended() {
		return work.Ended{}.String()
	}
	return fmt.Sprintf("sheets itself went wrong here, which is a fault of its own to mend: %v", f.Value)
}

// ended tells that nothing went wrong: a program ended what it had asked for (see the
// package work). It unwinds as a fault does, and is kept by nobody.
func (f *Fault) ended() bool { return f.Value == any(work.Ended{}) }

// Ended tells whether an error is that of something a program ended.
func Ended(err error) bool {
	var f *Fault
	return errors.As(err, &f) && f.ended()
}

// Of is what recover gave as a Fault, nil for nil. One raised again stays what it was.
func Of(p any) *Fault {
	switch p := p.(type) {
	case nil:
		return nil
	case *Fault:
		return p
	case work.Ended:
		return &Fault{Value: p}
	}
	if err, ok := p.(error); ok {
		if f := (*Fault)(nil); errors.As(err, &f) {
			return f // raised with what was said of it on the way
		}
	}
	return &Fault{Value: p, Stack: debug.Stack()}
}

// Is tells whether an error is, or wraps, a Fault.
func Is(err error) bool {
	var f *Fault
	return errors.As(err, &f)
}

// loud has Caught raise a panic again: a test that takes an error for a refusal
// would pass over one.
var loud atomic.Bool

// Loud has faults end the program, as in tests; back puts that back.
func Loud(on bool) (back func()) {
	was := loud.Swap(on)
	return func() { loud.Store(was) }
}

// Caught, deferred, makes a panic the error of the function it is deferred in.
func Caught(err *error) {
	f := Of(recover())
	if f == nil && loud.Load() {
		errors.As(*err, &f)
	}
	if f != nil {
		*err = Told(f)
	}
}

// Told is a fault that is given as an error; where faults are Loud it is raised.
func Told(f *Fault) error {
	if loud.Load() && !f.ended() {
		panic(fmt.Sprintf("%v\n%s", f.Value, f.Stack))
	}
	return f
}

// met is told of each place work begins at, in tests, which have it panic there.
var met atomic.Pointer[func(place string)]

// Meet has a test told of the places work begins at.
func Meet(fn func(place string)) (back func()) {
	was := met.Swap(&fn)
	return func() { met.Store(was) }
}

// At names a place that a test can have go wrong, and where work that a program ended stops.
func At(place string) {
	if fn := met.Load(); fn != nil && *fn != nil {
		(*fn)(place)
	}
	work.Poll()
}

// Go runs fn beside, for nobody in particular: who asked for it may end what it asked
// for, and this goes on. failed is given what went wrong in it, and has to see to it that
// nobody waits for what fn would have done.
func Go(place string, fn func(), failed func(*Fault)) {
	go func() {
		defer func() {
			if f := Of(recover()); f != nil {
				_ = Told(f)
				failed(f)
			}
		}()
		At(place)
		fn()
	}()
}

// A Group is work done side by side: a sync.WaitGroup whose Wait raises again what
// went wrong in it, the first of them.
type Group struct {
	wg    sync.WaitGroup
	first atomic.Pointer[Fault]
}

// Go runs fn beside, and after when it is over, whatever came of it.
func (g *Group) Go(place string, fn func(), after ...func()) {
	g.wg.Add(1)
	of := work.Now()
	go func() {
		defer g.wg.Done()
		defer func() {
			for _, fn := range after {
				fn()
			}
		}()
		defer func() {
			if f := Of(recover()); f != nil {
				g.first.CompareAndSwap(nil, f)
			}
		}()
		At(place)
		work.In(of, fn)
	}()
}

// Wait waits for all of it.
func (g *Group) Wait() {
	g.wg.Wait()
	if f := g.first.Load(); f != nil {
		panic(f)
	}
}

// Tries says for how long what goes wrong is tried again. A fault may be of the moment,
// and what it broke off is whole when it is done anew: so it is not kept, and who asks
// next has it done again. One that comes back every time is kept in the end: a screen of
// cells would have a large file read again for each of them.
type Tries struct{ n int }

const triesMost = 3

// Keep tells whether err, nil for none, is the answer from now on.
func (t *Tries) Keep(err error) bool {
	if !Is(err) {
		t.n = 0
		return true
	}
	if Ended(err) {
		return false
	}
	t.n++
	return t.n >= triesMost
}

// A Once does a thing once, for all who ask. Where that goes wrong who asked is told, and
// the next has it done from its beginning (see Tries): a sync.Once would have it done, and
// what was made half be taken for whole. So what it does starts anew each time.
type Once struct {
	mu    sync.Mutex
	done  atomic.Bool
	tries Tries
	went  *Fault
}

// Do has fn done, by the first who comes; the others wait for it.
func (o *Once) Do(fn func()) {
	if !o.done.Load() {
		o.do(fn)
	}
	if o.went != nil {
		panic(o.went)
	}
}

// Done tells whether it was, well or not.
func (o *Once) Done() bool { return o.done.Load() }

func (o *Once) do(fn func()) {
	o.mu.Lock()
	defer o.mu.Unlock()
	if o.done.Load() {
		return
	}
	defer func() {
		f := Of(recover())
		switch {
		case f == nil:
		case o.tries.Keep(f):
			o.went = f
		default:
			panic(f)
		}
		o.done.Store(true)
	}()
	fn()
}
