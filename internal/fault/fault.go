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
)

// A Fault is a panic, as an error.
type Fault struct {
	Value any
	Stack []byte // where it was met
}

func (f *Fault) Error() string {
	return fmt.Sprintf("sheets itself went wrong here, which is a fault of its own to mend: %v", f.Value)
}

// Of is what recover gave as a Fault, nil for nil. One raised again stays what it was.
func Of(p any) *Fault {
	switch p := p.(type) {
	case nil:
		return nil
	case *Fault:
		return p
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
	if loud.Load() {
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

// At names a place that a test can have go wrong.
func At(place string) {
	if fn := met.Load(); fn != nil && *fn != nil {
		(*fn)(place)
	}
}

// Go runs fn beside. failed is given what went wrong in it, and has to see to it that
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
		fn()
	}()
}

// Wait waits for all of it.
func (g *Group) Wait() {
	g.wg.Wait()
	if f := g.first.Load(); f != nil {
		panic(f)
	}
}

// A Once does a thing once, for all who ask. Where that went wrong it goes wrong for
// each of them: a sync.Once would have it done, and what was made half be taken for whole.
type Once struct {
	once sync.Once
	went *Fault
}

// Do has fn done, by the first who comes; the others wait for it.
func (o *Once) Do(fn func()) {
	o.once.Do(func() {
		defer func() { o.went = Of(recover()) }()
		fn()
	})
	if o.went != nil {
		panic(o.went)
	}
}
