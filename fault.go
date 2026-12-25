package sheets

import (
	"errors"
	"fmt"
	"sync"

	"github.com/eemax/sheets/internal/fault"
)

// A fault of this package's own, which Go calls a panic, does not end the program that
// holds workbooks: where a method returns an error it is that, with the name of the
// file or the command. What returns none gives nothing then, or an unknown result, and
// Workbook.Fault tells.

// faults keeps the first fault of answers that have no error to give.
type faults struct {
	mu    sync.Mutex
	first error
}

// Fault tells what went wrong in an answer that has no error to give (Cell, Cells,
// Used, Reads, View.Look and the like), nil where nothing did, as it should be: the
// first there was of this Workbook. It is a fault of this package, not of the file, and
// what those answers gave may lack something. It stays here when what is asked again is
// answered whole, as it is where the fault was of the moment.
func (w *Workbook) Fault() error {
	w.values.faults.mu.Lock()
	defer w.values.faults.mu.Unlock()
	return w.values.faults.first
}

// Faulted tells whether an error is a fault of this package's own, and not a refusal or
// something wrong with a file: what a person is told of the one is not what they are told
// of the other. stack is where it happened, for a log: the fault is mended from that.
func Faulted(err error) (stack []byte, ok bool) {
	if f := (*fault.Fault)(nil); errors.As(err, &f) && !fault.Ended(err) {
		return f.Stack, true
	}
	return nil, false
}

// caught, deferred, makes a panic the error of a method, under the file's name.
// It is the first a method defers: those after it let go of what is locked before.
func (w *Workbook) caught(err *error) {
	if f := fault.Of(recover()); f != nil {
		*err = w.told(f)
	}
}

func (w *Workbook) told(f *fault.Fault) error {
	w.afterFault(f)
	return fmt.Errorf("%s: %w", w.name, fault.Told(f))
}

// met, deferred, keeps a panic for Fault, and has the method answer as instead says.
func (w *Workbook) met(instead func()) {
	f := fault.Of(recover())
	if f == nil {
		return
	}
	w.keep(w.told(f))
	if instead != nil {
		instead()
	}
}

// keep has Fault tell of an error, unless there was one before. That a program ended what
// it asked for is none: it is raised, for Within.
func (w *Workbook) keep(err error) {
	if fault.Ended(err) {
		panic(err)
	}
	w.values.faults.mu.Lock()
	defer w.values.faults.mu.Unlock()
	if w.values.faults.first == nil {
		w.values.faults.first = err
	}
}

// must raises an error that is a fault again, in a method that has no error to give:
// met keeps it for Fault then, and what the method answers is not taken for an empty sheet.
func must(err error) {
	if f := (*fault.Fault)(nil); errors.As(err, &f) {
		panic(f)
	}
}

// afterFault drops the cells results are worked out in: a calculation that broke off may have
// left them half done.
func (w *Workbook) afterFault(f *fault.Fault) {
	if fault.Ended(f) {
		return // the calculator goes on from what it had (xlsx, calc.ask)
	}
	w.values.Lock()
	defer w.values.Unlock()
	w.values.worked = nil
}
