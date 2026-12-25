package sheets

import (
	"context"
	"errors"
	"fmt"
	"time"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/work"
)

// ErrEnded is what Within gives where its context was done before the answer was there:
// errors.Is(err, ErrEnded). The error wraps the context's own too.
var ErrEnded = errors.New("ended before it was done")

// Within asks something of this package that a program may end: any of its functions and
// methods, one or several, called in fn. Once ctx is done Within returns at once, with an
// ErrEnded and nothing else: no workbook was changed, for none ever is, and what fn had
// come to is dropped. What was at work stops as soon as it sees that, and in the meantime
// no other question waits for it longer than for one that is not ended. Results a workbook
// had worked out stay, those of the ended question too: asked again, it goes on from them.
// (Before the first there is a look over all formulas, a moment for some 100,000: a
// question ended within that begins it anew.)
//
//	ctx, cancel := context.WithTimeout(context.Background(), 5*time.Second)
//	defer cancel()
//	change, err := sheets.Within(ctx, func() (*sheets.Change, error) {
//		return book.Run(sheets.Cmd("set", "Data!C2", "=B2*2"))
//	})
//	if errors.Is(err, sheets.ErrEnded) {
//		// book is as it was, with the results it had
//	}
//
// A call that returns no error goes in it as well:
//
//	cells, err := sheets.Within(ctx, func() ([]sheets.Cell, error) {
//		var out []sheets.Cell
//		for _, c := range book.Cells(area) {
//			out = append(out, c)
//		}
//		return out, nil
//	})
//
// fn runs in a goroutine of its own, and may go on for a moment after Within returned: what
// it writes to is its own, and it hands on what it returns. Only what is asked in that
// goroutine is ended: one that fn starts itself needs a Within of its own. WithTime and WithProgress say
// more of how it is done. Outside Within everything works as it does without it.
func Within[T any](ctx context.Context, fn func() (T, error)) (T, error) {
	var none T
	ended := func() (T, error) { return none, fmt.Errorf("%w: %w", ErrEnded, context.Cause(ctx)) }
	if ctx.Err() != nil {
		return ended()
	}
	type answer struct {
		v      T
		err    error
		raised any
		whole  bool // fn returned, or raised something
	}
	limit, _ := ctx.Value(timeKey{}).(time.Duration)
	tell, _ := ctx.Value(progressKey{}).(func(done, of int))
	w, back := work.New(limit), make(chan answer, 1)
	fault.Go("what a program may end", func() {
		var a answer
		defer func() { back <- a }()
		w.Run(func() {
			defer func() {
				if p := recover(); p != nil {
					a.raised, a.whole = p, true
				}
			}()
			a.v, a.err = fn()
			a.whole = true
		})
	}, func(f *fault.Fault) { back <- answer{err: f, whole: true} }) // before it began

	var tick <-chan time.Time
	if tell != nil {
		t := time.NewTicker(progressEvery)
		defer t.Stop()
		tick = t.C
	}
	was := [2]int{-1, -1}
	for {
		select {
		case <-ctx.Done():
			w.End()
			return ended()
		case <-work.Context().Done(): // this is asked in one that is ended itself
			w.End()
			work.Poll()
			return none, ErrEnded
		case <-tick:
			if done, of := w.Progress(); of > 0 && was != [2]int{done, of} {
				was = [2]int{done, of}
				tell(done, of)
			}
		case a := <-back:
			switch {
			case ctx.Err() != nil:
				return ended()
			case a.raised != nil:
				panic(a.raised) // the program's own: this package's are errors by now
			case !a.whole:
				return none, errors.New("what was asked left its goroutine before it was done")
			}
			return a.v, a.err
		}
	}
}

// progressEvery is how often a program hears how far a calculation is.
const progressEvery = 50 * time.Millisecond

type (
	timeKey     struct{}
	progressKey struct{}
)

// WithTime gives what is asked Within ctx another limit for working out formulas than the
// usual one, which is 15 seconds for a Run, and a minute that all questions to one Workbook
// share whose file holds no results. The limit is this question's own: what others took does
// not count, and what it has no time for is not left out for them.
//
// What there is no time for has no result (Cell.Unknown, and Why says so), nor has what
// reads it. A Run leaves it out, in the Change and in the workbook after it: there it is
// unknown at once for who asks, and a next Run leaves it alone but where it changes what the
// formula reads.
//
// With WithTime it is tried once more: by a Run, of which Cmd("check", "--fix") stores all
// results there are, and by Cells, Cell or View, which have them for this Workbook alone. The
// limit is for all that fn asks of one Workbook, and for each calculation of a Run, which
// may need more than one: ctx's own end is what bounds it all.
func WithTime(ctx context.Context, limit time.Duration) context.Context {
	return context.WithValue(ctx, timeKey{}, limit)
}

// WithProgress has fn told how many formulas are worked out of how many, while something
// asked Within ctx calculates: some twenty times a second where there is something new, in
// the goroutine that called Within, and never after it returned. A Run may calculate more
// than once, and begins to count again then; of a question only the formulas it needs are
// worked out, so done need not come to of.
func WithProgress(ctx context.Context, fn func(done, of int)) context.Context {
	return context.WithValue(ctx, progressKey{}, fn)
}
