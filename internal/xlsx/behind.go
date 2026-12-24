package xlsx

import (
	"io"
	"sync"
	"sync/atomic"

	"github.com/eemax/sheets/internal/fault"
)

// behind writes what it is given to several writers, each at its own pace beside who
// goes on giving: a large sheet takes as long to pack as to unpack and rewrite. Close
// waits until all is written, and gives the first error of the first writer that had
// one; each writer gets all bytes in order.
type behind struct {
	to   []chan *behindChunk
	errs []error
	free chan *behindChunk
	done sync.WaitGroup
	at   *behindChunk
}

type behindChunk struct {
	b    []byte
	left atomic.Int32 // writers that have yet to take it
}

const behindSize = 256 << 10

func writeBehind(to ...io.Writer) *behind {
	const most = 6
	w := &behind{errs: make([]error, len(to)), free: make(chan *behindChunk, most)}
	for range most {
		w.free <- &behindChunk{}
	}
	for i, out := range to {
		c := make(chan *behindChunk, most) // has room for every chunk there is
		w.to = append(w.to, c)
		w.done.Add(1)
		take := func() {
			for x := range c {
				if w.errs[i] == nil {
					w.errs[i] = writeOut(out, x.b)
				}
				if x.left.Add(-1) == 0 {
					w.free <- x
				}
			}
			w.done.Done()
		}
		fault.Go("writing behind", take, func(f *fault.Fault) {
			w.errs[i] = f
			take()
		})
	}
	return w
}

// writeOut writes, and gives a fault as an error: who writes behind goes on taking
// what it is given, or who gives it would wait for ever.
func writeOut(out io.Writer, b []byte) (err error) {
	defer func() {
		if f := fault.Of(recover()); f != nil {
			err = f
		}
	}()
	fault.At("writing out")
	_, err = out.Write(b)
	return err
}

func (w *behind) Write(b []byte) (int, error) {
	n := len(b)
	for len(b) > 0 {
		if w.at == nil {
			w.at = <-w.free
			if w.at.b == nil {
				w.at.b = make([]byte, 0, behindSize)
			}
			w.at.b = w.at.b[:0]
		}
		k := min(len(b), behindSize-len(w.at.b))
		w.at.b, b = append(w.at.b, b[:k]...), b[k:]
		if len(w.at.b) == behindSize {
			w.send()
		}
	}
	return n, nil
}

func (w *behind) send() {
	x := w.at
	w.at = nil
	x.left.Store(int32(len(w.to)))
	for _, c := range w.to {
		c <- x
	}
}

func (w *behind) Close() error {
	if w.at != nil {
		w.send()
	}
	for _, c := range w.to {
		close(c)
	}
	w.done.Wait()
	for _, err := range w.errs {
		if f, ok := err.(*fault.Fault); ok {
			panic(f)
		}
		if err != nil {
			return err
		}
	}
	return nil
}
