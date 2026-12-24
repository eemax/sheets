package xlsx

import (
	"io"
	"sync"
	"sync/atomic"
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
		w.done.Go(func() {
			for x := range c {
				if w.errs[i] == nil {
					_, w.errs[i] = out.Write(x.b)
				}
				if x.left.Add(-1) == 0 {
					w.free <- x
				}
			}
		})
	}
	return w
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
		if err != nil {
			return err
		}
	}
	return nil
}
