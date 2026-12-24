package xlsx

import (
	"io"
	"sync"

	"github.com/eemax/sheets/internal/fault"
)

// ahead reads a part a few buffers ahead of who asks for it: unpacking a
// large sheet takes as long as making sense of it, and the two can go on at
// the same time.
type ahead struct {
	full chan aheadChunk
	free chan []byte
	stop chan struct{}
	done sync.WaitGroup
	left []byte // of the chunk at hand
	held []byte
	err  error
}

type aheadChunk struct {
	b   []byte
	n   int
	err error
	at  *fault.Fault // what went wrong here is raised in who reads
}

const aheadSize = 128 << 10

func readAhead(r io.Reader) *ahead {
	a := &ahead{full: make(chan aheadChunk, 4), free: make(chan []byte, 4), stop: make(chan struct{})}
	for range cap(a.free) {
		a.free <- make([]byte, aheadSize)
	}
	a.done.Add(1)
	fault.Go("reading ahead", func() {
		a.fill(r)
		a.done.Done()
	}, func(f *fault.Fault) {
		a.full <- aheadChunk{at: f} // room is left: of this one a buffer was not given back
		a.done.Done()
	})
	return a
}

func (a *ahead) fill(r io.Reader) {
	for {
		var c aheadChunk
		select {
		case c.b = <-a.free:
		case <-a.stop:
			return
		}
		if c.n, c.err = io.ReadFull(r, c.b); c.err == io.ErrUnexpectedEOF {
			c.err = io.EOF
		}
		a.full <- c // has room for every buffer there is
		if c.err != nil {
			return
		}
	}
}

func (a *ahead) Read(b []byte) (int, error) {
	for len(a.left) == 0 {
		if a.err != nil {
			return 0, a.err
		}
		if a.held != nil {
			a.free <- a.held
		}
		c := <-a.full
		if c.at != nil {
			a.held, a.err = nil, c.at
			panic(c.at)
		}
		a.held, a.left, a.err = c.b, c.b[:c.n], c.err
	}
	n := copy(b, a.left)
	a.left = a.left[n:]
	return n, nil
}

// Close ends the reading ahead; the reader itself is its owner's to close,
// after this.
func (a *ahead) Close() {
	close(a.stop)
	a.done.Wait()
}
