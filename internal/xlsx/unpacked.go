package xlsx

import (
	"crypto/sha256"
	"strings"
	"sync"
	"sync/atomic"

	"github.com/eemax/sheets/internal/fault"
)

// Unpacked is a file whose sheets are unpacked once for all who look at it side
// by side: on a large one that takes longer than what most of them do then. It
// holds them for as long as it is held.
type Unpacked struct {
	data  []byte
	mu    sync.Mutex
	parts map[string]func() ([]byte, error)
}

// Unpack gives a file to look at in several ways.
func Unpack(data []byte) *Unpacked {
	return &Unpacked{data: data, parts: map[string]func() ([]byte, error){}}
}

// FeaturesWithin is that of the package.
func (u *Unpacked) FeaturesWithin(maxRules int) ([]Feature, int, error) {
	return featuresWithin(u, maxRules)
}

// Lines is OpenLines.
func (u *Unpacked) Lines(sheets []string, long ...string) *Lines { return openLines(u, sheets, long) }

// part gives a part as read unpacks it, the first time it is asked for. Nobody
// changes it.
func (u *Unpacked) part(name string, read func() ([]byte, error)) ([]byte, error) {
	k := strings.ToLower(strings.TrimPrefix(name, "/"))
	u.mu.Lock()
	get := u.parts[k]
	if get == nil {
		get = sync.OnceValues(func() ([]byte, error) {
			b, err := read()
			return b[:len(b):len(b)], err
		})
		u.parts[k] = get
	}
	u.mu.Unlock()
	return get()
}

// partSum is the checksum of a sheet's part, taken as its cells are read: the stamp
// of a file is made of those of its parts, and need not unpack them again.
type partSum struct {
	todo chan []byte
	done chan struct{}
	sum  [sha256.Size]byte
	ok   bool // the part went by whole
	mine atomic.Bool
	at   *fault.Fault
}

// claim gives the sum to the first who reads the part: a file may have two sheets of one.
func (s *partSum) claim() *partSum {
	if s == nil || !s.mine.CompareAndSwap(false, true) {
		return nil
	}
	return s
}

func newPartSum() *partSum {
	return &partSum{todo: make(chan []byte, 16), done: make(chan struct{})}
}

// begin takes the sum beside; what goes wrong in it is raised in who asks for it.
func (s *partSum) begin() {
	fault.Go("the sum of a part", s.take, func(f *fault.Fault) {
		s.at = f
		close(s.done)
		for range s.todo {
		}
	})
}

func (s *partSum) take() {
	h := sha256.New()
	for b := range s.todo {
		if b == nil {
			s.ok = true
			break
		}
		h.Write(b)
	}
	for range s.todo { // who reads does not wait
	}
	h.Sum(s.sum[:0])
	close(s.done)
}

// add has what was read next of the part go by; end says that this was all.
func (s *partSum) add(b []byte, end bool) {
	if s == nil {
		return
	}
	if len(b) > 0 {
		s.todo <- b
	}
	if end {
		s.todo <- nil
	}
}

func (s *partSum) close() {
	if s != nil {
		close(s.todo)
	}
}

// sumOf is the checksum of a part.
func (p *pkg) sumOf(name string) [sha256.Size]byte {
	if s := p.sums[strings.ToLower(strings.TrimPrefix(name, "/"))]; s != nil {
		if <-s.done; s.at != nil {
			panic(s.at)
		} else if s.ok {
			return s.sum
		}
	}
	b, _ := p.raw(name)
	return sha256.Sum256(b)
}
