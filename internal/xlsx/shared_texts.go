package xlsx

import (
	"hash/maphash"
	"slices"
	"sync"
	"sync/atomic"

	"github.com/eemax/sheets/internal/grid"
)

// sharedTexts are a workbook's shared strings while they are read, beside the
// sheets that name them: programs write them in the order the cells use them,
// so a sheet seldom waits.
type sharedTexts struct {
	have atomic.Pointer[[]string]
	mu   sync.Mutex
	more sync.Cond
	done bool
	torn bool
	rich bool // a shared string has runs or phonetics; read only after wait
	err  error
}

func newSharedTexts() *sharedTexts {
	s := &sharedTexts{}
	s.more.L = &s.mu
	return s
}

func (s *sharedTexts) read(x *scanner) error {
	all, err := readStrings(x, s.put, &s.rich)
	if err == nil {
		s.torn = x.torn || x.depth != 0 || len(x.tags) == 0
		s.put(all)
	}
	return err
}

func (s *sharedTexts) put(list []string) {
	// A part begun again, for encoding/xml to read, has the same strings.
	if was := s.have.Load(); was != nil && len(*was) >= len(list) {
		return
	}
	s.have.Store(&list)
	s.mu.Lock()
	defer s.mu.Unlock()
	s.more.Broadcast()
}

func (s *sharedTexts) end(err error) {
	s.mu.Lock()
	defer s.mu.Unlock()
	s.done, s.err = true, err
	s.more.Broadcast()
}

// wait is for the end of the strings, and tells what was wrong with them.
func (s *sharedTexts) wait() error {
	s.mu.Lock()
	defer s.mu.Unlock()
	for !s.done {
		s.more.Wait()
	}
	return s.err
}

// upTo gives the strings read, once i is among them or there is no such; an error
// where it may be among those that could not be read.
func (s *sharedTexts) upTo(i int) ([]string, error) {
	if s == nil {
		return nil, nil
	}
	if l := s.have.Load(); l != nil && i < len(*l) {
		return *l, nil
	}
	s.mu.Lock()
	defer s.mu.Unlock()
	for {
		l := s.have.Load()
		switch {
		case l != nil && i < len(*l):
			return *l, nil
		case s.done && (l == nil || s.err != nil):
			return nil, s.err
		case s.done:
			return *l, nil
		}
		s.more.Wait()
	}
}

// lineStyles keeps the styles of the cells of rows, each kind of row once: most
// look like others. What it gives is shared, and never changed.
type lineStyles struct {
	seed maphash.Seed
	seen map[uint64][]int32
	last []int32
}

func (l *lineStyles) keep(line []int32) []int32 {
	if slices.Equal(line, l.last) {
		return l.last
	}
	if l.seen == nil {
		l.seed, l.seen = maphash.MakeSeed(), map[uint64][]int32{}
	}
	var h maphash.Hash
	h.SetSeed(l.seed)
	for _, v := range line {
		h.Write([]byte{byte(v), byte(v >> 8), byte(v >> 16), byte(v >> 24)})
	}
	sum := h.Sum64()
	kept, ok := l.seen[sum]
	if !ok || !slices.Equal(kept, line) {
		kept = slices.Clone(line)
		l.seen[sum] = kept
	}
	l.last = kept
	return kept
}

// styled lists the runs of cells with a style, as a layout has them.
func (l *sheetLooks) styled() (out []grid.Range) {
	for i := range l.rows {
		for c, id := range l.rows[i].cells {
			if id <= 0 {
				continue
			}
			if n := len(out); n > 0 && out[n-1].R1 == i+1 && out[n-1].C2 == c {
				out[n-1].C2 = c + 1
			} else {
				out = append(out, grid.Range{R1: i + 1, C1: c + 1, R2: i + 1, C2: c + 1})
			}
		}
	}
	return out
}
