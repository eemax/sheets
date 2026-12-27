package fuzz

import (
	"bytes"
	"encoding/gob"
	"fmt"
	"math/rand/v2"
	"os"
	"os/exec"
	"path/filepath"
	"reflect"
	"runtime"
	"runtime/debug"
	"strconv"
	"sync"
	"testing"
	"time"
)

// Only the fixed pool's ordinary sequences. Their first two draws choose a
// workbook and a length. A finding may shorten a sequence, never lengthen it.
// Divide only complete sequences that fit even without findings, up to the
// minimum under -race. The usual loop finishes the run from the actual counts,
// with the original clock, including a possibly truncated last sequence.
func runDefault(pool []Workbook, o Options, workers int) (*Result, error) {
	if workers < 2 {
		return Run(pool, o)
	}
	start := time.Now()
	left := o.Edits
	if o.Time > 0 {
		left = o.Min
	}
	n := 0
	for {
		seed := SequenceSeed(o.Seed, n)
		rng := rand.New(rand.NewPCG(seed, seed^seedMix))
		_, steps := plainDraw(pool, rng, o.steps())
		if left <= steps {
			break
		}
		left -= steps
		n++
	}
	// An editor sets process-wide environment variables. Each section has
	// a process and a journal of its own, as do structure and made.
	parts := make([]Result, min(n, workers))
	errs := make([]error, len(parts))
	var wg sync.WaitGroup
	for i := range parts {
		wg.Go(func() {
			first, end := n*i/len(parts), n*(i+1)/len(parts)
			cmd := exec.Command(os.Args[0], "sequences", strconv.Itoa(first), strconv.Itoa(end))
			cmd.Env = append(os.Environ(), "GOMAXPROCS=2")
			cmd.Stderr = os.Stderr
			out, err := cmd.Output()
			if err == nil {
				err = gob.NewDecoder(bytes.NewReader(out)).Decode(&parts[i])
			}
			if err == nil && !parts[i].Hung && parts[i].Sequences != end-first {
				err = fmt.Errorf("made %d sequences, want %d", parts[i].Sequences, end-first)
			}
			errs[i] = err
		})
	}
	wg.Wait()
	r := newResult()
	add := func(dst, src map[string]int) {
		for k, v := range src {
			dst[k] += v
		}
	}
	for i, p := range parts {
		if errs[i] != nil {
			return nil, errs[i]
		}
		r.Edits += p.Edits
		r.Applied += p.Applied
		r.Sequences += p.Sequences
		r.Blocked += p.Blocked
		r.Repeated += p.Repeated
		r.Findings = append(r.Findings, p.Findings...)
		add(r.Saved, p.Saved)
		add(r.Taken, p.Taken)
		add(r.Streamed, p.Streamed)
		add(r.Made, p.Made)
		add(r.Escaped, p.Escaped)
		if p.Hung {
			r.Hung, r.Elapsed = true, time.Since(start)
			return r, nil
		}
	}
	return runInto(pool, o, start, r, 0)
}

func section(dir, from, to string) error {
	debug.SetGCPercent(400)
	pool, err := LoadPool(filepath.Join("testdata", "pool"))
	if err != nil {
		return err
	}
	first, e1 := strconv.Atoi(from)
	end, e2 := strconv.Atoi(to)
	if e1 != nil || e2 != nil || first < 0 || first >= end {
		return fmt.Errorf("invalid sequence range %s to %s", from, to)
	}
	o := Options{Seed: defaultSeed, From: first, Edits: defaultEdits, Dir: dir}
	r, err := runInto(pool, o, time.Now(), newResult(), end)
	if err != nil {
		return err
	}
	return gob.NewEncoder(os.Stdout).Encode(r)
}

func defaultWorkers() int {
	n := runtime.GOMAXPROCS(0)
	if !raceOn {
		n -= 2 // structure and made
	}
	return min(4, n)
}

// Compare every count, including the final partial sequence, and the race cap.
func TestSequencesTogether(t *testing.T) {
	t.Setenv("SHEETS_STREAM", "")
	t.Setenv("SHEETS_UNDO", "")
	pool := loadPool(t)
	// Seeds 100000 and 100001 make 16 edits. The next is cut short
	// by the edit limit, or finished before the race clock stops us.
	o := Options{Seed: defaultSeed, Edits: 17, Dir: t.TempDir()}
	if raceOn {
		o.Edits, o.Min, o.Time = 35, 17, time.Nanosecond
	}
	want, err := Run(pool, o)
	if err != nil {
		t.Fatal(err)
	}
	got, err := runDefault(pool, o, 2)
	if err != nil {
		t.Fatal(err)
	}
	want.Elapsed, got.Elapsed = 0, 0
	for _, r := range []*Result{want, got} {
		for i := range r.Findings {
			r.Findings[i].After = 0
		}
	}
	if !reflect.DeepEqual(want, got) || got.Capped != raceOn || got.Truncated == raceOn {
		t.Errorf("in order: %+v\nin parts: %+v", want, got)
	}
}
