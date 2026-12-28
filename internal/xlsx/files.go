package xlsx

import (
	"bytes"
	"errors"
	"io/fs"
	"os"
	"path/filepath"
	"runtime/debug"
	"sync"

	"github.com/eemax/sheets/internal/claim"
	"github.com/xuri/excelize/v2"
)

// A Batch holds one workbook in memory in place of the file on disk: the
// commands of a batch (sheets do) read and write it there, one after the
// other, and the batch writes the file once at the end, or not at all.
//
// A program that keeps a workbook (Hold) has its commands work the same way,
// on a file that is nowhere on disk.
type Batch struct {
	path    string
	state   *State // nil while the file does not exist
	start   *State // the file as the batch began
	changed bool
	timing  *BatchTime
	// outer is the batch this one runs in: a script run on a held workbook.
	outer *Batch
	held  bool // by a program: no file stands behind it
	thin  *Thin
	files bool  // see WithFiles
	many  bool  // it has a batch run in it (see OnDisk)
	lines *Thin // what its lines go by that need no rows (see Line)
	// saves are the versions its commands left, those of a batch within it too, one for
	// each time one saved.
	saves []*State
}

// Thinly lets the edits of the run leave the rows out of what they read and write; what
// it gives tells, when they are done, whether one could not. again is as for OnDisk.
func (b *Batch) Thinly(again *Thin) *Thin {
	batchMu.Lock()
	defer batchMu.Unlock()
	if b.thin = again; again == nil {
		b.thin = &Thin{}
	}
	return b.thin
}

// thinOf is what the run that holds path says of that, nil where the file is to be read.
func thinOf(path string) *Thin {
	b := held(path)
	if b == nil {
		return nil
	}
	return b.thin
}

var (
	batchMu sync.Mutex
	batches = map[string]*Batch{} // by absolute path
)

// StartBatch loads path (if it exists) and routes every read and write of
// it to memory until End.
func StartBatch(path string) (*Batch, error) {
	return startBatch(path, nil)
}

// Start runs a batch of commands with one allowance for computing results,
// even when a line, or the batch itself, has to be tried again.
func (t *BatchTime) Start(path string) (*Batch, error) {
	if t == nil {
		t = &BatchTime{}
	}
	return startBatch(path, t)
}

func startBatch(path string, timing *BatchTime) (*Batch, error) {
	abs, err := filepath.Abs(path)
	if err != nil {
		return nil, err
	}
	b := &Batch{path: abs, timing: timing}
	if outer := held(path); outer != nil {
		if !outer.held && !outer.many {
			return nil, errors.New("a batch is already running")
		}
		b.outer, b.state, b.start, b.thin = outer, outer.state, outer.state, outer.thin
	} else {
		data, err := claim.Read(abs)
		switch {
		case err == nil:
			b.state = NewState(data)
			b.start = b.state
		case !errors.Is(err, fs.ErrNotExist):
			return nil, err
		}
	}
	batchMu.Lock()
	defer batchMu.Unlock()
	batches[abs] = b
	return b, nil
}

// Hold routes every read and write of path to st (nil: a file that does not
// exist yet) until End, without a file on disk. path is the program's own:
// several workbooks are held at once, each by its path.
func Hold(path string, st *State) *Batch { return Between(path, st, st) }

// Between holds two versions of a workbook, for comparing them with what is
// known of both.
func Between(path string, before, after *State) *Batch {
	b := &Batch{path: path, state: after, start: before, held: true}
	batchMu.Lock()
	defer batchMu.Unlock()
	batches[path] = b
	return b
}

// End stops routing the file to memory.
func (b *Batch) End() {
	batchMu.Lock()
	defer batchMu.Unlock()
	if batches[b.path] != b {
		return
	}
	if b.outer != nil {
		batches[b.path] = b.outer
	} else {
		delete(batches, b.path)
	}
}

// Start is the file as the batch began (nil when there was none), and Data
// as its commands have left it.
func (b *Batch) Start() []byte { return b.start.bytes() }
func (b *Batch) Data() []byte  { return b.state.bytes() }

// Peek gives both for who only looks into them, as the function Peek does, and not at
// the rows of the sheets: they are missing where the file was not written.
func (b *Batch) Peek() (start, now []byte) {
	if b.start != nil {
		start, _, _ = b.start.side()
	}
	if b.state != nil {
		now, _, _ = b.state.side()
	}
	return start, now
}

// PeekBeside is Peek without the rows of the sheets, as Batch.Peek gives it.
func PeekBeside(path string) ([]byte, error) {
	if st, ok := HeldState(path); ok && st != nil {
		b, _, err := st.side()
		return b, err
	}
	return readFile(path)
}

// State is the workbook as the batch's commands have left it.
func (b *Batch) State() *State { return b.state }

// Checkpoint returns a way to discard a speculative disk edit. A combined
// save with warnings has to be repeated line by line to attribute them.
// Only the version changes here: nothing has reached disk before Commit.
func (b *Batch) Checkpoint() func() {
	state, changed := b.state, b.changed
	outer := b
	for outer.outer != nil {
		outer = outer.outer
	}
	n := len(outer.saves)
	return func() {
		batchMu.Lock()
		defer batchMu.Unlock()
		b.state, b.changed = state, changed
		outer.saves = outer.saves[:n]
	}
}

// Changed reports whether a command of the batch saved the file.
func (b *Batch) Changed() bool { return b.changed }

func (b *Batch) put(st *State) {
	batchMu.Lock() // stateOf looks through all of them
	defer batchMu.Unlock()
	b.state, b.changed = st.LateAs(b.state), true
	for b.outer != nil {
		b = b.outer
	}
	if b.held { // Only a held program can ask for each intermediate version.
		b.saves = append(b.saves, st)
	}
}

// Saves are the versions the run went through, one for each time a command of it saved,
// a script's and a batch's among them: the same commands on the same workbook have as many.
func (b *Batch) Saves() []*State { return b.saves }

// Commit ends the batch and writes the file, once: one undo step.
func (b *Batch) Commit() error {
	b.End()
	if !b.changed {
		return nil
	}
	if b.outer != nil {
		b.outer.put(b.state)
		return nil
	}
	data := b.Data()
	known := b.state.texts
	if known == nil {
		known = looseParts(b.state.loose)
	}
	return writeKnown(b.path, data, known)
}

// held returns the running batch that holds path, if one does.
func held(path string) *Batch {
	batchMu.Lock()
	defer batchMu.Unlock()
	if len(batches) == 0 {
		return nil
	}
	if b := batches[path]; b != nil {
		return b
	}
	if abs, err := filepath.Abs(path); err == nil {
		return batches[abs]
	}
	return nil
}

// anyHeld tells whether a workbook is held at all: what an edit worked out is
// of no use to a next one else.
func anyHeld() bool {
	batchMu.Lock()
	defer batchMu.Unlock()
	return len(batches) > 0
}

// inMemory tells whether a program holds a workbook in memory: nothing of it may be
// written down then, not even for a moment, though it is not said whose data is
// being read.
func inMemory() bool {
	batchMu.Lock()
	defer batchMu.Unlock()
	for _, b := range batches {
		if b.held {
			return true
		}
	}
	return false
}

// OpenExcelize opens a workbook with excelize, which unpacks a large sheet into a
// temporary file: not where a program holds workbooks in memory.
func OpenExcelize(data []byte) (*excelize.File, error) {
	var with []excelize.Options
	if inMemory() {
		with = append(with, excelize.Options{UnzipXMLSizeLimit: excelize.UnzipSizeLimit})
	}
	f, err := excelize.OpenReader(bytes.NewReader(data), with...)
	if err == nil {
		fillStyles(f)
	}
	return f, err
}

// newExcelize is an empty workbook to stream rows into: a long sheet goes by way of a
// temporary file, but where that cannot be made, as in a folder there is not.
func newExcelize() *excelize.File {
	if inMemory() {
		return madeBySheets(excelize.NewFile(excelize.Options{TmpDir: "/held-in-memory/nowhere"}))
	}
	return madeBySheets(excelize.NewFile())
}

// HeldState is the workbook a running batch holds for path; ok is false when
// none does. A file that does not exist yet has no state.
func HeldState(path string) (st *State, ok bool) {
	b := held(path)
	if b == nil {
		return nil, false
	}
	return b.state, true
}

// readFile reads a workbook: from a running batch when it holds the file.
func readFile(path string) ([]byte, error) {
	if b := held(path); b != nil {
		if b.state == nil {
			return nil, &fs.PathError{Op: "open", Path: path, Err: fs.ErrNotExist}
		}
		return b.state.now()
	}
	data, err := claim.Read(path)
	if len(data) >= largeFile && os.Getenv("GOGC") == "" {
		collectSooner()
	}
	return data, err
}

const largeFile = 1 << 20

// collectSooner lets garbage pile up to half of what is in use, not to as
// much again: what a large file becomes in memory is most of what a command
// holds, and stays to its end.
var collectSooner = sync.OnceFunc(func() { debug.SetGCPercent(50) })
