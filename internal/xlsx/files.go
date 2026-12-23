package xlsx

import (
	"errors"
	"io/fs"
	"os"
	"path/filepath"
	"runtime/debug"
	"sync"
)

// A Batch holds one workbook in memory in place of the file on disk: the
// commands of a batch (sheets do) read and write it there, one after the
// other, and the batch writes the file once at the end, or not at all.
type Batch struct {
	path    string
	data    []byte // nil while the file does not exist
	start   []byte // the file as the batch began
	changed bool
}

var (
	batchMu sync.Mutex
	batch   *Batch
)

// StartBatch loads path (if it exists) and routes every read and write of
// it to memory until End.
func StartBatch(path string) (*Batch, error) {
	abs, err := filepath.Abs(path)
	if err != nil {
		return nil, err
	}
	b := &Batch{path: abs}
	data, err := os.ReadFile(abs)
	switch {
	case err == nil:
		b.data, b.start = data, data
	case !errors.Is(err, fs.ErrNotExist):
		return nil, err
	}
	batchMu.Lock()
	defer batchMu.Unlock()
	if batch != nil {
		return nil, errors.New("a batch is already running")
	}
	batch = b
	return b, nil
}

// End stops routing the file to memory.
func (b *Batch) End() {
	batchMu.Lock()
	defer batchMu.Unlock()
	if batch == b {
		batch = nil
	}
}

// Start is the file as the batch began (nil when there was none), and Data
// as its commands have left it.
func (b *Batch) Start() []byte { return b.start }
func (b *Batch) Data() []byte  { return b.data }

// Changed reports whether a command of the batch saved the file.
func (b *Batch) Changed() bool { return b.changed }

// Commit ends the batch and writes the file, once: one undo step.
func (b *Batch) Commit() error {
	b.End()
	if !b.changed {
		return nil
	}
	return writeAtomic(b.path, b.data)
}

// held returns the running batch when it holds path.
func held(path string) *Batch {
	batchMu.Lock()
	defer batchMu.Unlock()
	if batch == nil {
		return nil
	}
	if abs, err := filepath.Abs(path); err == nil && abs == batch.path {
		return batch
	}
	return nil
}

// readFile reads a workbook: from a running batch when it holds the file.
func readFile(path string) ([]byte, error) {
	if b := held(path); b != nil {
		if b.data == nil {
			return nil, &fs.PathError{Op: "open", Path: path, Err: fs.ErrNotExist}
		}
		return b.data, nil
	}
	data, err := os.ReadFile(path)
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
