package cli

import (
	"bytes"
	"crypto/rand"
	"encoding/hex"
	"errors"
	"fmt"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"strings"

	"github.com/eemax/sheets/internal/claim"
	"github.com/eemax/sheets/internal/xlsx"
)

// The files a command names beside its workbook (a script, rows to write, a
// version to compare with, a drawing to make) are on the disk; those of a
// command on a workbook a program holds are the program's: it gives what is
// read and gets what is written, and the disk is never touched.

// folder is where a held command finds its files, and leaves them.
type folder struct {
	dir   string            // what the held workbook's path begins with
	name  string            // and what it is called
	given map[string][]byte // by the name the command uses
	made  map[string][]byte
	ways  map[string]any // how those that are CSV files are written, where that is known (xlsx.State.Manner)
}

// readFile reads a file a command names.
func (a *app) readFile(path string) ([]byte, error) {
	if a.files == nil {
		return os.ReadFile(path)
	}
	if b, ok := a.files.made[path]; ok {
		return b, nil
	}
	if b, ok := a.files.given[path]; ok {
		return b, nil
	}
	return nil, fmt.Errorf("%s is not among the files given with the command", path)
}

// beside is where another workbook a command names is read from.
func (a *app) beside(path string) (string, error) {
	if a.files == nil || strings.HasPrefix(path, a.files.dir) {
		return path, nil
	}
	if path != a.files.name { // it may be compared with itself
		if _, err := a.readFile(path); err != nil {
			return "", err
		}
	}
	return a.files.dir + path, nil
}

// makeFile writes a file with what put gives, whole or not at all.
func (a *app) makeFile(path string, put func(io.Writer) error) error {
	if a.files != nil {
		if strings.HasPrefix(path, a.files.dir) {
			return fmt.Errorf("%s is the workbook held", strings.TrimPrefix(path, a.files.dir))
		}
		var b bytes.Buffer
		if err := put(&b); err != nil {
			return err
		}
		a.files.made[path] = bytes.ReplaceAll(b.Bytes(), []byte(a.files.dir), nil) // a receipt names its workbooks
		return nil
	}
	if err := claim.Writable(path); err != nil {
		return err
	}
	path = claim.Real(path)
	fh, err := os.CreateTemp(filepath.Dir(path), ".sheets-*.new")
	if err != nil {
		if in := (*fs.PathError)(nil); errors.As(err, &in) {
			err = in.Err // without the name of the passing file
		}
		return fmt.Errorf("cannot write %s: %w", path, err)
	}
	tmp := fh.Name()
	mode := fs.FileMode(0o644)
	if st, err := os.Stat(path); err == nil {
		mode = st.Mode().Perm()
	}
	err = errors.Join(fh.Chmod(mode), put(fh))
	if cerr := fh.Close(); err == nil {
		err = cerr
	}
	if err != nil {
		os.Remove(tmp)
		return err
	}
	return os.Rename(tmp, path)
}

// makeBook writes another workbook than the command's own.
func (a *app) makeBook(path string, data []byte) error {
	if a.files == nil {
		return xlsx.WriteFile(path, data)
	}
	return a.makeFile(path, func(w io.Writer) error { _, err := w.Write(data); return err })
}

// memoryDir begins the paths of workbooks held in memory: there is no such folder.
func memoryDir() string {
	var token [8]byte
	rand.Read(token[:])
	return "/held-" + hex.EncodeToString(token[:]) + "/"
}

// hold routes the workbooks given to memory, until the function it returns.
func (f *folder) hold() (end func()) {
	var held []*xlsx.Batch
	for name, data := range f.given {
		if isWorkbookPath(name) {
			st := xlsx.NewState(data)
			st.SetManner(f.ways[name])
			held = append(held, xlsx.Hold(f.dir+name, st))
		}
	}
	return func() {
		for _, b := range held {
			b.End()
		}
	}
}
