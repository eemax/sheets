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

// freeOutput checks names before doing any work for them. On disk it is the
// exclusive publication, not this check, that keeps the name from being taken.
func (a *app) freeOutput(path string) error {
	if f := a.files; f != nil {
		if path == f.name || strings.HasPrefix(path, f.dir) {
			return fmt.Errorf("%s is the workbook held", strings.TrimPrefix(path, f.dir))
		}
		_, given := f.given[path]
		_, made := f.made[path]
		if !given && !made {
			return nil
		}
	} else if st, err := os.Lstat(path); errors.Is(err, fs.ErrNotExist) {
		return nil
	} else if err != nil {
		return err
	} else if st.Mode().IsRegular() && st.Mode().Perm()&0o200 == 0 {
		return fmt.Errorf("%s is read-only: give the output another name", path)
	}
	return takenOutput(path)
}

func takenOutput(path string) error {
	return fmt.Errorf("%s: %w; give the output another name", path, fs.ErrExist)
}

// makeFile writes a fresh file with what put gives, whole or not at all.
func (a *app) makeFile(path string, put func(io.Writer) error) error {
	return a.publish(path, false, put)
}

// publish permits replacing only an explicitly named output. Keep the
// identity seen here across drawing and recheck it when publishing.
func (a *app) publish(path string, replace bool, put func(io.Writer) error) error {
	var was os.FileInfo
	if !replace {
		if err := a.freeOutput(path); err != nil {
			return err
		}
	} else if f := a.files; f != nil {
		if path == f.name || strings.HasPrefix(path, f.dir) {
			return takenOutput(path)
		}
	} else {
		st, err := os.Lstat(path)
		if err == nil {
			if !st.Mode().IsRegular() {
				return takenOutput(path)
			}
			if err := claim.Writable(path); err != nil {
				return err
			}
			was = st
		} else if !errors.Is(err, fs.ErrNotExist) {
			return err
		}
	}
	if a.dryRun {
		return nil
	}
	if a.files != nil {
		var b bytes.Buffer
		if err := put(&b); err != nil {
			return err
		}
		a.files.made[path] = bytes.ReplaceAll(b.Bytes(), []byte(a.files.dir), nil) // a receipt names its workbooks
		return nil
	}
	if err := claim.Publish(path, was, put); err != nil {
		return fmt.Errorf("cannot write %s: %w", path, err)
	}
	return nil
}

// makeBook writes another workbook than the command's own. Only an explicit
// replacement is an edit, with the old file's links, permissions and undo.
func (a *app) makeBook(path string, data []byte, replace bool) error {
	if a.files != nil {
		if replace && !strings.HasPrefix(path, a.files.dir) {
			a.files.made[path] = data
			return nil
		}
		return a.makeFile(path, func(w io.Writer) error { _, err := w.Write(data); return err })
	}
	if replace {
		return xlsx.WriteFile(path, data)
	}
	return xlsx.CreateFile(path, data)
}
