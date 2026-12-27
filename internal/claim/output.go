package claim

import (
	"errors"
	"fmt"
	"io"
	"io/fs"
	"os"
	"path/filepath"
)

// A passing file is ours only as long as its name still stands for that file.
type passing struct {
	name string
	own  fs.FileInfo
}

func (p passing) isOurs() bool {
	if p.own == nil {
		return false
	}
	st, err := os.Lstat(p.name)
	return err == nil && os.SameFile(p.own, st)
}

func (p passing) remove() {
	if p.isOurs() {
		os.Remove(p.name)
	}
}

// placeNew gives a file a name nobody has. On disks without an exclusive
// rename, a hard link asks the same of the disk. Never fall back to Rename:
// it would replace whatever got there since the last look.
func placeNew(from, to string) error {
	err := place(from, to)
	if err == nil || errors.Is(err, fs.ErrExist) {
		return err
	}
	return os.Link(from, to) // the caller takes the old name away
}

// Create writes a new file, whole or not at all. Unlike a workbook edit this
// never follows a final link (not even one which leads to no file).
func Create(path string, put func(io.Writer) error) error {
	return Publish(path, nil, put)
}

// Publish is Create with an optional file the caller explicitly asked to
// replace. Unlike a workbook edit it replaces just this name, never a link
// target or a file installed by someone else since the caller looked.
func Publish(path string, was fs.FileInfo, put func(io.Writer) error) error {
	mode := fs.FileMode(0o644)
	st, err := os.Lstat(path)
	if was != nil {
		if err != nil || !st.Mode().IsRegular() || !unchanged(st, was) {
			return changed(path)
		}
		if err := Writable(path); err != nil {
			return err
		}
		mode = st.Mode().Perm()
	} else if err == nil {
		return fs.ErrExist
	} else if !errors.Is(err, fs.ErrNotExist) {
		return err
	}
	c, err := Take(path, 0)
	if err != nil {
		return err
	}
	defer c.Release()
	p, err := write(path, func(f *os.File) error { return put(f) }, mode, c)
	if err != nil {
		return err
	}
	defer func() { p.remove() }()
	ok, err := replace(&p, path, was)
	if !ok && err == nil {
		if was == nil {
			return fs.ErrExist
		}
		return changed(path)
	}
	return err
}

// write leaves the new content beside the file. A lock records which passing
// file a killed writer may have left, never a name to clear out on trust.
func write(path string, put func(*os.File) error, mode fs.FileMode, c *Claim) (p passing, err error) {
	defer func() {
		// The disk is full, most often. Without the name of the passing file.
		if in := (*fs.PathError)(nil); errors.As(err, &in) {
			err = in.Err
		}
	}()
	f, err := os.CreateTemp(filepath.Dir(path), ".sheets-*.new")
	if err != nil {
		return p, err
	}
	p.name = f.Name()
	done := false
	defer func() {
		if !done {
			f.Close()
			p.remove()
		}
	}()
	if p.own, err = f.Stat(); err != nil {
		return p, err
	}
	if c != nil {
		mu.Lock()
		c.tmp = p
		err = c.remember(p)
		mu.Unlock()
		if err != nil {
			return p, err
		}
	}
	if err = put(f); err == nil {
		err = f.Chmod(mode)
	}
	if err != nil {
		return p, err
	}
	if err = f.Close(); err == nil {
		done = true
	}
	return p, err
}

// occupied names a lock path we cannot take for our own.
func occupied(name string) error {
	return fmt.Errorf("%s already exists and is not a sheets lock; move it first or work on a copy", name)
}
