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

func (p passing) remove() error {
	if p.isOurs() {
		return os.Remove(p.name)
	}
	return nil
}

// Tests also run on a disk with neither exclusive rename nor hard links,
// where an empty file gets another identity when first written.
var (
	placeExclusive = place
	link           = os.Link
	copyNew        = io.Copy
	trade          = swap
	draftInfo      = (*os.File).Stat
)

// placeNew gives a file a name nobody has. Where neither exclusive rename
// nor hard links work, create the destination exclusively and write only
// through that handle. Even a Rename over our own placeholder could erase
// a file which took its place after our last look.
func placeNew(p passing, to string) error {
	err := placeExclusive(p.name, to)
	if err == nil || errors.Is(err, fs.ErrExist) {
		return err
	}
	err = link(p.name, to) // the caller takes the old name away
	if err == nil || errors.Is(err, fs.ErrExist) {
		return err
	}
	src, err := os.Open(p.name)
	if err != nil {
		return err
	}
	defer src.Close()
	if !same(src, p.own) {
		return changed(to)
	}
	dst, err := os.OpenFile(to, os.O_CREATE|os.O_EXCL|os.O_WRONLY, p.own.Mode().Perm())
	if err != nil {
		return err
	}
	n, err := copyNew(dst, src)
	st, statErr := dst.Stat()
	if closeErr := dst.Close(); err == nil {
		err = closeErr
	}
	if statErr != nil {
		return statErr
	}
	out := passing{to, st}
	if err != nil || n != p.own.Size() {
		out.remove()
		if err == nil {
			return io.ErrUnexpectedEOF
		}
		return err
	}
	if !out.isOurs() {
		return fs.ErrExist
	}
	return nil
}

// Create writes a new file. Only on disks with neither exclusive rename
// nor hard links can it be seen in passing. Unlike a workbook edit this
// never follows a final link (not even one which leads to no file).
func Create(path string, put func(io.Writer) error) error {
	return Publish(path, nil, put)
}

// Publish is Create with an optional file the caller explicitly asked to
// replace. Unlike a workbook edit it replaces just this name, never a link
// target or a file installed by someone else since the caller looked.
func Publish(path string, was fs.FileInfo, put func(io.Writer) error) error {
	st, err := os.Lstat(path)
	if was != nil {
		if err != nil || !st.Mode().IsRegular() || !unchanged(st, was) {
			return changed(path)
		}
		if err := Writable(path); err != nil {
			return err
		}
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
	p, err := write(path, func(f *os.File) error { return put(f) }, was, c)
	if err != nil {
		return err
	}
	defer p.discard(p.own)
	ok, err := replace(&p, path, was)
	if !ok && err == nil {
		if was == nil {
			return fs.ErrExist
		}
		return changed(path)
	}
	return err
}

// Exchange puts a file of the caller's own in the place of the one that was looked at, and
// tells whether it did. What another program put there since stays, or is put back (replace).
// What was replaced is under the caller's name afterwards where the disk can trade names, and
// else gone. The caller has the claim on the place.
func Exchange(mine, place string, was fs.FileInfo) (bool, error) {
	st, err := os.Lstat(mine)
	if err != nil {
		return false, err
	}
	return replace(&passing{mine, st}, place, was)
}

// Same tells whether a file is the one that was looked at, as it was then.
func Same(was, is fs.FileInfo) bool { return was != nil && is != nil && unchanged(was, is) }

// Remove takes away a file of sheets' own that is no longer needed: the one that was looked at,
// and none that somebody put there since.
func Remove(path string, was fs.FileInfo) error {
	c, err := Take(path, 0)
	if err != nil {
		return err
	}
	defer c.Release()
	if st, err := os.Lstat(path); err != nil || !st.Mode().IsRegular() || !unchanged(st, was) {
		return changed(path)
	}
	return os.Remove(path)
}

// Record the draft's identity before giving it a name beside the
// workbook. Only an empty file passes through the temporary directory.
// Never write workbook data until the file is beside the destination.
// A disk without exclusive rename still uses direct creation.
func newDraft(dir string, c *Claim) (*os.File, passing, error) {
	if c != nil && c.lock != nil && !c.borrowed && canStage(dir) {
		if f, err := os.CreateTemp("", ".sheets-*.new"); err == nil {
			st, err := f.Stat()
			tmp := passing{f.Name(), st}
			if err == nil {
				p := passing{filepath.Join(dir, filepath.Base(f.Name())), st}
				if err = c.record(p); err == nil && tmp.isOurs() && placeExclusive(f.Name(), p.name) == nil {
					return f, p, nil
				}
			}
			f.Close()
			tmp.remove()
			if err != nil {
				return nil, passing{}, err
			}
		}
	}
	f, err := os.CreateTemp(dir, ".sheets-*.new")
	if err != nil {
		return nil, passing{}, err
	}
	st, err := draftInfo(f)
	p := passing{f.Name(), st}
	if err == nil {
		err = c.record(p)
	}
	if err != nil {
		f.Close()
		p.discard(p.own)
		return nil, passing{}, err
	}
	return f, p, nil
}

// write leaves the new content beside the file. A lock records which passing
// file a killed writer may have left, never a name to clear out on trust.
func write(path string, put func(*os.File) error, was fs.FileInfo, c *Claim) (p passing, err error) {
	defer func() {
		// The disk is full, most often. Without the name of the passing file.
		if in := (*fs.PathError)(nil); errors.As(err, &in) {
			err = in.Err
		}
	}()
	f, p, err := newDraft(filepath.Dir(path), c)
	if err != nil {
		return p, err
	}
	done := false
	defer func() {
		if !done {
			f.Close()
			p.discard(p.own)
		}
	}()
	mode := fs.FileMode(0o644)
	if was != nil {
		mode = was.Mode().Perm()
		err = keepAttributes(path, was, f)
	}
	if err == nil {
		err = put(f)
	}
	if err == nil {
		err = f.Chmod(mode)
	}
	// FAT may give the file a new identity when it gets its first
	// cluster. Even on a failed write we need that identity to clean up.
	if now, e := draftInfo(f); e != nil {
		if err == nil {
			err = e
		}
	} else {
		moved := !os.SameFile(p.own, now)
		p.own = now
		if moved && err == nil {
			err = c.record(p)
		}
	}
	if err != nil {
		return p, err
	}
	if err = f.Close(); err == nil {
		done = true
	}
	return p, err
}

func (c *Claim) record(p passing) error {
	if c == nil {
		return nil
	}
	mu.Lock()
	defer mu.Unlock()
	c.tmp = p
	return c.remember(p, "")
}

// occupied names a lock path we cannot take for our own.
func occupied(name string) error {
	return fmt.Errorf("%s already exists and is not a sheets lock; move it first or work on a copy", name)
}
