// Package claim has commands that change one file go one after the other, and sees what
// anyone else did to it meanwhile.
//
// A command that may save takes a claim before it reads the file and keeps it to its end.
// The claim is a lock of the operating system on a small file beside the workbook, which the
// system lets go of when the command ends, however it ends. It stands beside the workbook so
// that the file system itself says what is one file: another spelling, a linked folder. It is
// not on the workbook, which a save replaces and other programs lock while they show it.
//
// Programs that know nothing of it (Excel, a sync) are noticed: the file is compared, right
// before it is replaced and once more as it comes out of its place, with what the command read.
package claim

import (
	"errors"
	"fmt"
	"hash/maphash"
	"io"
	"io/fs"
	"math/rand/v2"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"time"
)

// Busy is the error for a file others are at work on: nothing was changed, and the same
// command may be run again.
type Busy struct{ why string }

func (b *Busy) Error() string { return b.why }

// A Claim is one command's hold on a file.
type Claim struct {
	path string // as Real gives it
	lock *os.File
	file *os.File // the workbook itself, where it has another name in some folder
	// what the command read of it, first
	read  bool
	seen  content
	saved bool
	tmp   string
}

// content tells one content of a file from another.
type content struct {
	there bool
	size  int
	sum   uint64
}

var (
	seed = maphash.MakeSeed()

	mu     sync.Mutex // of what follows, and held while a file is replaced
	claims = map[string]*Claim{}
)

func contentOf(data []byte, there bool) content {
	return content{there, len(data), maphash.Bytes(seed, data)}
}

// Take waits for the file, for as long as wait, and claims it.
func Take(path string, wait time.Duration) (*Claim, error) {
	c := &Claim{path: Real(path)}
	until := time.Now().Add(wait)
	for {
		ok, err := c.try()
		if err != nil {
			return nil, err
		}
		if ok {
			mu.Lock()
			claims[c.path] = c
			mu.Unlock()
			return c, nil
		}
		if time.Now().After(until) {
			return nil, &Busy{fmt.Sprintf("%s is busy: other sheets commands were changing it for all of the %s this one waited; nothing was changed, run it again", path, wait)}
		}
		time.Sleep(time.Duration(5+rand.IntN(20)) * time.Millisecond)
	}
}

// try takes the lock if it is free. Where there can be none (a folder that is not there or
// may not be written, a disk that knows no locks) the command goes on without: it fails by
// itself, or the comparison before the save is what is left.
func (c *Claim) try() (bool, error) {
	name := beside(c.path, ".sheets-lock")
	f, err := os.OpenFile(name, os.O_RDWR|os.O_CREATE, 0o666)
	if errors.Is(err, fs.ErrPermission) {
		f, err = os.Open(name) // another person's
	}
	if err != nil {
		return true, nil
	}
	switch free, err := lock(f); {
	case err != nil:
		f.Close()
		os.Remove(name)
		return true, nil
	case !free:
		f.Close()
		return false, nil
	}
	// The one before took the lock file away with it, maybe after this one opened it.
	if on, err := os.Stat(name); err != nil || !same(f, on) {
		f.Close()
		return false, nil
	}
	c.lock = f
	if st, err := os.Stat(c.path); err == nil && names(st) > 1 {
		if c.file, err = os.Open(c.path); err == nil {
			if free, err := lock(c.file); err == nil && !free {
				c.unlock()
				return false, nil
			}
		}
	}
	return true, nil
}

func same(f *os.File, st fs.FileInfo) bool {
	own, err := f.Stat()
	return err == nil && os.SameFile(own, st)
}

func (c *Claim) unlock() {
	if c.file != nil {
		c.file.Close()
		c.file = nil
	}
	if c.lock != nil {
		drop(c.lock)
		c.lock = nil
	}
}

// Release lets the next one have the file.
func (c *Claim) Release() {
	mu.Lock()
	defer mu.Unlock()
	if claims[c.path] == c {
		delete(claims, c.path)
	}
	c.unlock()
}

// Saved tells whether the command replaced the file.
func (c *Claim) Saved() bool {
	mu.Lock()
	defer mu.Unlock()
	return c.saved
}

// Abandon is for a program about to end in the middle of its work: it waits for a save that
// is on its way, clears up, and gives the files that were saved, and whether any was claimed at
// all. Nothing can be saved after it.
func Abandon() (saved []string, claimed bool) {
	mu.Lock() // and keeps it
	claimed = len(claims) > 0
	for _, c := range claims {
		if c.saved {
			saved = append(saved, c.path)
		}
		if c.tmp != "" {
			os.Remove(c.tmp)
		}
		c.unlock()
	}
	return saved, claimed
}

func of(path string) *Claim {
	mu.Lock()
	defer mu.Unlock()
	if len(claims) == 0 {
		return nil
	}
	return claims[path]
}

// beside names a file next to path that belongs to it.
func beside(path, ext string) string {
	dir, base := filepath.Split(path)
	if len(base) > 200 { // a name has 255 bytes at most
		h := uint32(2166136261)
		for _, b := range []byte(strings.ToLower(base)) {
			h = (h ^ uint32(b)) * 16777619
		}
		base = fmt.Sprintf("%08x", h)
	}
	return filepath.Join(dir, "."+base+ext)
}

// Real is the file a path stands for: its links followed, a last one that leads to no file
// yet too, and where a disk takes other spellings of a name for the same, its own.
func Real(path string) string {
	abs, err := filepath.Abs(path)
	if err != nil {
		return path
	}
	for range 40 {
		if real, err := filepath.EvalSymlinks(abs); err == nil {
			return spelled(real)
		}
		if dir, err := filepath.EvalSymlinks(filepath.Dir(abs)); err == nil {
			abs = filepath.Join(dir, filepath.Base(abs))
		}
		to, err := os.Readlink(abs)
		if err != nil {
			return abs
		}
		if !filepath.IsAbs(to) {
			to = filepath.Join(filepath.Dir(abs), to)
		}
		abs = to
	}
	return abs
}

// Read reads a file, and has the claim on it know what was read. A file that is written while
// it is read is read again.
func Read(path string) ([]byte, error) {
	data, err := readWhole(path)
	if c := of(Real(path)); c != nil && !c.read && (err == nil || errors.Is(err, fs.ErrNotExist)) {
		c.read, c.seen = true, contentOf(data, err == nil)
	}
	return data, err
}

func readWhole(path string) (data []byte, err error) {
	for try := 0; ; try++ {
		var f *os.File
		if f, err = os.Open(path); err != nil {
			return nil, err
		}
		was, err1 := f.Stat()
		if err1 == nil {
			data = make([]byte, 0, max(was.Size(), 0)+512)
		}
		for err == nil {
			if len(data) == cap(data) {
				data = append(data, 0)[:len(data)]
			}
			var n int
			n, err = f.Read(data[len(data):cap(data)])
			data = data[:len(data)+n]
		}
		is, err2 := f.Stat()
		f.Close()
		if err != io.EOF {
			return nil, err
		}
		if err1 != nil || err2 != nil || !was.Mode().IsRegular() || unchanged(was, is) || try == 9 {
			return data, nil
		}
		time.Sleep(20 * time.Millisecond)
	}
}

func unchanged(a, b fs.FileInfo) bool {
	return os.SameFile(a, b) && a.Size() == b.Size() && a.ModTime().Equal(b.ModTime())
}

// Save replaces a file. make is given it as it is now, nil when there is none, and gives the
// new content; then is told once that is in place, before the claim or an interrupt lets
// anyone else have the file.
func Save(path string, make func(before []byte) ([]byte, error), then func(before, after []byte)) error {
	real := Real(path)
	was, _ := os.Stat(real)
	before, err := readWhole(real)
	if err != nil && !errors.Is(err, fs.ErrNotExist) {
		return err
	}
	if err := Writable(path); err != nil {
		return err
	}
	c := of(real)
	if c != nil && c.read && c.seen != contentOf(before, err == nil) {
		return changed(path)
	}
	after, err := make(before)
	if err != nil {
		return err
	}
	tmp, err := write(real, after, was, c)
	if err != nil {
		return fmt.Errorf("cannot write %s, which is as it was: %w", path, err)
	}
	mu.Lock()
	defer mu.Unlock()
	defer func() {
		os.Remove(tmp)
		if c != nil {
			c.tmp = ""
		}
	}()
	is, err := os.Stat(real)
	if (is == nil) != (was == nil) || is != nil && !unchanged(was, is) {
		return changed(path)
	}
	if err != nil && !errors.Is(err, fs.ErrNotExist) {
		return err
	}
	if is != nil && names(is) > 1 {
		// The file has another name, which stands for the same file afterwards. What it
		// held is known to then first: this alone can be cut short.
		if then != nil {
			then(before, after)
		}
		if err := over(real, before, after); err != nil {
			return fmt.Errorf("cannot write %s: %w", path, err)
		}
	} else {
		between()
		if ok, err := replace(tmp, real, was); err != nil {
			return err
		} else if !ok {
			return changed(path)
		}
		// The replacement is final even if recording undo history fails.
		if c != nil {
			c.saved = true
		}
		if then != nil {
			then(before, after)
		}
	}
	if c != nil {
		c.saved, c.read, c.seen = true, true, contentOf(after, true)
	}
	return nil
}

// Writable tells of a file that may not be written, though its folder may: a save gives the
// name to another file, which asks nobody.
func Writable(path string) error {
	real := Real(path)
	st, err := os.Stat(real)
	if err != nil || !st.Mode().IsRegular() {
		return nil // none, or for the save to say
	}
	if st.Mode().Perm()&0o200 != 0 {
		f, err := os.OpenFile(real, os.O_WRONLY, 0)
		if err == nil {
			return f.Close()
		}
		if !errors.Is(err, fs.ErrPermission) {
			return nil
		}
	}
	return fmt.Errorf("%s is read-only: nothing was saved; allow changes to it first (chmod u+w), or work on a copy", path)
}

// between is run right before a file is replaced, and before one is put back: a test has
// another program save then.
var between = func() {}

// replace puts tmp in the place of a file that is as was, nil for none, and tells whether it
// did. Another program may save after the last look at the file. So the two trade names where
// the disk can do that at once, and what comes out is looked at: a file nobody has seen is put
// back. Where the disk cannot, what is saved in that moment is lost.
func replace(tmp, real string, was fs.FileInfo) (bool, error) {
	if was == nil {
		switch err := place(tmp, real); {
		case err == nil:
			return true, nil
		case errors.Is(err, fs.ErrExist):
			return false, nil
		}
		return true, os.Rename(tmp, real)
	}
	ours, err := os.Stat(tmp)
	if err != nil {
		return false, err
	}
	if err := swap(tmp, real); err != nil {
		if _, gone := os.Stat(real); errors.Is(gone, fs.ErrNotExist) {
			return false, nil
		}
		return true, os.Rename(tmp, real)
	}
	out, err := os.Stat(tmp)
	if err != nil || unchanged(was, out) {
		return true, nil // it was the file that was read
	}
	// The newest goes back. What comes out for it is what was put there before, or a file
	// newer still.
	for put := ours; ; put, out = out, now(tmp) {
		between()
		if err := swap(tmp, real); err != nil {
			if err := os.Rename(tmp, real); err != nil {
				return false, err
			}
			return false, nil
		}
		if came := now(tmp); came == nil || unchanged(put, came) {
			return false, nil
		}
	}
}

func now(path string) fs.FileInfo {
	st, _ := os.Stat(path)
	return st
}

func changed(path string) error {
	return &Busy{fmt.Sprintf("%s was changed by another program while this command worked on it; nothing was saved, run it again", path)}
}

// write leaves the new content beside the file. Under a claim the name is always the same, so
// that what a command that was killed left is gone with the next one.
func write(real string, data []byte, was fs.FileInfo, c *Claim) (string, error) {
	var f *os.File
	var err error
	if c != nil && c.lock != nil {
		name := beside(real, ".sheets-new")
		os.Remove(name)
		if f, err = os.OpenFile(name, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600); err == nil {
			mu.Lock()
			c.tmp = name
			mu.Unlock()
		}
	} else {
		f, err = os.CreateTemp(filepath.Dir(real), ".sheets-*.new")
	}
	if err == nil {
		_, err = f.Write(data)
		if cerr := f.Close(); err == nil {
			err = cerr
		}
		mode := fs.FileMode(0o644)
		if was != nil {
			mode = was.Mode().Perm()
		}
		if err == nil {
			err = os.Chmod(f.Name(), mode)
		}
		if err != nil {
			os.Remove(f.Name())
		}
	}
	// The disk is full, most often. Without the name of the passing file.
	if in := (*fs.PathError)(nil); errors.As(err, &in) {
		err = in.Err
	}
	if err != nil {
		return "", err
	}
	return f.Name(), nil
}

// over writes into the file that is there.
func over(path string, before, after []byte) error {
	f, err := os.OpenFile(path, os.O_WRONLY, 0)
	if err != nil {
		return err
	}
	put := func(data []byte) error {
		if _, err := f.WriteAt(data, 0); err != nil {
			return err
		}
		return f.Truncate(int64(len(data)))
	}
	if err = put(after); err != nil {
		put(before)
	}
	if cerr := f.Close(); err == nil {
		err = cerr
	}
	return err
}

func (c *Claim) Path() string { return c.path }

// Is tells whether the claim is on the file a path stands for.
func (c *Claim) Is(path string) bool { return c.path == Real(path) }
