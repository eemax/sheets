package claim

import (
	"crypto/rand"
	"crypto/sha256"
	"errors"
	"fmt"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"regexp"
	"strconv"
)

const lockHeader = "sheets lock v1 \n"

// Publish a complete mark at once if inheritance permits staging
// and the disk supports exclusive rename. Otherwise a kill
// between create and write can leave an empty file beside the book,
// which a later writer cannot distinguish from someone else's file.
func publishLock(name string) bool {
	if !canStage(filepath.Dir(name)) {
		return false
	}
	// Match direct creation, including the caller's umask.
	stage := filepath.Join(os.TempDir(), ".sheets-"+rand.Text()+".lock")
	f, err := os.OpenFile(stage, os.O_RDWR|os.O_CREATE|os.O_EXCL, 0o644)
	if err != nil {
		return false
	}
	_, err = io.WriteString(f, lockHeader)
	st, statErr := f.Stat()
	closed := f.Close()
	tmp := passing{f.Name(), st}
	if err == nil && statErr == nil && closed == nil && tmp.isOurs() && placeExclusive(tmp.name, name) == nil {
		return true
	}
	tmp.remove()
	return false
}

func openLock(name string) (f *os.File, made, readOnly bool, err error) {
	if _, err = os.Lstat(name); errors.Is(err, fs.ErrNotExist) {
		made = publishLock(name)
		if !made {
			// Also works across volumes and without rename or links.
			f, err = os.OpenFile(name, os.O_RDWR|os.O_CREATE|os.O_EXCL, 0o644)
			if err == nil {
				if n, writeErr := io.WriteString(f, lockHeader); writeErr != nil {
					discardIncomplete(f, n)
					return nil, false, false, writeErr
				}
				return f, true, false, nil
			}
			if !errors.Is(err, fs.ErrExist) {
				return nil, false, false, err
			}
		}
	}
	st, err := os.Lstat(name)
	if err != nil {
		return nil, false, false, err
	}
	if !st.Mode().IsRegular() {
		return nil, false, false, occupied(name)
	}
	// It may be gone again: the caller retries.
	f, err = os.OpenFile(name, os.O_RDWR, 0)
	if errors.Is(err, fs.ErrPermission) {
		f, err = os.Open(name)
		readOnly = true
	}
	return f, made, readOnly, err
}

func discardIncomplete(f *os.File, written int) {
	if free, err := takeLock(f); err == nil && free {
		if st, err := f.Stat(); err == nil && st.Size() == int64(written) && names(st) == 1 {
			if b, err := io.ReadAll(io.NewSectionReader(f, 0, int64(written))); err == nil && string(b) == lockHeader[:written] {
				drop(f)
				return
			}
		}
	}
	f.Close()
}

// No ID until a draft is recorded (and none on some systems). Only this
// exact format identifies a lock we may change, not the name or a prefix.
const id = `(-?[[:xdigit:]]+:[[:xdigit:]]+)?`

var lockText = regexp.MustCompile(`^sheets lock v1 ` + id + `\n(?:(\.sheets-[0-9]+\.new) ` + id + `(?:\nreplace ` + id + ` ([0-9]+) (-?[0-9]+) ([0-9a-f]{64}) ([0-9a-f]{64}))?)?$`)

func readMark(f *os.File, st fs.FileInfo) ([]string, error) {
	if names(st) != 1 || st.Size() > 512 {
		return nil, nil
	}
	data, err := io.ReadAll(io.NewSectionReader(f, 0, 512))
	if err != nil {
		return nil, err
	}
	return lockText.FindStringSubmatch(string(data)), nil
}

func marked(f *os.File) bool {
	st, err := f.Stat()
	if err != nil {
		return false
	}
	m, err := readMark(f, st)
	return err == nil && m != nil
}

// recoverPassing runs only with the lock held and the lock file still in
// place. A copy or remount may change its identity: it is still a lock,
// but no longer vouches for a draft. A swap may already have put another
// workbook under the draft's name, so check that identity too.
func recoverPassing(f *os.File, st fs.FileInfo, book string) (ours bool, err error) {
	m, err := readMark(f, st)
	if err != nil || m == nil {
		return false, err
	}
	if m[1] != "" && m[1] == fileID(st) && m[3] != "" {
		tmp := filepath.Join(filepath.Dir(f.Name()), m[2])
		if at, err := os.Lstat(tmp); err == nil && at.Mode().IsRegular() &&
			(m[3] == fileID(at) || completedSwap(m, book, tmp, at)) {
			passing{tmp, at}.remove()
		}
	}
	return true, nil
}

// A kill after exchange leaves the previous workbook at the draft name.
// Reclaim it only if the exchange completed exactly as intended. A later
// save by another program, on either side, defeats this proof.
func completedSwap(m []string, book, tmp string, old fs.FileInfo) bool {
	if m[4] == "" || m[4] != fileID(old) || m[5] != strconv.FormatInt(old.Size(), 10) || m[6] != strconv.FormatInt(old.ModTime().UnixNano(), 10) {
		return false
	}
	now, err := os.Lstat(book)
	if err != nil || !now.Mode().IsRegular() || m[3] != fileID(now) {
		return false
	}
	matches := func(name string, st fs.FileInfo, sum string) bool {
		f, err := os.Open(name)
		if err != nil {
			return false
		}
		defer f.Close()
		if !same(f, st) {
			return false
		}
		h := sha256.New()
		n, err := io.CopyN(h, f, st.Size())
		return err == nil && n == st.Size() && fmt.Sprintf("%x", h.Sum(nil)) == sum
	}
	if !matches(tmp, old, m[7]) || !matches(book, now, m[8]) {
		return false
	}
	a, err := os.Lstat(tmp)
	b, e := os.Lstat(book)
	return err == nil && e == nil && unchanged(a, old) && unchanged(b, now)
}

func (c *Claim) beforeSwap(p passing, was fs.FileInfo, before, after []byte) error {
	if c == nil || c.lock == nil || c.borrowed || was == nil || fileID(was) == "" {
		return nil
	}
	return c.remember(p, fmt.Sprintf("\nreplace %s %d %d %x %x", fileID(was), was.Size(), was.ModTime().UnixNano(), sha256.Sum256(before), sha256.Sum256(after)))
}

func (c *Claim) remember(p passing, extra string) error {
	if c.lock == nil || c.borrowed {
		return nil
	}
	st, err := c.lock.Stat()
	if err != nil {
		return err
	}
	if m, err := readMark(c.lock, st); err != nil || m == nil {
		return changed(c.lock.Name())
	}
	record := fmt.Sprintf("sheets lock v1 %s\n%s %s", fileID(st), filepath.Base(p.name), fileID(p.own)) + extra
	if _, err := c.lock.WriteAt([]byte(record), 0); err != nil {
		return err
	}
	return c.lock.Truncate(int64(len(record)))
}
