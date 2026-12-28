package claim

import (
	"errors"
	"fmt"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"regexp"
)

// A lock needs neither rename nor links. A contender can already lock
// the empty file before the mark arrives. It holds the same OS lock,
// but writes nothing, just as for an empty lock from an older command.
const lockHeader = "sheets lock v1 \n"

func openLock(name string) (f *os.File, made, readOnly bool, err error) {
	f, err = os.OpenFile(name, os.O_RDWR|os.O_CREATE|os.O_EXCL, 0o644)
	if err == nil {
		if n, writeErr := io.WriteString(f, lockHeader); writeErr != nil {
			// A full disk can leave even a new lock empty. Another
			// command may already hold it, so take the lock first.
			discardIncomplete(f, n)
			return nil, false, false, writeErr
		}
		return f, true, false, nil
	}
	if !errors.Is(err, fs.ErrExist) {
		return nil, false, false, err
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
	return f, false, readOnly, err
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

var lockText = regexp.MustCompile(`^sheets lock v1 ` + id + `\n(?:(\.sheets-[0-9]+\.new) ` + id + `)?$`)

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
func recoverPassing(f *os.File, st fs.FileInfo) (ours bool, err error) {
	m, err := readMark(f, st)
	if err != nil || m == nil {
		return false, err
	}
	if m[1] != "" && m[1] == fileID(st) && m[3] != "" {
		tmp := filepath.Join(filepath.Dir(f.Name()), m[2])
		if at, err := os.Lstat(tmp); err == nil && at.Mode().IsRegular() && m[3] == fileID(at) {
			passing{tmp, at}.remove()
		}
	}
	return true, nil
}

func (c *Claim) remember(p passing) error {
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
	record := fmt.Sprintf("sheets lock v1 %s\n%s %s", fileID(st), filepath.Base(p.name), fileID(p.own))
	if _, err := c.lock.WriteAt([]byte(record), 0); err != nil {
		return err
	}
	return c.lock.Truncate(int64(len(record)))
}
