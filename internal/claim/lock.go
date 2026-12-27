package claim

import (
	"errors"
	"fmt"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"strings"
)

// The lock file is published with its mark already in it. There is never
// a moment when a competing command must guess whether an empty file is
// somebody's work or a lock whose writer hasn't marked it yet.
func openLock(name string) (*os.File, error) {
	st, err := os.Lstat(name)
	if errors.Is(err, fs.ErrNotExist) {
		p, err := write(name, func(w *os.File) error {
			at, err := w.Stat()
			if err == nil {
				_, err = io.WriteString(w, mark(at))
			}
			return err
		}, 0o600, nil)
		if err != nil {
			return nil, err
		}
		defer p.remove()
		if err = placeNew(p.name, name); err != nil && !errors.Is(err, fs.ErrExist) {
			return nil, err
		}
	} else if err != nil {
		return nil, err
	} else if !st.Mode().IsRegular() {
		return nil, occupied(name)
	}
	// It may be gone again: the caller retries.
	return os.OpenFile(name, os.O_RDWR, 0)
}

func mark(st fs.FileInfo) string {
	return "sheets lock v1 " + fileID(st) + "\n"
}

// recoverPassing runs only with the lock held and the lock file still in
// place. File identities keep a copied lock or a reused name from vouching
// for another file. A swap may already have put a workbook under that name:
// leave it alone, as it may be somebody else's save.
func recoverPassing(f *os.File, st fs.FileInfo) error {
	data, err := io.ReadAll(io.LimitReader(f, 512))
	if err != nil {
		return err
	}
	rest, ok := strings.CutPrefix(string(data), mark(st))
	if !ok || names(st) != 1 || st.Size() > 512 {
		return occupied(f.Name())
	}
	name, id, found := strings.Cut(rest, " ")
	if found && strings.HasPrefix(name, ".sheets-") && strings.HasSuffix(name, ".new") && filepath.Base(name) == name {
		tmp := filepath.Join(filepath.Dir(f.Name()), name)
		if at, err := os.Lstat(tmp); err == nil && at.Mode().IsRegular() && id != "" && id == fileID(at) {
			passing{tmp, at}.remove()
		}
	}
	return nil
}

func (c *Claim) remember(p passing) error {
	if c.lock == nil {
		return nil
	}
	st, err := c.lock.Stat()
	if err != nil {
		return err
	}
	record := fmt.Sprintf("%s %s", filepath.Base(p.name), fileID(p.own))
	n := int64(len(mark(st)))
	if _, err := c.lock.WriteAt([]byte(record), n); err != nil {
		return err
	}
	return c.lock.Truncate(n + int64(len(record)))
}
