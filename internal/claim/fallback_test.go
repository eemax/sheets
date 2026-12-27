package claim

import (
	"errors"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"testing"
)

// As on FAT: no exclusive rename, exchange or link, and empty drafts
// identified differently from the files they become on the first write.
func TestWithoutExclusiveRename(t *testing.T) {
	no := func(string, string) error { return errors.ErrUnsupported }
	placeExclusive, link, trade = no, no, no
	t.Cleanup(func() {
		placeExclusive, link, trade = place, os.Link, swap
		draftInfo = (*os.File).Stat
	})
	empty := filepath.Join(t.TempDir(), "empty")
	if err := os.WriteFile(empty, nil, 0o600); err != nil {
		t.Fatal(err)
	}
	was := now(empty)
	draftInfo = func(f *os.File) (fs.FileInfo, error) {
		st, err := f.Stat()
		if err == nil && st.Size() == 0 {
			return was, nil
		}
		return st, err
	}
	t.Run("neighbours", TestNeighbours)
	t.Run("concurrent", TestCreateDoesNotReplace)
	t.Run("interrupt", TestPassingFilesAfterInterruption)
	t.Run("lock", TestLockIdentityChanges)
	t.Run("links", TestNewBookDoesNotFollowLinks)
	t.Run("update", TestRefreshOnlyReplacesWhatItSaw)
	t.Run("lockless", TestWithoutOSLocks)
	t.Run("failed", func(t *testing.T) {
		dir := t.TempDir()
		err := Create(filepath.Join(dir, "out.csv"), func(w io.Writer) error {
			if _, err := io.WriteString(w, "part"); err != nil {
				t.Fatal(err)
			}
			return io.ErrShortWrite
		})
		if left, _ := os.ReadDir(dir); !errors.Is(err, io.ErrShortWrite) || len(left) != 0 {
			t.Errorf("failed write: %v, left %v", err, left)
		}
	})
	t.Run("export", func(t *testing.T) {
		dir := t.TempDir()
		book := filepath.Join(dir, "out.csv")
		c, err := Take(book, 0)
		if err != nil {
			t.Fatal(err)
		}
		checkHeld(t, book)
		err = SaveNew(book, func([]byte) ([]byte, error) { return []byte("keep"), nil }, nil)
		c.Release()
		if err != nil {
			t.Fatal(err)
		}
		keep(t, book)
		if left, _ := os.ReadDir(dir); len(left) != 1 {
			t.Errorf("left %v", left)
		}
	})
	t.Run("arrived", func(t *testing.T) {
		book := filepath.Join(t.TempDir(), "out.csv")
		between = func() {
			if err := os.WriteFile(book, []byte("keep"), 0o600); err != nil {
				t.Fatal(err)
			}
		}
		defer func() { between = func() {} }()
		err := SaveNew(book, func([]byte) ([]byte, error) { return []byte("ours"), nil }, nil)
		if !errors.As(err, new(*Busy)) {
			t.Fatalf("missed the arrival of another file: %v", err)
		}
		keep(t, book)
	})
	t.Run("during", func(t *testing.T) {
		for _, replaced := range []bool{false, true} {
			dir := t.TempDir()
			out := filepath.Join(dir, "out.csv")
			copyNew = func(dst io.Writer, src io.Reader) (int64, error) {
				if replaced {
					if err := os.Rename(out, out+".aside"); err != nil {
						t.Skip(err)
					}
					if err := os.WriteFile(out, []byte("keep"), 0o600); err != nil {
						t.Fatal(err)
					}
				}
				return io.CopyN(dst, src, 1) // short copy
			}
			defer func() { copyNew = io.Copy }()
			err := Create(out, func(w io.Writer) error { _, err := io.WriteString(w, "ours"); return err })
			if !errors.Is(err, io.ErrUnexpectedEOF) {
				t.Fatal(err)
			}
			if replaced {
				keep(t, out)
			} else if left, _ := os.ReadDir(dir); len(left) != 0 {
				t.Errorf("left %v", left)
			}
		}
	})
}
