package claim

import (
	"errors"
	"io/fs"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func draft(t *testing.T, c *Claim) passing {
	t.Helper()
	p, err := write(c.path, func(f *os.File) error { _, err := f.WriteString("keep"); return err }, 0o600, c)
	if err != nil {
		t.Fatal(err)
	}
	// As if killed: the lock remains, but the OS lets go.
	c.lock.Close()
	c.lock = nil
	c.Release()
	return p
}

func TestLockIdentityChanges(t *testing.T) {
	for _, how := range []string{"copy", "remount"} {
		t.Run(how, func(t *testing.T) {
			book := filepath.Join(t.TempDir(), "list.csv")
			name := beside(book, ".sheets-lock")
			c, err := Take(book, 0)
			if err != nil {
				t.Fatal(err)
			}
			first := draft(t, c)
			data, err := os.ReadFile(name)
			if err != nil {
				t.Fatal(err)
			}
			if how == "copy" {
				// A different inode with the very same record. Leave the
				// actual draft in place to catch trusting its ID alone.
				if err := os.Rename(name, name+".old"); err != nil {
					t.Fatal(err)
				}
			} else {
				old := fileID(now(name))
				if old == "" {
					t.Skip("no device and inode")
				}
				// Change just the device number.
				_, ino, _ := strings.Cut(old, ":")
				data = []byte(strings.Replace(string(data), old, "abcd:"+ino, 1))
			}
			if err := os.WriteFile(name, data, 0o600); err != nil {
				t.Fatal(err)
			}
			c, err = Take(book, 0)
			if err != nil {
				t.Fatal(err)
			}
			checkHeld(t, book)
			keep(t, first.name)
			// It must now vouch for its own draft, with the new ID.
			second := draft(t, c)
			c, err = Take(book, 0)
			if err != nil {
				t.Fatal(err)
			}
			c.Release()
			keep(t, first.name)
			if now(name) != nil || fileID(second.own) != "" && now(second.name) != nil {
				t.Error("left the stale lock or the new draft behind")
			}
		})
	}
}

func TestLockBeforeMark(t *testing.T) {
	book := filepath.Join(t.TempDir(), "list.csv")
	name := beside(book, ".sheets-lock")
	f, err := os.OpenFile(name, os.O_CREATE|os.O_EXCL|os.O_RDWR, 0o644)
	if err != nil {
		t.Fatal(err)
	}
	c, err := Take(book, 0)
	if err != nil {
		f.Close()
		t.Fatal(err)
	}
	if _, err = f.WriteString("sheets lock v1 \n"); err != nil {
		f.Close()
		c.Release()
		t.Skip(err)
	}
	f.Close()
	checkHeld(t, book)
	c.Release()
	if now(name) != nil {
		t.Error("left a marked lock behind")
	}
}

func TestLockIsAnotherNameOfBook(t *testing.T) {
	book := filepath.Join(t.TempDir(), "list.csv")
	name := beside(book, ".sheets-lock")
	if err := os.WriteFile(book, []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := os.Link(book, name); err != nil {
		t.Skip(err)
	}
	c, err := Take(book, 0)
	if err != nil {
		t.Fatal(err)
	}
	checkHeld(t, book)
	c.Release()
	keep(t, book)
	keep(t, name)
}

func TestPrivateLock(t *testing.T) {
	book := filepath.Join(t.TempDir(), "list.csv")
	name := beside(book, ".sheets-lock")
	if err := os.WriteFile(name, []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := os.Chmod(name, 0); err != nil {
		t.Fatal(err)
	}
	if f, err := os.Open(name); err == nil {
		f.Close()
		t.Skip("can read a private file")
	}
	if c, err := Take(book, 0); !errors.As(err, new(*Busy)) {
		if c != nil {
			c.Release()
		}
		t.Fatalf("a private lock should wait, got %v", err)
	}
	if err := os.Chmod(name, 0o444); err != nil {
		t.Fatal(err)
	}
	c, err := Take(book, 0)
	if err != nil {
		t.Fatal(err)
	}
	checkHeld(t, book)
	err = Save(book, func([]byte) ([]byte, error) { return []byte("keep"), nil }, nil)
	c.Release()
	if err != nil {
		t.Fatal(err)
	}
	keep(t, name)
	keep(t, book)
}

func TestLockNoLongerMarked(t *testing.T) {
	book := filepath.Join(t.TempDir(), "list.csv")
	c, err := Take(book, 0)
	if err != nil {
		t.Fatal(err)
	}
	name := c.lock.Name()
	if err := os.WriteFile(name, []byte("keep"), 0o600); err != nil {
		c.Release()
		t.Skip(err)
	}
	err = Save(book, func([]byte) ([]byte, error) { return []byte("ours"), nil }, nil)
	c.Release()
	if err == nil {
		t.Error("saved after the lock was changed")
	}
	keep(t, name)
}

func TestWithoutOSLocks(t *testing.T) {
	old := takeLock
	t.Cleanup(func() { takeLock = old })
	takeLock = func(*os.File) (bool, error) { return false, errors.ErrUnsupported }
	book := filepath.Join(t.TempDir(), "book.csv")
	name := beside(book, ".sheets-lock")
	c, err := Take(book, 0)
	if err != nil {
		t.Fatal(err)
	}
	if other, err := Take(book, 0); !errors.As(err, new(*Busy)) {
		if other != nil {
			other.Release()
		}
		t.Fatalf("let another writer in: %v", err)
	}
	err = Save(book, func([]byte) ([]byte, error) { return []byte("ours"), nil }, nil)
	c.Release()
	if err != nil || now(name) != nil {
		t.Fatalf("save: %v, lock: %v", err, now(name))
	}
	if err := os.WriteFile(name, []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	c, err = Take(book, 0)
	if err != nil {
		t.Fatal(err)
	}
	if _, err := Read(book); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(book, []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	err = Save(book, func([]byte) ([]byte, error) { return []byte("ours"), nil }, nil)
	c.Release()
	if !errors.As(err, new(*Busy)) {
		t.Fatalf("missed another program's change: %v", err)
	}
	keep(t, book)
	keep(t, name)
	// An actual I/O failure is not permission to carry on lockless.
	takeLock = func(*os.File) (bool, error) { return false, fs.ErrInvalid }
	if c, err := Take(book, 0); !errors.Is(err, fs.ErrInvalid) {
		if c != nil {
			c.Release()
		}
		t.Fatalf("ignored a lock failure: %v", err)
	}
}

func TestIncompleteLock(t *testing.T) {
	for _, data := range []string{"", "sheets", "someone else's"} {
		p := filepath.Join(t.TempDir(), "draft")
		f, err := os.Create(p)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := f.WriteString(data); err != nil {
			t.Fatal(err)
		}
		ours := data != "someone else's"
		n := len(data)
		if !ours {
			n = 0
		}
		discardIncomplete(f, n)
		if _, err := os.Stat(p); errors.Is(err, fs.ErrNotExist) != ours {
			t.Errorf("%q: %v", data, err)
		}
	}
}
