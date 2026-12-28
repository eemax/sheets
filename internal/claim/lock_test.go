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

// Stop at both publication boundaries. Killing a writer immediately
// afterwards must leave an identifiable lock and, if present, a draft
// whose identity is already in that lock.
func TestClaimPublication(t *testing.T) {
	dir := Real(t.TempDir())
	book := filepath.Join(dir, "book.xlsx")
	name := beside(book, ".sheets-lock")
	temp := t.TempDir()
	for _, key := range []string{"TMPDIR", "TEMP", "TMP"} {
		t.Setenv(key, temp)
	}
	control := filepath.Join(dir, "direct")
	if err := os.WriteFile(control, nil, 0644); err != nil {
		t.Fatal(err)
	}
	var lockSeen, draftSeen bool
	placeExclusive = func(from, to string) error {
		if filepath.Dir(from) != temp || filepath.Dir(to) != dir {
			t.Fatalf("placement from %q to %q", from, to)
		}
		if to == name {
			b, err := os.ReadFile(from)
			if err != nil || string(b) != lockHeader {
				t.Fatalf("incomplete lock: %v", err)
			}
			if got, want := now(from).Mode().Perm(), now(control).Mode().Perm(); got != want {
				t.Fatalf("published lock mode %v, direct creation %v", got, want)
			}
			lockSeen = true
		} else if to != book {
			st, err := os.Stat(from)
			if err != nil || st.Size() != 0 {
				t.Fatalf("draft already holds data: %v", err)
			}
			b, err := os.ReadFile(name)
			m := lockText.FindStringSubmatch(string(b))
			if err != nil || m == nil || m[2] != filepath.Base(to) || m[3] != fileID(st) {
				t.Fatalf("unrecorded draft: %v", err)
			}
			draftSeen = true
		}
		return place(from, to)
	}
	t.Cleanup(func() { placeExclusive = place })
	c, err := Take(book, 0)
	if err != nil {
		t.Fatal(err)
	}
	defer c.Release()
	if _, err = write(book, func(f *os.File) error {
		if !c.tmp.isOurs() {
			t.Fatal("not in place before write")
		}
		_, err := f.WriteString("saved")
		return err
	}, 0600, c); err != nil {
		t.Fatal(err)
	}
	if !lockSeen || !draftSeen {
		t.Fatal("missing publication")
	}
}

// Simulate a kill after the exchange, before the writer removes the
// previous workbook. Neither file's identity alone proves its contents.
func TestInterruptedExchange(t *testing.T) {
	for _, other := range []string{"neither", "book", "draft"} {
		t.Run(other, func(t *testing.T) {
			book := filepath.Join(t.TempDir(), "list.csv")
			if err := os.WriteFile(book, []byte("old"), 0600); err != nil {
				t.Fatal(err)
			}
			was := now(book)
			c, err := Take(book, 0)
			if err != nil {
				t.Fatal(err)
			}
			defer c.Release()
			p, err := write(book, func(f *os.File) error { _, err := f.WriteString("new"); return err }, 0600, c)
			if err != nil {
				t.Fatal(err)
			}
			if err := c.beforeSwap(p, was, []byte("old"), []byte("new")); err != nil {
				t.Fatal(err)
			}
			if err := swap(p.name, book); err != nil {
				t.Skip(err)
			}
			c.lock.Close()
			c.lock = nil
			c.Release()
			if other != "neither" {
				name := book
				if other == "draft" {
					name = p.name
				}
				st := now(name)
				if err := os.WriteFile(name, []byte("xyz"), 0600); err != nil {
					t.Fatal(err)
				}
				if err := os.Chtimes(name, st.ModTime(), st.ModTime()); err != nil {
					t.Fatal(err)
				}
			}
			next, err := Take(book, 0)
			if err != nil {
				t.Fatal(err)
			}
			next.Release()
			if _, err := os.Lstat(p.name); other == "neither" && !errors.Is(err, fs.ErrNotExist) || other != "neither" && err != nil {
				t.Fatalf("old copy: %v", err)
			}
			want := "new"
			if other == "book" {
				want = "xyz"
			}
			if b, err := os.ReadFile(book); err != nil || string(b) != want {
				t.Fatalf("book: %q %v", b, err)
			}
		})
	}
}
