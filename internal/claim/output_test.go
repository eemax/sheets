package claim

import (
	"errors"
	"io"
	"os"
	"path/filepath"
	"sync"
	"testing"
)

func keep(t *testing.T, name string) {
	t.Helper()
	if got, err := os.ReadFile(name); err != nil || string(got) != "keep" {
		t.Errorf("%s: %q, %v", name, got, err)
	}
}

func TestNeighbours(t *testing.T) {
	book := filepath.Join(t.TempDir(), "list.csv")
	tmp, lock := beside(book, ".sheets-new"), beside(book, ".sheets-lock")
	for _, name := range []string{book, tmp} {
		if err := os.WriteFile(name, []byte("keep"), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	c, err := Take(book, 0)
	if err != nil {
		t.Fatal(err)
	}
	if err := Save(book, func(b []byte) ([]byte, error) { return append(b, '!'), nil }, nil); err != nil {
		t.Fatal(err)
	}
	c.Release()
	keep(t, tmp)
	if got, _ := os.ReadFile(book); string(got) != "keep!" {
		t.Fatalf("edit gave %q", got)
	}
	for _, s := range []string{"keep", "", "sheets lock v1 copied\n", "sheets lock v1 1:2\nkeep"} {
		if err := os.WriteFile(lock, []byte(s), 0o600); err != nil {
			t.Fatal(err)
		}
		c, err := Take(book, 0)
		if err != nil {
			t.Fatal(err)
		}
		checkHeld(t, book)
		err = Save(book, func(b []byte) ([]byte, error) { return append(b, '!'), nil }, nil)
		c.Release()
		if err != nil {
			t.Fatal(err)
		}
		if got, err := os.ReadFile(lock); err != nil || string(got) != s {
			t.Fatalf("lock: %q, %v", got, err)
		}
	}
}

// Try the OS lock itself, not just the list of claims in this process.
func checkHeld(t *testing.T, book string) {
	t.Helper()
	other := &Claim{path: book}
	if free, err := other.try(); err != nil || free {
		other.unlock()
		t.Fatalf("lock not held: free %t, err %v", free, err)
	}
}

func TestPassingFilesAfterInterruption(t *testing.T) {
	for _, taken := range []bool{false, true} {
		book := filepath.Join(t.TempDir(), "list.csv")
		c, err := Take(book, 0)
		if err != nil {
			t.Fatal(err)
		}
		p, err := write(book, func(f *os.File) error { _, err := f.WriteString("draft"); return err }, 0o600, c)
		if err != nil {
			t.Fatal(err)
		}
		// The process dies. Only the OS lets go; the next command finds
		// the lock and a passing file, perhaps changed since.
		c.lock.Close()
		c.lock = nil
		c.Release()
		if taken {
			if err := os.Rename(p.name, book); err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(p.name, []byte("keep"), 0o600); err != nil {
				t.Fatal(err)
			}
		}
		c, err = Take(book, 0)
		if err != nil {
			t.Fatal(err)
		}
		c.Release()
		if taken {
			keep(t, p.name)
		} else if left, _ := os.ReadDir(filepath.Dir(book)); len(left) != 0 && fileID(p.own) != "" {
			t.Errorf("left %v", left)
		}
	}
}

func TestCreateDoesNotReplace(t *testing.T) {
	out := filepath.Join(t.TempDir(), "page.html")
	err := Create(out, func(w io.Writer) error {
		if _, err := io.WriteString(w, "ours"); err != nil {
			return err
		}
		return os.WriteFile(out, []byte("keep"), 0o600)
	})
	if !errors.Is(err, os.ErrExist) {
		t.Errorf("file appeared during write: %v", err)
	}
	keep(t, out)
	other := out + ".new"
	var wg sync.WaitGroup
	var errs [8]error
	for i := range errs {
		wg.Go(func() {
			errs[i] = Create(other, func(w io.Writer) error { _, err := io.WriteString(w, "keep"); return err })
		})
	}
	wg.Wait()
	made := 0
	for _, err := range errs {
		if err == nil {
			made++
		} else if !errors.Is(err, os.ErrExist) && !errors.As(err, new(*Busy)) {
			t.Errorf("create: %v", err)
		}
	}
	keep(t, other)
	if left, _ := os.ReadDir(filepath.Dir(out)); len(left) != 2 || made != 1 {
		t.Errorf("made %d times, left %v", made, left)
	}
}

func TestNewBookDoesNotFollowLinks(t *testing.T) {
	dir := t.TempDir()
	book := filepath.Join(dir, "report.csv")
	target := filepath.Join(dir, "other.csv")
	if err := os.Symlink(target, book); err != nil {
		t.Skip(err)
	}
	if err := Create(book, func(w io.Writer) error { _, err := io.WriteString(w, "ours"); return err }); !errors.Is(err, os.ErrExist) {
		t.Fatalf("output at a dangling link: %v", err)
	}
	if err := SaveNew(book, func([]byte) ([]byte, error) { return []byte("ours"), nil }, nil); err == nil {
		t.Fatal("export followed or replaced a dangling link")
	}
	if _, err := os.Lstat(target); !os.IsNotExist(err) {
		t.Fatal("made a file under another name")
	}
	if to, err := os.Readlink(book); err != nil || to != target {
		t.Fatal("replaced the link")
	}
	if err := os.WriteFile(target, []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := Save(book, func(b []byte) ([]byte, error) { return append(b, '!'), nil }, nil); err != nil {
		t.Fatal(err)
	}
	if got, _ := os.ReadFile(target); string(got) != "keep!" {
		t.Errorf("edit through link: %q", got)
	}
}

func TestLockNameTakenDuringEdit(t *testing.T) {
	book := filepath.Join(t.TempDir(), "book.csv")
	c, err := Take(book, 0)
	if err != nil {
		t.Fatal(err)
	}
	name := c.lock.Name()
	if err := os.Rename(name, name+".elsewhere"); err != nil {
		c.Release()
		t.Skip(err)
	}
	if err := os.WriteFile(name, []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	c.Release()
	keep(t, name)
}

func TestRefreshOnlyReplacesWhatItSaw(t *testing.T) {
	out := filepath.Join(t.TempDir(), "topic.md")
	if err := os.WriteFile(out, []byte("old"), 0o600); err != nil {
		t.Fatal(err)
	}
	was, err := os.Lstat(out)
	if err != nil {
		t.Fatal(err)
	}
	err = Publish(out, was, func(w io.Writer) error {
		if _, err := io.WriteString(w, "ours"); err != nil {
			return err
		}
		return os.WriteFile(out, []byte("keep"), 0o600)
	})
	if !errors.As(err, new(*Busy)) {
		t.Errorf("changed during update: %v", err)
	}
	keep(t, out)
}
