//go:build darwin || linux

package claim

import (
	"errors"
	"io"
	"os"
	"path/filepath"
	"testing"

	"golang.org/x/sys/unix"
)

// A tag can arrive after we prepared the draft without changing the
// workbook's bytes, size or modification time.
func TestAttributesAtPublication(t *testing.T) {
	dir := t.TempDir()
	name := filepath.Join(dir, "list.csv")
	if err := os.WriteFile(name, []byte("keep"), 0600); err != nil {
		t.Fatal(err)
	}
	c, err := Take(name, 0)
	if err != nil {
		t.Fatal(err)
	}
	defer c.Release()
	was := now(name)
	between = func() {
		if err := unix.Setxattr(name, "user.tag", []byte("new"), 0); errors.Is(err, unix.ENOTSUP) {
			t.Skip(err)
		} else if err != nil {
			t.Fatal(err)
		}
		if sameAttributes(was, now(name)) {
			t.Skip("disk did not advance the change time")
		}
	}
	defer func() { between = func() {} }()
	err = Save(name, func([]byte) ([]byte, error) { return []byte("ours"), nil },
		func(_, _ []byte) { t.Error("told of a save") })
	if !errors.As(err, new(*Busy)) || c.Saved() {
		t.Fatalf("missed the other change: %v", err)
	}
	c.Release()
	keep(t, name)
	if left, _ := os.ReadDir(dir); len(left) != 1 {
		t.Fatalf("left %v", left)
	}
}

func TestAttributesThroughLinks(t *testing.T) {
	dir := t.TempDir()
	name := filepath.Join(dir, "list.csv")
	if err := os.WriteFile(name, []byte("old"), 0600); err != nil {
		t.Fatal(err)
	}
	if err := unix.Setxattr(name, "user.tag", []byte("tag"), 0); errors.Is(err, unix.ENOTSUP) {
		t.Skip(err)
	} else if err != nil {
		t.Fatal(err)
	}
	sym, hard := name+".sym", name+".hard"
	if err := os.Symlink(name, sym); err != nil {
		t.Fatal(err)
	}
	check := func(file, want string) {
		t.Helper()
		buf := make([]byte, 3)
		if _, err := unix.Getxattr(file, "user.tag", buf); err != nil || string(buf) != "tag" {
			t.Errorf("lost tag on %s: %v", file, err)
		}
		if got, err := os.ReadFile(file); err != nil || string(got) != want {
			t.Errorf("%s: got %q, %v; want %q", file, got, err, want)
		}
	}
	edit := func(b []byte) ([]byte, error) { return append(b, '!'), nil }
	if err := Save(sym, edit, nil); err != nil {
		t.Fatal(err)
	}
	check(name, "old!")
	if err := os.Link(name, hard); err != nil {
		t.Fatal(err)
	}
	if err := Save(hard, edit, nil); err != nil {
		t.Fatal(err)
	}
	check(sym, "old!!")
	// Publish replaces only the name requested, not both links.
	if err := Publish(name, now(name), func(w io.Writer) error {
		_, err := io.WriteString(w, "new")
		return err
	}); err != nil {
		t.Fatal(err)
	}
	check(sym, "new")
	check(hard, "old!!")
}
