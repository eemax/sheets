package claim

import (
	"os"
	"path/filepath"
	"testing"
)

// Only the file that was looked at goes, not one put in its place since, nor what a link leads to.
func TestRemove(t *testing.T) {
	dir := t.TempDir()
	path, other := filepath.Join(dir, "note"), filepath.Join(dir, "other")
	put := func(at, text string) os.FileInfo {
		t.Helper()
		if err := os.WriteFile(at, []byte(text), 0o600); err != nil {
			t.Fatal(err)
		}
		st, err := os.Lstat(at)
		if err != nil {
			t.Fatal(err)
		}
		return st
	}
	was := put(path, "ours")
	put(other, "somebody's")
	if err := os.Rename(other, path); err != nil {
		t.Fatal(err)
	}
	if err := Remove(path, was); err == nil {
		t.Error("it took another file away")
	}
	if b, _ := os.ReadFile(path); string(b) != "somebody's" {
		t.Errorf("there is %q", b)
	}
	st, err := os.Lstat(path)
	if err != nil {
		t.Fatal(err)
	}
	if err := Remove(path, st); err != nil {
		t.Error(err)
	}
	if files, _ := os.ReadDir(dir); len(files) != 0 {
		t.Errorf("left: %v", files)
	}
	if err := Remove(path, st); err == nil {
		t.Error("nothing there, and nothing said")
	}
}
