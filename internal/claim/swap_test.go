package claim

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"testing"
)

// Another program that saves in the very moment a command does keeps what it saved, however
// often, and the command says that the file changed.
func TestSavedInTheSameMoment(t *testing.T) {
	for _, there := range []bool{true, false} {
		for times := range 4 {
			dir := t.TempDir()
			at := filepath.Join(dir, "book.xlsx")
			if there {
				if err := os.WriteFile(at, []byte("first"), 0o644); err != nil {
					t.Fatal(err)
				}
			}
			if err := swap(at, at); there && errors.Is(err, errors.ErrUnsupported) {
				t.Skip("no two files trade names at once here")
			}
			last := "first"
			came := 0
			between = func() {
				if came == times {
					return
				}
				came++
				last = fmt.Sprintf("theirs %d", came)
				beside := filepath.Join(dir, "theirs")
				if err := os.WriteFile(beside, []byte(last), 0o644); err != nil {
					t.Fatal(err)
				}
				if err := os.Rename(beside, at); err != nil {
					t.Fatal(err)
				}
			}
			told := false
			// Get past the final metadata check too, so the exchange
			// itself and putting another program's file back are tested.
			if there {
				arrive := between
				between = func() {}
				trade = func(a, b string) error {
					arrive()
					return swap(a, b)
				}
			}
			err := Save(at, func([]byte) ([]byte, error) { return []byte("ours"), nil }, func(_, _ []byte) { told = true })
			between = func() {}
			trade = swap
			var busy *Busy
			if times == 0 {
				last = "ours"
			}
			if errors.As(err, &busy) == (times == 0) || told != (times == 0) {
				t.Errorf("there %v, %d saves beside: %v, told %v", there, times, err, told)
			}
			if got, _ := os.ReadFile(at); string(got) != last {
				t.Errorf("there %v, %d saves beside: the file is %q, want %q", there, times, got, last)
			}
			if files, _ := os.ReadDir(dir); len(files) != 1 {
				t.Errorf("there %v, %d saves beside: left %v", there, times, files)
			}
		}
	}
}

// A file taken away in that moment stays away.
func TestTakenAwayInTheSameMoment(t *testing.T) {
	if runtime.GOOS != "darwin" && runtime.GOOS != "linux" {
		t.Skip("no two files trade names at once here")
	}
	at := filepath.Join(t.TempDir(), "book.xlsx")
	if err := os.WriteFile(at, []byte("first"), 0o644); err != nil {
		t.Fatal(err)
	}
	between = func() { os.Remove(at) }
	defer func() { between = func() {} }()
	err := Save(at, func([]byte) ([]byte, error) { return []byte("ours"), nil }, nil)
	if busy := (*Busy)(nil); !errors.As(err, &busy) {
		t.Errorf("%v", err)
	}
	if _, err := os.Stat(at); err == nil {
		t.Error("the file is back")
	}
}
