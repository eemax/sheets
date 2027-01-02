package claim

import (
	"errors"
	"os"
	"path/filepath"
	"testing"
)

// Exchange replaces the file that was looked at, and puts back one that came in the very
// moment of it.
func TestExchange(t *testing.T) {
	for _, there := range []string{"the same", "another", "another at once", "gone"} {
		t.Run(there, func(t *testing.T) {
			dir := t.TempDir()
			mine, place := filepath.Join(dir, "mine"), filepath.Join(dir, "place")
			if err := errors.Join(os.WriteFile(mine, []byte("mine"), 0o644), os.WriteFile(place, []byte("was"), 0o644)); err != nil {
				t.Fatal(err)
			}
			if err := swap(mine, mine); errors.Is(err, errors.ErrUnsupported) && there == "another at once" {
				t.Skip("no two files trade names at once here")
			}
			was, err := os.Lstat(place)
			if err != nil {
				t.Fatal(err)
			}
			arrive := func() {
				if err := errors.Join(os.WriteFile(place+"2", []byte("theirs"), 0o644), os.Rename(place+"2", place)); err != nil {
					t.Fatal(err)
				}
			}
			want := "theirs"
			switch there {
			case "the same":
				want = "mine"
			case "another":
				arrive()
			case "gone":
				want = ""
				os.Remove(place)
			default:
				trade = func(a, b string) error {
					if arrive != nil {
						arrive()
						arrive = nil
					}
					return swap(a, b)
				}
				defer func() { trade = swap }()
			}
			if ok, err := Exchange(mine, place, was); err != nil || ok != (want == "mine") {
				t.Errorf("%v, %v", ok, err)
			}
			if b, _ := os.ReadFile(place); string(b) != want {
				t.Errorf("there is %q", b)
			}
			if b, _ := os.ReadFile(mine); want != "mine" && string(b) != "mine" {
				t.Errorf("under the caller's name is %q", b)
			}
		})
	}
}
