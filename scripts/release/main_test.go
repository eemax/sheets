package main

import (
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/update"
)

// The files of four releases, one made from the other: each is read as an installed copy
// reads it, and the one that mended damage stays known.
func TestFilesOfReleases(t *testing.T) {
	dir := t.TempDir()
	previous := "none"
	for i, x := range []struct{ version, kind, want string }{
		{"v0.1.1", "ordinary", "v0.1.1 2027-01-05 ordinary\n"},
		{"v0.1.2", "damage", "v0.1.2 2027-01-05 damage\n"},
		{"v0.1.3", "ordinary", "v0.1.3 2027-01-05 ordinary\nv0.1.2 2027-01-05 damage\n"},
		{"v0.2.0", "ordinary", "v0.2.0 2027-01-05 ordinary\nv0.1.2 2027-01-05 damage\n"},
	} {
		out := filepath.Join(dir, x.version)
		if err := run([]string{"--version", x.version, "--kind", x.kind, "--previous", previous, "--date", "2027-01-05", "--out", out}, io.Discard); err != nil {
			t.Fatal(err)
		}
		previous = filepath.Join(out, "latest.txt")
		data, err := os.ReadFile(previous)
		if err != nil || string(data) != x.want {
			t.Errorf("%d: %q, %v", i, data, err)
		}
		if l, ok := update.ParseFile(data); !ok || l.Version.String() != x.version {
			t.Errorf("%q is read as %v", data, l)
		}
	}
	for _, x := range []struct{ args, says string }{
		{"--version v0.1.2 --kind ordinary --previous " + previous, "does not come after v0.2.0"},
		{"--version v0.3.0 --previous none", "say --kind"},
		{"--version v0.3.0 --kind urgent --previous none", "say --kind"},
		{"--version v0.3.0 --kind damage", "give --previous"},
		{"--version v0.3.0-rc1 --kind damage --previous none", "not the version of a release"},
		{"--version v0.3.0 --kind damage --previous main.go", "is no latest.txt"},
	} {
		out := filepath.Join(dir, "refused")
		if err := run(append(strings.Fields(x.args), "--out", out), io.Discard); err == nil || !strings.Contains(err.Error(), x.says) {
			t.Errorf("%s: %v", x.args, err)
		}
		if _, err := os.Stat(out); err == nil {
			t.Errorf("%s: it made the folder", x.args)
		}
	}
}
