package main

import (
	"compress/gzip"
	"context"
	"io"
	"net/http"
	"net/http/httptest"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/update"
)

// The files of four releases, one made from the other: each is read as an installed copy
// reads it, and the one that mended damage stays known.
func TestFilesOfReleases(t *testing.T) {
	dir := t.TempDir()
	anySource(t)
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

func anySource(t *testing.T) {
	was := source
	source = func(update.Version) error { return nil }
	t.Cleanup(func() { source = was })
}

func version(t *testing.T, s string) update.Version {
	v, ok := update.ParseVersion(s)
	if !ok {
		t.Fatal(s)
	}
	return v
}

// What the script makes is what an installed copy can use: served as a release's files are,
// an update reads the latest version, fetches the program, and that answers.
func TestReleaseIsInstalled(t *testing.T) {
	if runtime.GOOS == "windows" {
		t.Skip("sheets does not replace itself there")
	}
	anySource(t)
	defer func(was int) { level = was }(level)
	level = gzip.BestSpeed
	dist := filepath.Join(t.TempDir(), "dist")
	if err := run([]string{"--version", "v0.1.2", "--kind", "ordinary", "--previous", "none", "--build", runtime.GOOS + "/" + runtime.GOARCH, "--out", dist}, io.Discard); err != nil {
		t.Fatal(err)
	}
	mux := http.NewServeMux()
	mux.Handle("/releases/latest/download/", http.StripPrefix("/releases/latest/download/", http.FileServer(http.Dir(dist))))
	mux.Handle("/releases/download/v0.1.2/", http.StripPrefix("/releases/download/v0.1.2/", http.FileServer(http.Dir(dist))))
	s := httptest.NewServer(mux)
	defer s.Close()
	defer func(was string) { update.Base = was }(update.Base)
	update.Base = s.URL
	l, err := update.Read(context.Background(), "")
	if err != nil || l.Version.String() != "v0.1.2" {
		t.Fatal(l, err)
	}
	path := filepath.Join(t.TempDir(), "sheets")
	if err := os.WriteFile(path, []byte("#!/bin/sh\necho '{\"version\":\"v0.1.1\"}'\n"), 0o755); err != nil {
		t.Fatal(err)
	}
	c := update.Copy{Version: version(t, "v0.1.1"), Way: update.Released, Path: path, Called: path}
	if _, err := c.Update(context.Background(), l.Version, 0); err != nil {
		t.Fatal(err)
	}
	if out, err := exec.Command(path, "--version").Output(); err != nil || string(out) != "sheets version v0.1.2\n" {
		t.Errorf("%q, %v", out, err)
	}
}

// Only the commit that the tag names, with nothing beside it, is made into a release.
func TestReleaseSource(t *testing.T) {
	dir := t.TempDir()
	t.Chdir(dir)
	for _, name := range os.Environ() { // of a hook that runs this
		if name, _, _ = strings.Cut(name, "="); strings.HasPrefix(name, "GIT_") {
			t.Setenv(name, "")
			os.Unsetenv(name)
		}
	}
	git := func(args ...string) {
		t.Helper()
		if out, err := exec.Command("git", append([]string{"-c", "user.name=a", "-c", "user.email=a@example.com", "-c", "commit.gpgsign=false", "-c", "core.hooksPath=/dev/null"}, args...)...).CombinedOutput(); err != nil {
			t.Fatalf("%v: %s", args, out)
		}
	}
	refused := func(what, says string) {
		t.Helper()
		if err := source(version(t, "v0.1.2")); err == nil || !strings.Contains(err.Error(), says) {
			t.Errorf("%s: %v", what, err)
		}
	}
	git("init", "-q")
	git("commit", "-q", "--allow-empty", "-m", "one")
	refused("no tag", "there is no tag v0.1.2")
	git("update-ref", "refs/tags/v0.1.2", "HEAD")
	if err := source(version(t, "v0.1.2")); err != nil {
		t.Error(err)
	}
	os.WriteFile("new.go", nil, 0o644)
	refused("a file beside", "has changes of its own")
	os.Remove("new.go")
	git("commit", "-q", "--allow-empty", "-m", "two")
	refused("another commit", "is on another commit")
}
