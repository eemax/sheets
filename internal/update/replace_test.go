package update

import (
	"bytes"
	"compress/gzip"
	"context"
	"crypto/sha256"
	"errors"
	"fmt"
	"io/fs"
	"net/http"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"slices"
	"strings"
	"syscall"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/claim"
	"github.com/eemax/sheets/internal/fault"
)

func answerWith(s string) http.HandlerFunc {
	return func(w http.ResponseWriter, r *http.Request) { fmt.Fprint(w, s) }
}

// program is a small sheets: it answers which version it is.
func program(version string) string {
	return "#!/bin/sh\necho '{\"version\":\"" + version + "\"}'\n" + strings.Repeat("# as long as a program\n", 1000)
}

func oldAt(path string) Copy {
	is, _ := os.Lstat(path)
	return Copy{Version: v("v0.1.0"), Way: Released, Path: path, Called: path, is: is}
}

func putOld(t *testing.T) string {
	t.Helper()
	path := filepath.Join(t.TempDir(), "bin [1]", "sheets")
	os.MkdirAll(filepath.Dir(path), 0o755)
	if err := os.WriteFile(path, []byte(program("v0.1.0")), 0o751); err != nil {
		t.Fatal(err)
	}
	return path
}

func packed(s string) []byte {
	var b bytes.Buffer
	z := gzip.NewWriter(&b)
	z.Write([]byte(s))
	z.Close()
	return b.Bytes()
}

// release serves v0.1.2, whose program is as given, its checksum that of sum.
func release(t *testing.T, program, sum []byte, cut bool) {
	name := Program(v("v0.1.2"), runtime.GOOS, runtime.GOARCH)
	serving(t, func(w http.ResponseWriter, r *http.Request) {
		switch strings.TrimPrefix(r.URL.Path, "/releases/download/v0.1.2/") {
		case Sums:
			fmt.Fprintf(w, "%x  other.gz\n%x  %s\n", sha256.Sum256(nil), sha256.Sum256(sum), name)
		case name:
			if cut {
				w.Header().Set("Content-Length", fmt.Sprint(len(program)))
				program = program[:len(program)/2]
			}
			w.Write(program)
		default:
			http.NotFound(w, r)
		}
	})
}

// works wants a whole program in its place, and nothing of an update beside it.
func works(t *testing.T, path, version string) {
	t.Helper()
	is, err := answer(context.Background(), path)
	if err != nil || is.String() != version {
		t.Errorf("%s answers %v, %v; want %s", path, is, err, version)
	}
	if b, _ := os.ReadFile(path); string(b) != program(version) {
		t.Errorf("the program is not whole")
	}
	if files, _ := os.ReadDir(filepath.Dir(path)); len(files) != 1 {
		t.Errorf("beside it: %v", files)
	}
}

func TestUpdate(t *testing.T) {
	good := packed(program("v0.1.2"))
	for name, x := range map[string]struct {
		program, sum []byte
		cut          bool
		says         string
	}{
		"good":             {good, good, false, ""},
		"cut short":        {good, good, true, "could not be fetched whole: it broke off"},
		"another checksum": {good, packed("x"), false, "not what the release's checksum says"},
		"another version":  {packed(program("v0.1.3")), nil, false, "did not answer as v0.1.2"},
		"no program":       {packed("\x00\x01"), nil, false, "did not answer as v0.1.2"},
		"not packed":       {[]byte("text"), nil, false, "could not be unpacked"},
	} {
		t.Run(name, func(t *testing.T) {
			if x.sum == nil {
				x.sum = x.program
			}
			release(t, x.program, x.sum, x.cut)
			path := putOld(t)
			_, err := oldAt(path).Update(context.Background(), v("v0.1.2"), 0)
			if x.says == "" {
				if err != nil {
					t.Fatal(err)
				}
				works(t, path, "v0.1.2")
				if st, _ := os.Stat(path); st.Mode().Perm() != 0o751 {
					t.Errorf("its mode is %v", st.Mode())
				}
				return
			}
			if err == nil || !strings.Contains(err.Error(), x.says) || !strings.Contains(err.Error(), "nothing was changed") {
				t.Errorf("says %v", err)
			}
			works(t, path, "v0.1.0")
		})
	}
}

func TestUpdateRefuses(t *testing.T) {
	release(t, packed(program("v0.1.2")), packed(program("v0.1.2")), false)
	path := putOld(t)
	for name, x := range map[string]struct {
		c       Copy
		to      string
		command string
	}{
		"a downgrade":   {Copy{Version: v("v0.1.3"), Way: Released, Path: path}, "v0.1.2", ""},
		"the same":      {Copy{Version: v("v0.1.2"), Way: Released, Path: path}, "v0.1.2", ""},
		"in an app":     {Copy{Version: v("v0.1.0"), Way: InApp, Path: path}, "v0.1.2", ""},
		"managed":       {Copy{Version: v("v0.1.0"), Way: Managed, Path: path}, "v0.1.2", ""},
		"a checkout":    {Copy{Version: v("v0.1.0"), Way: Other, Path: path}, "v0.1.2", "go install " + Module + "@v0.1.2"},
		"no such files": {oldAt(path), "v0.1.9", "go install " + Module + "@v0.1.9"},
	} {
		_, err := x.c.Update(context.Background(), v(x.to), 0)
		if err == nil || !strings.Contains(err.Error(), "nothing was changed") || !strings.HasSuffix(err.Error(), x.command) {
			t.Errorf("%s: %v", name, err)
		}
		works(t, path, "v0.1.0")
	}
	// A folder that may not be written in.
	dir := filepath.Dir(path)
	os.Chmod(dir, 0o555)
	began := time.Now()
	_, err := oldAt(path).Update(context.Background(), v("v0.1.2"), time.Minute)
	os.Chmod(dir, 0o755)
	if c := (*Cannot)(nil); !errors.As(err, &c) || !strings.Contains(c.Why, "no permission") || time.Since(began) > 20*time.Second {
		t.Errorf("no permission: %v after %v", err, time.Since(began))
	}
	works(t, path, "v0.1.0")
}

func TestWayOf(t *testing.T) {
	for path, want := range map[string]Way{
		"/Applications/Any Name.app/Contents/Resources/bin/sheets": InApp, "/x/y.app/sheets": Other, "/opt/homebrew/Cellar/sheets/0.1.0/bin/sheets": Managed,
		"/nix/store/abc-sheets/bin/sheets": Managed, "/usr/local/bin/sheets": Other,
	} {
		if got := wayOf("/usr/local/bin/sheets", path); got != want {
			t.Errorf("%s: %v", path, got)
		}
	}
}

// What does not answer from its place goes, and the old one comes back.
func TestUpdatePutBack(t *testing.T) {
	// It answers in the folder it is tried in, and nowhere else.
	shy := "#!/bin/sh\ncase \"$0\" in *" + draft + "*) echo '{\"version\":\"v0.1.2\"}';; *) exit 1;; esac\n"
	release(t, packed(shy), packed(shy), false)
	path := putOld(t)
	if _, err := oldAt(path).Update(context.Background(), v("v0.1.2"), 0); err == nil || !strings.Contains(err.Error(), "v0.1.0 was put back") {
		t.Error(err)
	}
	works(t, path, "v0.1.0")
}

func TestReplacedMeanwhile(t *testing.T) {
	good := packed(program("v0.1.2"))
	release(t, good, good, false)
	path := putOld(t)
	defer func() { step = func(string) {} }()
	step = func(place string) {
		if place == "old kept" {
			os.Remove(path)
			os.WriteFile(path, []byte(program("v0.1.1")), 0o755)
		}
	}
	_, err := oldAt(path).Update(context.Background(), v("v0.1.2"), 0)
	if b := (*claim.Busy)(nil); !errors.As(err, &b) {
		t.Error(err)
	}
	works(t, path, "v0.1.1")
}

// What another puts in the program's place stays, whatever it is and whenever it comes: before
// the update began, while it works, or when the new one stands there and does not answer.
func TestWhatOthersPutThereStays(t *testing.T) {
	good := packed(program("v0.1.2"))
	shy := packed("#!/bin/sh\ncase \"$0\" in *" + draft + "*) echo '{\"version\":\"v0.1.2\"}';; *) exit 1;; esac\n")
	defer func() { step = func(string) {} }()
	for what, text := range map[string]string{"notes": "Personal notes\n", "an older one": program("v0.1.1"), "a newer one": program("v0.1.3"), "gone": ""} {
		for _, at := range []string{"before", "checksums read", "answered", "old kept", "in place"} {
			for name, serve := range map[string][]byte{"good": good, "shy": shy} {
				t.Run(what+", "+at+", "+name, func(t *testing.T) {
					release(t, serve, serve, false)
					path := putOld(t)
					c, put := oldAt(path), false
					arrive := func() {
						put = true
						if text == "" {
							os.Remove(path)
							return
						}
						if err := errors.Join(os.WriteFile(path+".new", []byte(text), 0o755), os.Rename(path+".new", path)); err != nil {
							t.Fatal(err)
						}
					}
					step = func(place string) {
						if place == at {
							arrive()
						}
					}
					if at == "before" {
						arrive()
					}
					d, err := c.Update(context.Background(), v("v0.1.2"), 0)
					if !put {
						t.Fatal("nothing was put there")
					}
					if what == "a newer one" {
						if err != nil || !d.Already || d.To != v("v0.1.3") {
							t.Errorf("says %+v, %v", d, err)
						}
					} else if b := (*claim.Busy)(nil); !errors.As(err, &b) || !strings.Contains(err.Error(), "was replaced by another program meanwhile") {
						t.Errorf("says %+v, %v", d, err)
					}
					if b, _ := os.ReadFile(path); string(b) != text {
						t.Errorf("there is %.40q now", b)
					}
					if files, _ := os.ReadDir(filepath.Dir(path)); len(files) != 1 && text != "" || len(files) != 0 && text == "" {
						t.Errorf("beside it: %v", files)
					}
				})
			}
		}
	}
	// It came before this looked, so it is the file this knows: but it is not what runs.
	step = func(string) {}
	release(t, good, good, false)
	path := putOld(t)
	os.WriteFile(path, []byte("Personal notes\n"), 0o755)
	if _, err := oldAt(path).Update(context.Background(), v("v0.1.2"), 0); err == nil || !strings.Contains(err.Error(), "does not answer as v0.1.0, which this is; nothing was changed") {
		t.Error(err)
	}
	if b, _ := os.ReadFile(path); string(b) != "Personal notes\n" {
		t.Errorf("there is %.40q now", b)
	}
}

// inProcess runs an update in a program of its own, with something to go wrong in it.
func inProcess(path, at string) (string, error) {
	cmd := exec.Command(os.Args[0])
	cmd.Env = append(os.Environ(), "UPDATE_TEST_AT="+at, "UPDATE_TEST_BASE="+Base, "UPDATE_TEST_PATH="+path)
	out, err := cmd.Output()
	return string(out), err
}

func TestKilledAtEachStep(t *testing.T) {
	good := packed(program("v0.1.2"))
	release(t, good, good, false)
	for at, want := range map[string]string{"checksums read": "v0.1.0", "fetched": "v0.1.0", "made": "v0.1.0", "answered": "v0.1.0",
		"old kept": "v0.1.0", "in place": "v0.1.2", "answered from its place": "v0.1.2"} {
		t.Run(at, func(t *testing.T) {
			path := putOld(t)
			if out, err := inProcess(path, at); err == nil {
				t.Fatalf("it was not killed: %s", out)
			}
			if is, err := answer(context.Background(), path); err != nil || is.String() != want {
				t.Fatalf("killed there it answers %v, %v", is, err)
			}
			if b, _ := os.ReadFile(path); string(b) != program(want) {
				t.Error("it is not whole")
			}
			// The next one is not in its way, and clears up after it.
			if out, err := inProcess(path, "nowhere"); err != nil || out != "<nil>\n" {
				t.Errorf("after it: %s, %v", out, err)
			}
			if want == "v0.1.0" {
				works(t, path, "v0.1.2")
			}
		})
	}
}

// No file may grow beyond 4 KB, as on a full disk; the program does not pack to less.
func TestUpdateDiskFull(t *testing.T) {
	large := program("v0.1.2")
	release(t, packed(large), packed(large), false)
	path := putOld(t)
	out, err := inProcess(path, "full")
	if err != nil || !strings.Contains(out, "nothing was changed") {
		t.Errorf("%s, %v", out, err)
	}
	works(t, path, "v0.1.0")
}

func TestTwoUpdates(t *testing.T) {
	good := packed(program("v0.1.2"))
	release(t, good, good, false)
	path := putOld(t)
	type is struct {
		out string
		err error
	}
	got := make([]is, 4)
	var all fault.Group
	for i := range got {
		all.Go("an update", func() { got[i].out, got[i].err = inProcess(path, "nowhere") })
	}
	all.Wait()
	for _, g := range got {
		if g.err != nil || g.out != "<nil>\n" {
			t.Errorf("%s, %v", g.out, g.err)
		}
	}
	works(t, path, "v0.1.2")
}

// As it goes for a copy Go installed: go makes the new one, and what it makes is asked too.
func TestUpdateWithGo(t *testing.T) {
	for name, x := range map[string]struct{ does, version, says string }{
		"good":    {"test \"$*\" = 'install " + Module + "@v0.1.2' && cp \"$FROM\" \"$GOBIN/sheets\"", "v0.1.2", ""},
		"fails":   {"echo Zsecret >&2; exit 1", "v0.1.0", "go did not install v0.1.2 (exit status 1); nothing was changed. To update: go install " + Module + "@v0.1.2"},
		"nothing": {"exit 0", "v0.1.0", "nothing was changed"},
	} {
		t.Run(name, func(t *testing.T) {
			path, tools := putOld(t), t.TempDir()
			from := filepath.Join(tools, "new")
			os.WriteFile(from, []byte(program("v0.1.2")), 0o755)
			os.WriteFile(filepath.Join(tools, "go"), []byte("#!/bin/sh\n"+x.does+"\n"), 0o755)
			t.Setenv("PATH", tools+":/usr/bin:/bin")
			t.Setenv("FROM", from)
			c := oldAt(path)
			c.Way = WithGo
			if cmd := c.Command(v("v0.1.2")); !strings.HasSuffix(cmd, " update") {
				t.Error(cmd)
			}
			_, err := c.Update(context.Background(), v("v0.1.2"), 0)
			if x.says == "" && err != nil || x.says != "" && (err == nil || !strings.Contains(err.Error(), x.says)) {
				t.Errorf("says %v", err)
			}
			works(t, path, x.version)
			t.Setenv("PATH", "/none")
			if cmd := c.Command(v("v0.1.2")); cmd != "go install "+Module+"@v0.1.2" {
				t.Errorf("without go: %s", cmd)
			}
		})
	}
}

// Beside a program may stand anything: what says it is of an update of this very program is
// cleared up, and nothing else, whatever its name.
func TestOnlyItsOwnIsCleared(t *testing.T) {
	good := packed(program("v0.1.2"))
	release(t, good, good, false)
	path := putOld(t)
	dir := filepath.Dir(path)
	put := func(name, text string) string {
		at := filepath.Join(dir, name)
		os.MkdirAll(filepath.Dir(at), 0o755)
		if err := os.WriteFile(at, []byte(text), 0o644); err != nil {
			t.Fatal(err)
		}
		return at
	}
	other := filepath.Join(dir, "sheets-beta")
	stay := []string{
		put(draft+"notes/mine.txt", "mine"),
		put(draft+"file", ownedBy(path)),
		put(draft+"other/sheets", "another program's, which is being updated now"), put(draft+"other/"+owner, ownedBy(other)),
		put(draft+"mixed/"+owner, ownedBy(path)), put(draft+"mixed/mine.txt", "mine"),
	}
	elsewhere := t.TempDir()
	os.WriteFile(filepath.Join(elsewhere, owner), []byte(ownedBy(path)), 0o600)
	if err := os.Symlink(elsewhere, filepath.Join(dir, draft+"link")); err != nil {
		t.Fatal(err)
	}
	stay = append(stay, filepath.Join(elsewhere, owner))
	gone := []string{put(draft+"1/"+owner, ownedBy(path)), put(draft+"1/old", "x"), put(draft+"1/packed", "x")}
	if _, err := oldAt(path).Update(context.Background(), v("v0.1.2"), 0); err != nil {
		t.Fatal(err)
	}
	for _, at := range stay {
		if _, err := os.Lstat(at); err != nil {
			t.Errorf("%s is gone", at)
		}
	}
	for _, at := range append(gone, filepath.Dir(gone[0])) {
		if _, err := os.Lstat(at); err == nil {
			t.Errorf("%s is left", at)
		}
	}
	if is, err := answer(context.Background(), path); err != nil || is.String() != "v0.1.2" {
		t.Error(is, err)
	}
}

// A disk that is full at any one thing an update does: a whole program stands in its place,
// the old one until the new one is there, and nothing of it is left but what is said.
func TestUpdateNoSpace(t *testing.T) {
	good := packed(program("v0.1.2"))
	shy := packed("#!/bin/sh\ncase \"$0\" in *" + draft + "*) echo '{\"version\":\"v0.1.2\"}';; *) exit 1;; esac\n")
	defer func() { fails = func(string) error { return nil } }()
	met := map[string]bool{}
	full := func(at ...string) {
		fails = func(what string) error {
			met[what] = true
			if slices.Contains(at, what) {
				return &fs.PathError{Op: what, Path: "x", Err: syscall.ENOSPC}
			}
			return nil
		}
	}
	tried := map[string]bool{}
	for _, at := range [][]string{{"make the folder"}, {"say whose it is"}, {"write packed"}, {"write sheets"}, {"sync"}, {"link the old", "write old"}, {"put in place"}} {
		t.Run(strings.Join(at, ", "), func(t *testing.T) {
			release(t, good, good, false)
			path := putOld(t)
			full(at...)
			_, err := oldAt(path).Update(context.Background(), v("v0.1.2"), 0)
			if !errors.Is(err, syscall.ENOSPC) || !strings.Contains(err.Error(), "nothing was changed") {
				t.Error(err)
			}
			works(t, path, "v0.1.0")
			full()
			if _, err := oldAt(path).Update(context.Background(), v("v0.1.2"), 0); err != nil {
				t.Errorf("with room again: %v", err)
			}
			works(t, path, "v0.1.2")
		})
		for _, a := range at {
			tried[a] = true
		}
	}
	t.Run("link the old", func(t *testing.T) { // a disk without links: a copy does
		release(t, good, good, false)
		path := putOld(t)
		full("link the old")
		if _, err := oldAt(path).Update(context.Background(), v("v0.1.2"), 0); err != nil {
			t.Error(err)
		}
		works(t, path, "v0.1.2")
	})
	t.Run("put back", func(t *testing.T) { // the one place where the old is not in its place: it is kept, and said where
		release(t, shy, shy, false)
		path := putOld(t)
		full("put back")
		_, err := oldAt(path).Update(context.Background(), v("v0.1.2"), 0)
		if err == nil {
			t.Fatal("it went well")
		}
		_, kept, _ := strings.Cut(err.Error(), "it is whole in ")
		if is, err := answer(context.Background(), kept); err != nil || is.String() != "v0.1.0" {
			t.Errorf("%q answers %v, %v", kept, is, err)
		}
		// Nor does a later update clear it up.
		full()
		release(t, good, good, false)
		if err := errors.Join(os.Remove(path), os.WriteFile(path, []byte(program("v0.1.0")), 0o755)); err != nil {
			t.Fatal(err)
		}
		if _, err := oldAt(path).Update(context.Background(), v("v0.1.2"), 0); err != nil {
			t.Error(err)
		}
		if _, err := os.Lstat(kept); err != nil {
			t.Errorf("what was kept is gone: %v", err)
		}
		tried["put back"] = true
	})
	for what := range met {
		if !tried[what] {
			t.Errorf("not tried with a full disk: %s", what)
		}
	}
}
