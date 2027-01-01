package main

import (
	"bytes"
	"compress/gzip"
	"crypto/sha256"
	"encoding/json"
	"fmt"
	"net/http"
	"net/http/httptest"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"sync/atomic"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/fault"
	releases "github.com/eemax/sheets/internal/update"
	"github.com/eemax/sheets/internal/words"
)

// An installed sheets, v0.1.1, run as a program of its own by a person with a home of their
// own, and the server its releases are on.
type installed struct {
	t         *testing.T
	home, bin string
	base      string
	asked     atomic.Int32
	env       []string
}

const nextFile = "v0.1.2 2027-01-05 ordinary\n"

func install(t *testing.T, h http.HandlerFunc) *installed {
	x := &installed{t: t, home: t.TempDir()}
	s := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) { x.asked.Add(1); h(w, r) }))
	t.Cleanup(func() { s.CloseClientConnections(); s.Close() })
	x.base = s.URL
	x.bin = filepath.Join(x.home, "bin", "sheets")
	x.copyTo(x.bin)
	x.env = []string{"SHEETS_UPDATE=off"}
	x.run(x.bin, "write", "b.xlsx", "S!A1", "--input", x.file("in.tsv", "Name\tUnits\nb\t2\na\t1\n"))
	x.env = nil
	return x
}

func (x *installed) file(name, text string) string {
	path := filepath.Join(x.home, name)
	os.MkdirAll(filepath.Dir(path), 0o755)
	if err := os.WriteFile(path, []byte(text), 0o644); err != nil {
		x.t.Fatal(err)
	}
	return path
}

// copyTo puts the program somewhere: this test, which is sheets where it is called so.
func (x *installed) copyTo(path string) {
	self, err := os.Executable()
	if err != nil {
		x.t.Fatal(err)
	}
	os.MkdirAll(filepath.Dir(path), 0o755)
	if os.Link(self, path) != nil {
		b, err := os.ReadFile(self)
		if err == nil {
			err = os.WriteFile(path, b, 0o755)
		}
		if err != nil {
			x.t.Fatal(err)
		}
	}
}

type ran struct {
	out, errs string
	code      int
}

func (x *installed) run(bin string, args ...string) ran {
	cmd := exec.Command(bin, args...)
	cmd.Dir = x.home
	cmd.Env = append(os.Environ(), "HOME="+x.home, "XDG_CONFIG_HOME="+x.home+"/config", "SHEETS_CACHE_DIR="+x.home+"/cache", "SHEETS_UPDATE=", "CI=", "SHEETS_UNDO=off",
		"SHEETS_TEST_VERSION=v0.1.1", "SHEETS_TEST_BASE="+x.base)
	for _, name := range []string{"TF_BUILD", "JENKINS_URL", "TEAMCITY_VERSION", "CODEBUILD_BUILD_ID"} {
		cmd.Env = append(cmd.Env, name+"=")
	}
	cmd.Env = append(cmd.Env, x.env...)
	var out, errs bytes.Buffer
	cmd.Stdout, cmd.Stderr = &out, &errs
	err := cmd.Run()
	if e, ok := err.(*exec.ExitError); err != nil && !ok {
		x.t.Error(err)
	} else if ok {
		return ran{out.String(), errs.String(), e.ExitCode()}
	}
	return ran{out.String(), errs.String(), 0}
}

// known waits for what a look found.
func (x *installed) known(text string) {
	x.t.Helper()
	for range 400 {
		if b, _ := os.ReadFile(filepath.Join(x.home, "cache/update/latest.txt")); string(b) == text {
			return
		}
		time.Sleep(25 * time.Millisecond)
	}
	x.t.Fatal("the look left nothing")
}

// unsaid has the day's line not said yet.
func (x *installed) unsaid() {
	said, _ := filepath.Glob(filepath.Join(x.home, "cache/update/said-*"))
	for _, s := range said {
		os.Remove(s)
	}
}

func TestNewVersionIsTold(t *testing.T) {
	t.Parallel()
	x := install(t, func(w http.ResponseWriter, r *http.Request) { fmt.Fprint(w, nextFile) })
	first := x.run(x.bin, "read", "b.xlsx")
	if first.code != 0 || first.errs != "" {
		t.Fatalf("%+v", first)
	}
	x.known(nextFile)

	// Many at once: one line, and the same output but for it.
	line := "note: sheets v0.1.2 is out; this is v0.1.1. To update: " + words.Quote(x.bin) + " update\n"
	got := make([]ran, 20)
	var all fault.Group
	for i := range got {
		all.Go("a command", func() { got[i] = x.run(x.bin, "read", "b.xlsx") })
	}
	all.Wait()
	said := 0
	for _, g := range got {
		if g.out != first.out || g.code != 0 || g.errs != "" && g.errs != line {
			t.Errorf("%+v", g)
		}
		if g.errs != "" {
			said++
		}
	}
	if said != 1 || x.asked.Load() != 1 {
		t.Errorf("%d of 20 say it, after %d looks", said, x.asked.Load())
	}

	x.unsaid()
	js := x.run(x.bin, "info", "b.xlsx", "--json")
	if quiet := x.run(x.bin, "info", "b.xlsx", "--json"); js.errs != line || quiet.errs != "" || js.out != quiet.out || !json.Valid([]byte(js.out)) {
		t.Errorf("%+v, %+v", js, quiet)
	}

	// By its name alone, where that finds this copy, as it does for most.
	x.unsaid()
	x.env = []string{"PATH=" + filepath.Dir(x.bin) + string(os.PathListSeparator) + os.Getenv("PATH")}
	if g := x.run(x.bin, "info", "b.xlsx"); g.errs != "note: sheets v0.1.2 is out; this is v0.1.1. To update: sheets update\n" {
		t.Errorf("%+v", g)
	}
	x.env = nil
}

func TestNewVersionIsNotTold(t *testing.T) {
	t.Parallel()
	x := install(t, func(w http.ResponseWriter, r *http.Request) { fmt.Fprint(w, nextFile) })
	app := filepath.Join(x.home, "Any.app/Contents/Resources/sheets")
	x.copyTo(app)
	link := filepath.Join(x.home, "link", "sheets")
	os.MkdirAll(filepath.Dir(link), 0o755)
	if err := os.Symlink(app, link); err != nil {
		t.Fatal(err)
	}
	script := x.file("s.ts", "function main(workbook: ExcelScript.Workbook) { console.log('mine'); }")
	quiet := func(what, bin string, env []string, args ...string) {
		t.Helper()
		x.unsaid()
		x.env = env
		if g := x.run(bin, args...); strings.Contains(g.out+g.errs, "v0.1.2") {
			t.Errorf("%s: %+v", what, g)
		}
		x.env = nil
	}
	// None of these looks.
	for _, env := range []string{"SHEETS_UPDATE=off", "CI=true", "SHEETS_TEST_VERSION=v0.1.1-0.20270101151447-1529a731b4b7"} {
		quiet(env, x.bin, []string{env}, "info", "b.xlsx")
	}
	quiet("in an app", app, nil, "info", "b.xlsx")
	quiet("a link to one in an app", link, nil, "info", "b.xlsx")
	if g := x.run(x.bin, "update", "--off"); g.code != 0 || !strings.HasPrefix(g.out, "off: ") {
		t.Errorf("%+v", g)
	}
	quiet("update --off", x.bin, nil, "info", "b.xlsx")
	time.Sleep(200 * time.Millisecond)
	if x.asked.Load() != 0 {
		t.Errorf("%d looks", x.asked.Load())
	}
	if g := x.run(x.bin, "update", "--on"); g.code != 0 || !strings.HasPrefix(g.out, "on: ") {
		t.Errorf("%+v", g)
	}
	x.run(x.bin, "info", "b.xlsx")
	x.known(nextFile)
	quiet("one that failed", x.bin, nil, "read", "none.xlsx")
	quiet("a script", x.bin, nil, "script", "b.xlsx", script)
	quiet("the version", x.bin, nil, "version")
	quiet("--version", x.bin, nil, "--version")
	quiet("in an app, known", app, nil, "info", "b.xlsx")
	quiet("a checkout, known", x.bin, []string{"SHEETS_TEST_VERSION=v0.1.1-0.20270101151447-1529a731b4b7"}, "info", "b.xlsx")
	x.unsaid()
	if g := x.run(x.bin, "info", "b.xlsx"); !strings.Contains(g.errs, "v0.1.2") {
		t.Errorf("then it is not told at all: %+v", g)
	}
}

// A server that never answers holds up no command, and the look ends by itself.
func TestHangingServer(t *testing.T) {
	t.Parallel()
	began, gone := make(chan time.Time, 9), make(chan time.Time, 9)
	x := install(t, func(w http.ResponseWriter, r *http.Request) {
		began <- time.Now()
		<-r.Context().Done()
		gone <- time.Now()
	})
	done := make(chan ran, 1)
	fault.Go("a command", func() { done <- x.run(x.bin, "info", "b.xlsx") }, func(*fault.Fault) {})
	var at time.Time
	select {
	case at = <-began:
	case <-time.After(30 * time.Second):
		t.Fatal("no look")
	}
	select {
	case g := <-done:
		if g.code != 0 || g.errs != "" {
			t.Errorf("%+v", g)
		}
	case <-time.After(5 * time.Second): // half of what the look takes
		t.Error("the command waits for the look")
	}
	select {
	case end := <-gone:
		if end.Sub(at) < 5*time.Second {
			t.Errorf("the look ended after %v: with the command, not by itself", end.Sub(at))
		}
	case <-time.After(30 * time.Second):
		t.Error("the look goes on")
	}
}

func TestUpdateItself(t *testing.T) {
	t.Parallel()
	var program atomic.Pointer[[]byte] // the server reads it
	x := install(t, func(w http.ResponseWriter, r *http.Request) {
		name := releases.Program(mustVersion("v0.1.2"), runtime.GOOS, runtime.GOARCH)
		switch filepath.Base(r.URL.Path) {
		case releases.FileName:
			fmt.Fprint(w, "v0.1.2 2027-01-05 damage\n")
		case releases.Sums:
			fmt.Fprintf(w, "%x  %s\n", sha256.Sum256(*program.Load()), name)
		case name:
			w.Write(*program.Load())
		default:
			http.NotFound(w, r)
		}
	})
	if runtime.GOOS == "windows" {
		t.Skip("it does not replace itself there")
	}
	// v0.1.2 is a few words that call this program by that version.
	engine := filepath.Join(x.home, "lib", "sheets")
	x.copyTo(engine)
	var z bytes.Buffer
	gz := gzip.NewWriter(&z)
	fmt.Fprintf(gz, "#!/bin/sh\nSHEETS_TEST_VERSION=v0.1.2 exec '%s' \"$@\"\n", engine)
	gz.Close()
	made := z.Bytes()
	program.Store(&made)

	x.run(x.bin, "skill", "--install")
	x.run(x.bin, "skill", "--install", "--agents")
	edited := filepath.Join(x.home, ".agents/skills/sheets/SKILL.md")
	b, err := os.ReadFile(edited)
	if err != nil {
		t.Fatal(err)
	}
	mine := append(b, "\nMy own line.\n"...)
	if err := os.WriteFile(edited, mine, 0o644); err != nil {
		t.Fatal(err)
	}
	link := filepath.Join(x.home, "link", "sheets")
	os.MkdirAll(filepath.Dir(link), 0o755)
	if err := os.Symlink(x.bin, link); err != nil {
		t.Fatal(err)
	}

	var is map[string]any
	check := x.run(link, "update", "--check", "--json")
	if err := json.Unmarshal([]byte(check.out), &is); err != nil || check.code != 0 || is["current"] != "v0.1.1" || is["latest"] != "v0.1.2" || is["kind"] != "damage" ||
		is["newer"] != true || is["command"] != words.Quote(link)+" update" || is["daily_look"] != true {
		t.Errorf("%+v %v", check, err)
	}
	if g := x.run(x.bin, "version"); g.out != "sheets version v0.1.1\n" {
		t.Errorf("--check changed it: %+v", g)
	}
	g := x.run(link, "update")
	for _, want := range []string{"updated sheets from v0.1.1 to v0.1.2 (", "updated the skill in ", ".claude/skills/sheets\n", link + " is a link: the program updated is ", ".agents/skills/sheets was edited and is left as it is"} {
		if !strings.Contains(g.out, want) {
			t.Errorf("no %q in %+v", want, g)
		}
	}
	if g := x.run(link, "version", "--json"); !strings.Contains(g.out, `"version":"v0.1.2"`) {
		t.Errorf("%+v", g)
	}
	if b, _ := os.ReadFile(edited); !bytes.Equal(b, mine) {
		t.Error("an edited skill was replaced")
	}
	if b, _ := os.ReadFile(filepath.Join(x.home, ".claude/skills/sheets/SKILL.md")); !strings.Contains(string(b), "\n  version: v0.1.2\n") {
		t.Error("the skill is not that of v0.1.2")
	}
	if st, err := os.Lstat(link); err != nil || st.Mode()&os.ModeSymlink == 0 {
		t.Error("the link was replaced")
	}
	if g := x.run(link, "update"); g.code != 0 || !strings.Contains(g.out, "nothing to update") {
		t.Errorf("%+v", g)
	}
	// What is newer than the latest stays; what was built from source is told the command.
	x.env = []string{"SHEETS_TEST_VERSION=v0.1.3"}
	if g := x.run(engine, "update"); g.code != 0 || !strings.Contains(g.out, "newer than the latest release, v0.1.2: nothing to update") {
		t.Errorf("%+v", g)
	}
	x.env = nil
	x.base = "http://127.0.0.1:1"
	if g := x.run(engine, "update", "--check"); g.code != 0 || g.out != "this is v0.1.1; could not look for the latest version: no connection could be made\n" {
		t.Errorf("%+v", g)
	}
	if g := x.run(engine, "update"); g.code != 1 || !strings.Contains(g.errs, "nothing was changed") {
		t.Errorf("%+v", g)
	}
}

func mustVersion(s string) releases.Version {
	v, ok := releases.ParseVersion(s)
	if !ok {
		panic(s)
	}
	return v
}

// An installed skill that is older is said, without asking anyone.
func TestOldSkillIsTold(t *testing.T) {
	t.Parallel()
	x := install(t, func(w http.ResponseWriter, r *http.Request) { http.NotFound(w, r) })
	x.env = []string{"SHEETS_TEST_VERSION=v0.1.0"}
	x.run(x.bin, "skill", "--install")
	x.env = nil
	x.unsaid()
	if g := x.run(x.bin, "info", "b.xlsx"); g.errs != "" {
		t.Errorf("its words are those of this version: %+v", g)
	}
	path := filepath.Join(x.home, ".claude/skills/sheets/SKILL.md")
	b, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	os.WriteFile(path, bytes.Replace(b, []byte("# sheets\n"), []byte("# sheets, as it was\n"), 1), 0o644)
	want := "note: the installed skill, edited since, is of sheets v0.1.0; this is v0.1.1. To replace it: " + words.Quote(x.bin) + " skill --install --replace\n"
	if g := x.run(x.bin, "info", "b.xlsx"); g.errs != want {
		t.Errorf("%+v", g)
	}
	if g := x.run(x.bin, "info", "b.xlsx"); g.errs != "" {
		t.Errorf("twice: %+v", g)
	}
	x.unsaid()
	x.run(x.bin, "skill", "--install", "--replace")
	if g := x.run(x.bin, "info", "b.xlsx"); g.errs != "" {
		t.Errorf("after it: %+v", g)
	}
}

// The process for the look, called by hand, goes by what is off and asks no more than once a
// day. And a cache folder that is given from where the person stands is that one for it too.
func TestLookByHand(t *testing.T) {
	t.Parallel()
	x := install(t, func(w http.ResponseWriter, r *http.Request) { fmt.Fprint(w, nextFile) })
	x.run(x.bin, "update", "--off")
	for _, env := range [][]string{{"SHEETS_UPDATE=off", "CI=true"}, nil} {
		x.env = env
		if g := x.run(x.bin, "update", "--look"); g.out+g.errs != "" || g.code != 0 {
			t.Errorf("%+v", g)
		}
	}
	x.run(x.bin, "update", "--on")
	x.env = []string{"SHEETS_TEST_VERSION=v0.1.1-0.20270101151447-1529a731b4b7"}
	x.run(x.bin, "update", "--look")
	if n := x.asked.Load(); n != 0 {
		t.Errorf("%d requests, though it is off, or a checkout", n)
	}
	x.env = []string{"SHEETS_CACHE_DIR=cache"} // from the home x.known looks in
	x.run(x.bin, "info", "b.xlsx")
	x.known(nextFile)
	x.run(x.bin, "update", "--look")
	if n := x.asked.Load(); n != 1 {
		t.Errorf("%d requests in one day", n)
	}
	if g := x.run(x.bin, "info", "b.xlsx"); !strings.Contains(g.errs, "v0.1.2 is out") {
		t.Errorf("%+v", g)
	}
}

// What happens to a skill while the new program is on its way counts: one that is edited then
// stays, and so does one of a newer sheets. An update that has nothing to do brings a skill
// that another left behind.
func TestUpdateAndSkills(t *testing.T) {
	t.Parallel()
	if runtime.GOOS == "windows" {
		t.Skip("it does not replace itself there")
	}
	var program atomic.Pointer[[]byte] // the server reads it
	var edit atomic.Pointer[func()]
	x := install(t, func(w http.ResponseWriter, r *http.Request) {
		name := releases.Program(mustVersion("v0.1.2"), runtime.GOOS, runtime.GOARCH)
		switch filepath.Base(r.URL.Path) {
		case releases.FileName:
			fmt.Fprint(w, nextFile)
		case releases.Sums:
			if do := edit.Load(); do != nil {
				(*do)()
			}
			fmt.Fprintf(w, "%x  %s\n", sha256.Sum256(*program.Load()), name)
		case name:
			w.Write(*program.Load())
		}
	})
	engine := filepath.Join(x.home, "lib", "sheets")
	x.copyTo(engine)
	var z bytes.Buffer
	gz := gzip.NewWriter(&z)
	fmt.Fprintf(gz, "#!/bin/sh\nSHEETS_TEST_VERSION=v0.1.2 exec '%s' \"$@\"\n", engine)
	gz.Close()
	made := z.Bytes()
	program.Store(&made)
	mine, newer := filepath.Join(x.home, ".claude/skills/sheets/SKILL.md"), filepath.Join(x.home, ".agents/skills/sheets/SKILL.md")
	x.run(x.bin, "skill", "--install")
	x.env = []string{"SHEETS_TEST_VERSION=v0.1.3"}
	x.run(x.bin, "skill", "--install", "--agents")
	x.env = nil
	was, err := os.ReadFile(newer)
	if err != nil {
		t.Fatal(err)
	}
	add := func() {
		b, _ := os.ReadFile(mine)
		os.WriteFile(mine, append(b, "\nMy own line.\n"...), 0o644)
	}
	edit.Store(&add)
	g := x.run(x.bin, "update")
	for _, want := range []string{"updated sheets from v0.1.1 to v0.1.2 (", ".claude/skills/sheets was edited and is left as it is; to replace it: ", ".agents/skills/sheets is of v0.1.3, which is newer, and is left as it is\n"} {
		if !strings.Contains(g.out, want) {
			t.Errorf("no %q in %+v", want, g)
		}
	}
	if b, _ := os.ReadFile(mine); !strings.HasSuffix(string(b), "\nMy own line.\n") {
		t.Error("the edit is lost")
	}
	if b, _ := os.ReadFile(newer); !bytes.Equal(b, was) {
		t.Error("the newer one is not as it was")
	}

	x.env = []string{"SHEETS_TEST_VERSION=v0.1.1"}
	x.run(engine, "skill", "--install", "--replace")
	x.env = nil
	if g := x.run(x.bin, "update"); !strings.Contains(g.out, "updated the skill in ") || !strings.Contains(g.out, "nothing to update") {
		t.Errorf("%+v", g)
	}
	if b, _ := os.ReadFile(mine); !strings.Contains(string(b), "\n  version: v0.1.2\n") {
		t.Error("the skill that was left behind is so still")
	}
	if g := x.run(x.bin, "update"); strings.Contains(g.out, "updated the skill") {
		t.Errorf("once more: %+v", g)
	}
}
