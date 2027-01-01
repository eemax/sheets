package update

import (
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"sync/atomic"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/fault"
)

func noSkill() (string, string) { return "", "" }

func clockAt(t *testing.T, day int) {
	now = func() time.Time { return time.Date(2027, 1, day, 12, 0, 0, 0, time.UTC) }
	t.Cleanup(func() { now = time.Now })
}

func kept2(t *testing.T, file string) (dir string) {
	t.Helper()
	dir = filepath.Join(t.TempDir(), "cache")
	t.Setenv("SHEETS_CACHE_DIR", dir)
	dir = filepath.Join(dir, "update")
	if err := os.MkdirAll(dir, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, FileName), []byte(file), 0o600); err != nil {
		t.Fatal(err)
	}
	return dir
}

func TestLine(t *testing.T) {
	old := Copy{Version: v("v0.1.0"), Way: Other}
	for name, x := range map[string]struct {
		file, want string
		of         Copy
	}{
		"newer":    {newer, "note: sheets v0.1.2 is out; this is v0.1.0. To update: go install github.com/eemax/sheets/cmd/sheets@v0.1.2", old},
		"damage":   {"v0.1.2 2027-01-05 damage\n", "note: sheets v0.1.2 mends a fault that could damage files; this is v0.1.0. To update: go install github.com/eemax/sheets/cmd/sheets@v0.1.2", old},
		"equal":    {newer, "", Copy{Version: v("v0.1.2")}},
		"older":    {newer, "", Copy{Version: v("v0.1.3")}},
		"checkout": {newer, "", Copy{Version: v("v0.1.1-0.20270101151447-1529a731b4b7")}},
		"garbage":  {"v0.1.2 run this\n", "", old},
		"huge":     {strings.Repeat(newer, 1000), "", old},
		"managed":  {newer, "note: sheets v0.1.2 is out; this is v0.1.0", Copy{Version: v("v0.1.0"), Way: Managed}},
	} {
		t.Run(name, func(t *testing.T) {
			kept2(t, x.file)
			if got := Line(x.of, noSkill); got != x.want {
				t.Errorf("%q", got)
			}
			if got := Line(x.of, noSkill); got != "" {
				t.Errorf("a second time: %q", got)
			}
		})
	}
}

// By the day: an ordinary one after a week, one that mends damage daily, and never two lines.
func TestLineByTheDay(t *testing.T) {
	old := Copy{Version: v("v0.1.0")}
	skill := func() (string, string) { return "note: an old skill", "skill v0.1.0" }
	for file, want := range map[string]string{
		newer: "VS     VS    ", "v0.1.2 2027-01-05 damage\n": "VVVVVVVVVVVVV",
	} {
		dir := kept2(t, file)
		got := ""
		for day := 1; day <= 13; day++ {
			clockAt(t, day)
			line := Line(old, skill)
			got += map[bool]string{true: map[bool]string{true: "S", false: "V"}[strings.Contains(line, "skill")], false: " "}[line != ""]
			if again := Line(old, skill); again != "" {
				t.Errorf("day %d: also %q", day, again)
			}
		}
		if got != want {
			t.Errorf("%q: %q, want %q", file, got, want)
		}
		if files, _ := os.ReadDir(dir); len(files) > 10 {
			t.Errorf("%d files are left", len(files))
		}
	}
}

func TestOneLineOfMany(t *testing.T) {
	kept2(t, newer)
	var said atomic.Int32
	var all fault.Group
	for range 20 {
		all.Go("a command", func() {
			if Line(Copy{Version: v("v0.1.0")}, noSkill) != "" {
				said.Add(1)
			}
		})
	}
	if all.Wait(); said.Load() != 1 {
		t.Errorf("%d of 20 say it", said.Load())
	}
}

func TestNoFolder(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, "none"))
	if got := Line(Copy{Version: v("v0.1.0")}, noSkill); got != "" {
		t.Error(got)
	}
	kept := kept2(t, newer)
	if err := os.Chmod(kept, 0o500); err != nil {
		t.Fatal(err)
	}
	defer os.Chmod(kept, 0o700)
	if got := Line(Copy{Version: v("v0.1.0")}, noSkill); got != "" {
		t.Errorf("no mark can be made, and it says %q", got)
	}
	Start() // nothing either
	file := filepath.Join(dir, "file")
	os.WriteFile(file, nil, 0o600)
	t.Setenv("SHEETS_CACHE_DIR", file)
	if got := Line(Copy{Version: v("v0.1.0")}, noSkill); got != "" {
		t.Error(got)
	}
}

func TestOff(t *testing.T) {
	home := t.TempDir()
	t.Setenv("HOME", home)
	t.Setenv("XDG_CONFIG_HOME", home)
	t.Setenv("AppData", home)
	for _, name := range []string{"CI", "TF_BUILD", "JENKINS_URL", "TEAMCITY_VERSION", "CODEBUILD_BUILD_ID", "SHEETS_UPDATE"} {
		t.Setenv(name, "")
	}
	if why := Off(); why != "" {
		t.Fatal(why)
	}
	for _, set := range []string{"SHEETS_UPDATE=off", "SHEETS_UPDATE=OFF", "SHEETS_UPDATE=0", "CI=true", "CI=1", "TF_BUILD=True", "JENKINS_URL=http://x"} {
		t.Run(set, func(t *testing.T) {
			name, value, _ := strings.Cut(set, "=")
			t.Setenv(name, value)
			if Off() == "" {
				t.Error("on")
			}
		})
	}
	t.Setenv("CI", "false")
	for _, off := range []bool{true, true, false, false} {
		if _, err := SetOff(off); err != nil {
			t.Fatal(err)
		}
		if is := Off() != ""; is != off {
			t.Errorf("%v after %v", is, off)
		}
	}
}

func TestLookKeeps(t *testing.T) {
	dir := kept2(t, "old")
	for _, x := range []struct{ gives, kept string }{{"nonsense", "old"}, {newer, newer}, {"", newer}} {
		serving(t, answerWith(x.gives))
		Look()
		if b, _ := os.ReadFile(filepath.Join(dir, FileName)); string(b) != x.kept {
			t.Errorf("after %q there is %q", x.gives, b)
		}
	}
	if files, _ := os.ReadDir(dir); len(files) != 1 {
		t.Error(fmt.Sprint(files))
	}
}
