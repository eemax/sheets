package update

import (
	"context"
	"os"
	"os/exec"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/cache"
)

// What is kept between runs is in the folder update of the cache: latest.txt as it was last
// read, and a mark for each day (UTC) there was a look, or a line. A mark is made by who is
// first, which a file system sees to (O_EXCL), so many commands at once make one look and say
// one line. Where no mark can be made there is neither.

const (
	lookWithin = 10 * time.Second // for the look; its process ends soon after, whatever it waits for
	lookEnds   = 15 * time.Second
	everyDays  = 7 // how often an ordinary line comes back
)

// now is the clock; tests set it.
var now = time.Now

func day(back int) string { return now().UTC().AddDate(0, 0, -back).Format(time.DateOnly) }

func folder() (string, error) { return cache.Dir("update") }

// mark makes a file nobody made before, and tells whether it did.
func mark(dir, name, text string) bool {
	path := filepath.Join(dir, name)
	f, err := os.OpenFile(path, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o600)
	if os.IsNotExist(err) && os.MkdirAll(dir, 0o700) == nil {
		f, err = os.OpenFile(path, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o600)
	}
	if err != nil {
		return false
	}
	f.WriteString(text)
	f.Close()
	return true
}

var ofADay = regexp.MustCompile(`^(?:looked|said|latest)-([0-9]{4}-[0-9]{2}-[0-9]{2})$`)

// tidy takes away the marks of days that no longer count, and of some to come, left by a
// clock that was wrong.
func tidy(dir string) {
	files, _ := os.ReadDir(dir)
	for _, f := range files {
		if m := ofADay.FindStringSubmatch(f.Name()); m != nil && (m[1] < day(everyDays) || m[1] > day(-1)) {
			os.Remove(filepath.Join(dir, f.Name()))
		}
	}
}

// Off tells why there is no look and no line, "" where there is: the environment, a build
// machine, or the person's lasting choice.
func Off() string {
	switch strings.ToLower(os.Getenv("SHEETS_UPDATE")) {
	case "off", "0", "no", "false":
		return "SHEETS_UPDATE=" + os.Getenv("SHEETS_UPDATE")
	}
	if v := strings.ToLower(os.Getenv("CI")); v != "" && v != "0" && v != "false" {
		return "CI is set"
	}
	for _, name := range []string{"TF_BUILD", "JENKINS_URL", "TEAMCITY_VERSION", "CODEBUILD_BUILD_ID"} {
		if os.Getenv(name) != "" {
			return name + " is set"
		}
	}
	if path, err := setting(); err == nil {
		if _, err := os.Lstat(path); !os.IsNotExist(err) { // what cannot be asked is taken for a no
			return "sheets update --off"
		}
	}
	return ""
}

// setting is the file whose being there is the lasting no. It is not in the cache, which a
// person may empty.
func setting() (string, error) {
	dir, err := os.UserConfigDir()
	return filepath.Join(dir, "sheets", "update-off"), err
}

// SetOff keeps the choice, and gives the file it is kept in.
func SetOff(off bool) (string, error) {
	path, err := setting()
	if err != nil {
		return "", err
	}
	if !off {
		if err := os.Remove(path); err != nil && !os.IsNotExist(err) {
			return "", err
		}
		return path, nil
	}
	if err := os.MkdirAll(filepath.Dir(path), 0o700); err != nil {
		return "", err
	}
	return path, os.WriteFile(path, []byte("sheets does not look for a new version (sheets update --on)\n"), 0o600)
}

// Start has a process of its own do today's look, unless there was one. Nobody waits for it:
// a command of 50 ms is long over when it has its answer, which a later command reads. The
// command writes nothing itself, not even the day's mark: on a Mac one new file took it longer
// than all its work. So of many at once each may start one, of which the first looks.
func Start() {
	dir, err := folder()
	if err == nil {
		dir, err = filepath.Abs(dir) // the other process has another folder to start from
	}
	if err != nil || looked(dir) || !canMark(dir) {
		return
	}
	exe, err := os.Executable()
	if err != nil {
		return
	}
	cmd := exec.Command(exe, "update", "--look")
	cmd.Dir = os.TempDir() // no folder of a person's is held
	cmd.Env = append(os.Environ(), "SHEETS_CACHE_DIR="+filepath.Dir(dir))
	cmd.SysProcAttr = detached() // its input and output are nothing (nil)
	if cmd.Start() == nil {
		cmd.Process.Release()
	}
}

func looked(dir string) bool {
	_, err := os.Lstat(filepath.Join(dir, "looked-"+day(0)))
	return err == nil
}

// canMark tells, without a try, whether a mark can be made in a folder, or the folder where
// it is not there: else every command would start a look that ends at that.
func canMark(dir string) bool {
	for {
		st, err := os.Stat(dir)
		if err == nil {
			return st.IsDir() && writable(dir)
		}
		if !os.IsNotExist(err) || filepath.Dir(dir) == dir {
			return false
		}
		dir = filepath.Dir(dir)
	}
}

// Look is that process: it reads the file and keeps it, or ends without a word. It goes by
// Off and by the one look a day itself, so whoever calls it gets no other.
func Look() {
	defer time.AfterFunc(lookEnds, func() { os.Exit(0) }).Stop()
	ctx, stop := context.WithTimeout(context.Background(), lookWithin)
	defer stop()
	dir, err := folder()
	if err != nil || Off() != "" || !mark(dir, "looked-"+day(0), "") {
		return
	}
	tidy(dir)
	l, err := Read(ctx, "")
	if err != nil {
		return
	}
	tmp := filepath.Join(dir, "latest-"+day(0))
	if os.WriteFile(tmp, l.File(), 0o600) != nil || os.Rename(tmp, filepath.Join(dir, FileName)) != nil {
		os.Remove(tmp)
	}
}

// Line is the one line there is to say after a command, "" for none, and it is said once it
// is given: nobody else gets one today. Of an ordinary version, and of an old skill, it comes
// back after a week; of one that mends damage the next day. skill gives the line of an old
// skill, and the word it is known by.
func Line(c Copy, skill func() (line, word string)) string {
	dir, err := folder()
	if err != nil {
		return ""
	}
	if _, err := os.Lstat(filepath.Join(dir, "said-"+day(0))); err == nil {
		return ""
	}
	var said []string
	for back := 1; back < everyDays; back++ {
		if b, err := os.ReadFile(filepath.Join(dir, "said-"+day(back))); err == nil {
			said = append(said, string(b))
		}
	}
	line, word := "", ""
	if l, ok := kept(dir); ok && c.Version.Released() && l.NewerThan(c.Version) {
		mends := l.Mends(c.Version)
		if word = l.Version.String(); mends || !slices.Contains(said, word) {
			line = c.notice(l, mends)
		}
	}
	if line == "" {
		if line, word = skill(); slices.Contains(said, word) {
			line = ""
		}
	}
	if line == "" || !mark(dir, "said-"+day(0), word) {
		return ""
	}
	tidy(dir)
	return line
}

func kept(dir string) (Latest, bool) {
	path := filepath.Join(dir, FileName)
	if st, err := os.Stat(path); err != nil || st.Size() > fileMost {
		return Latest{}, false
	}
	data, err := os.ReadFile(path)
	if err != nil {
		return Latest{}, false
	}
	return ParseFile(data)
}

// notice is a fact, and how it is done: whether, is the person's to say.
func (c Copy) notice(l Latest, mends bool) string {
	out := "note: sheets " + l.Version.String() + " is out"
	if mends {
		out = "note: sheets " + l.Version.String() + " mends a fault that could damage files"
	}
	out += "; this is " + c.Version.String()
	if cmd := c.Command(l.Version); cmd != "" {
		out += ". To update: " + cmd
	}
	return out
}
