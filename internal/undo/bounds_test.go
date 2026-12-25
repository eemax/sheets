package undo

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"sync"
	"syscall"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/fault"
)

const day = 24 * time.Hour

// own gives the test a journal of its own, and a folder for files.
func own(t *testing.T) (journal, files string) {
	t.Helper()
	d := t.TempDir()
	if real, err := filepath.EvalSymlinks(d); err == nil {
		d = real
	}
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(d, "cache"))
	t.Setenv("SHEETS_UNDO", "")
	files = filepath.Join(d, "files")
	journal = filepath.Join(d, "cache", "undo")
	for _, p := range []string{files, journal} {
		if err := os.MkdirAll(p, 0o700); err != nil {
			t.Fatal(err)
		}
	}
	return journal, files
}

// a file with versions of the ages given, oldest first, each of size bytes. touched is how
// long ago the file itself was changed; under 0 it is not there.
func file(t *testing.T, path string, touched time.Duration, size int, ages ...time.Duration) (dir string) {
	t.Helper()
	now := time.Now()
	if touched >= 0 {
		write(t, path, "now", now.Add(-touched))
	}
	dir, abs, err := dirFor(path)
	if err != nil {
		t.Fatal(err)
	}
	for i, age := range ages {
		e := Entry{Seq: i + 1, Path: abs, Command: "sheets test", Time: now.Add(-age).UTC(), After: digest([]byte("now")), Existed: true}
		b, _ := json.Marshal(e)
		write(t, filepath.Join(dir, name(e.Seq, ".xlsx")), strings.Repeat("x", size), e.Time)
		write(t, filepath.Join(dir, name(e.Seq, ".json")), string(b), e.Time)
	}
	return dir
}

func write(t *testing.T, path, text string, at time.Time) {
	t.Helper()
	os.MkdirAll(filepath.Dir(path), 0o700)
	if err := os.WriteFile(path, []byte(text), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := os.Chtimes(path, at, at); err != nil {
		t.Fatal(err)
	}
}

// after is the time, that long from now.
func after(d time.Duration) limits {
	l := usual()
	l.now = func() time.Time { return time.Now().Add(d) }
	l.slice = time.Minute
	return l
}

// left names the versions in a file's folder.
func left(t *testing.T, dir string) string {
	t.Helper()
	files, err := os.ReadDir(dir)
	if errors.Is(err, os.ErrNotExist) {
		return "no folder"
	}
	if err != nil {
		t.Fatal(err)
	}
	var out []string
	for _, f := range files {
		n := strings.TrimLeft(f.Name(), "0")
		out = append(out, n)
	}
	return strings.Join(out, " ")
}

func want(t *testing.T, dir, files string) {
	t.Helper()
	if got := left(t, dir); got != files {
		t.Errorf("%s: left %q, want %q", filepath.Base(dir), got, files)
	}
}

func TestTidyAges(t *testing.T) {
	journal, files := own(t)
	at := func(n string) string { return filepath.Join(files, n) }
	old := file(t, at("old.xlsx"), 31*day, 10, 60*day, 31*day)
	some := file(t, at("some.xlsx"), 29*day, 10, 60*day, 31*day, 29*day)
	touched := file(t, at("touched.xlsx"), time.Hour, 10, 60*day, 40*day)
	gone := file(t, at("gone.xlsx"), -1, 10, 29*day, 2*day)
	fresh := file(t, at("fresh.xlsx"), 0, 10, time.Hour)
	out := "/Volumes/no such disk/there/book.xlsx"
	away := file(t, out, -1, 10, 40*day, 10*day)

	tidy(journal, after(0))
	want(t, old, "no folder")
	want(t, some, "3.json 3.xlsx")
	want(t, touched, "2.json 2.xlsx") // the latest, of a file changed today
	want(t, gone, "1.json 1.xlsx 2.json 2.xlsx gone")
	want(t, fresh, "1.json 1.xlsx")
	if _, there := statFile(out); there == unsure { // where this system keeps its disks so
		want(t, away, "2.json 2.xlsx")
	}

	// Seven days from when it was seen gone; not on the sixth.
	tidy(journal, after(6*day))
	want(t, gone, "2.json 2.xlsx gone") // the first is past thirty days by now
	if _, there := statFile(out); there == unsure {
		tidy(journal, after(8*day))
		want(t, away, "2.json 2.xlsx")
	} else {
		tidy(journal, after(8*day))
	}
	want(t, gone, "no folder")
	want(t, fresh, "1.json 1.xlsx")
	tidy(journal, after(40*day))
	want(t, fresh, "no folder")
	if got, _ := os.ReadDir(journal); len(got) != 1 || got[0].Name() != stateFile {
		t.Errorf("left in the journal: %v", got)
	}
}

// A file that comes back is not gone, and one changed after it was seen gone has its seven
// days anew.
func TestTidyBack(t *testing.T) {
	journal, files := own(t)
	path := filepath.Join(files, "book.xlsx")
	dir := file(t, path, -1, 10, day)
	tidy(journal, after(0))
	want(t, dir, "1.json 1.xlsx gone")
	write(t, path, "now", time.Now())
	tidy(journal, after(2*day))
	want(t, dir, "1.json 1.xlsx")
	os.Remove(path)
	tidy(journal, after(4*day))
	tidy(journal, after(10*day))
	want(t, dir, "1.json 1.xlsx gone")
	tidy(journal, after(12*day))
	want(t, dir, "no folder")

	// There and gone again between two rounds.
	dir = file(t, path, -1, 10, -5*day) // recorded five days from now
	os.Chtimes(filepath.Join(dir, name(1, ".json")), time.Now().Add(5*day), time.Now().Add(5*day))
	write(t, filepath.Join(dir, goneFile), "", time.Now())
	tidy(journal, after(10*day))
	want(t, dir, "1.json 1.xlsx gone")
}

// Past the size the oldest go, of whichever file; the latest of a file changed in the last
// day stays, however large.
func TestTidySize(t *testing.T) {
	journal, files := own(t)
	at := func(n string) string { return filepath.Join(files, n) }
	a := file(t, at("a.xlsx"), 0, 10_000, 9*day, 5*day, 3*time.Hour)
	b := file(t, at("b.xlsx"), 3*day, 10_000, 8*day, 4*day, 3*day)
	c := file(t, at("c.xlsx"), 2*day, 10_000, 2*day)
	l := after(0)
	l.bytes = 45_000 // of 70,000 and the entries
	tidy(journal, l)
	want(t, a, "3.json 3.xlsx")
	want(t, b, "2.json 2.xlsx 3.json 3.xlsx")
	want(t, c, "1.json 1.xlsx")

	l = after(25 * time.Hour)
	l.bytes = 0
	write(t, at("a.xlsx"), "now", l.now())
	tidy(journal, l)
	want(t, a, "3.json 3.xlsx")
	want(t, b, "no folder")
	want(t, c, "no folder")

	// The larger of them stays, and those after it go in its place.
	journal, files = own(t)
	big := file(t, at("big.xlsx"), 0, 50_000, 20*time.Hour)
	two := file(t, at("two.xlsx"), 0, 10_000, 10*time.Hour, 5*time.Hour, time.Hour)
	l = after(0)
	l.bytes = 65_000
	tidy(journal, l)
	want(t, big, "1.json 1.xlsx")
	want(t, two, "3.json 3.xlsx")
}

// A look over many folders goes on where it stopped, slice by slice, and once it is over
// there is none for a day.
func TestTidyInSlices(t *testing.T) {
	journal, files := own(t)
	var dirs []string
	for i := range 40 {
		dirs = append(dirs, file(t, filepath.Join(files, fmt.Sprintf("%d.xlsx", i)), 3*day, 1000, 40*day, time.Duration(i+48)*time.Hour))
	}
	at := time.Now()
	l := usual()
	l.slice, l.bytes = 0, 20_000 // each slice does one thing
	l.now = func() time.Time { return at }
	slices := 0
	for ; ; slices++ {
		before := readRound(journal)
		if before.Done {
			break
		}
		if slices > 200 {
			t.Fatalf("no end: %+v", before)
		}
		tidy(journal, l)
		r := readRound(journal)
		if !before.Over && !r.Over && !r.Done && r.Looked <= before.Looked {
			t.Fatalf("%+v after %+v", r, before)
		}
		tidy(journal, l) // too soon for another
		if again := readRound(journal); again != r {
			t.Fatalf("a slice too soon: %+v, %+v", r, again)
		}
		at = at.Add(sliceEvery)
		if r.Done {
			slices++
			break
		}
		if slices == 10 { // a run broken off left its lock, and wrote more than it said
			write(t, filepath.Join(journal, lockFile), "", at.Add(-lockAge))
			f, _ := os.OpenFile(filepath.Join(journal, keptFile), os.O_APPEND|os.O_WRONLY, 0)
			f.WriteString("half a rec")
			f.Close()
		}
	}
	if slices < 40 {
		t.Errorf("%d slices", slices)
	}
	kept := 0
	for i, d := range dirs {
		if got := left(t, d); got == "2.json 2.xlsx" {
			kept++
			if i > 20 {
				t.Errorf("%d is kept, and is older than others that went", i)
			}
		} else if got != "no folder" {
			t.Errorf("%d: %s", i, got)
		}
	}
	if kept < 14 || kept > 17 { // each is 1,000 bytes and its entry
		t.Errorf("%d kept", kept)
	}
	// Nothing for a day; then again.
	old := file(t, filepath.Join(files, "late.xlsx"), -1, 10, 50*day)
	at = at.Add(23 * time.Hour)
	tidy(journal, l)
	want(t, old, "1.json 1.xlsx")
	l.slice = time.Minute
	at = at.Add(time.Hour)
	tidy(journal, l)
	want(t, old, "no folder")
}

// What undo moved here, what was broken off and what is not ours.
func TestTidyOdd(t *testing.T) {
	journal, files := own(t)
	now := time.Now()
	path := filepath.Join(files, "new.xlsx")
	write(t, path, "made", now)
	if err := Record(path, nil, []byte("made"), "sheets new"); err != nil {
		t.Fatal(err)
	}
	_, moved, err := Undo(path, false)
	if err != nil {
		t.Fatal(err)
	}
	os.Remove(filepath.Join(journal, stateFile))
	dir := filepath.Dir(moved)
	tidy(journal, after(20*day)) // no entry says which file it was: thirty days
	want(t, dir, "1.undone.xlsx")

	odd := file(t, filepath.Join(files, "odd.xlsx"), 2*day, 10, 3*day)
	write(t, filepath.Join(odd, name(2, ".json")), "{", now.Add(-40*day))     // cannot be read
	write(t, filepath.Join(odd, name(3, ".xlsx")), "x", now.Add(-2*day))      // has no entry
	write(t, filepath.Join(odd, name(4, ".xlsx")), "x", now.Add(time.Minute)) // is being written
	write(t, filepath.Join(journal, "notes.txt"), "mine", now.Add(-90*day))   // nobody's
	write(t, filepath.Join(journal, "0123", "mine.txt"), "mine", now.Add(-90*day))
	write(t, filepath.Join(journal, "0123456789abcdef", "mine.txt"), "mine", now.Add(-90*day))
	os.Mkdir(filepath.Join(journal, "00000000000000aa"), 0o700)
	write(t, filepath.Join(journal, stateFile), "{", now)
	tidy(journal, after(0))
	want(t, odd, "1.json 1.xlsx 4.xlsx")
	want(t, filepath.Join(journal, "0123456789abcdef"), "mine.txt")
	want(t, filepath.Join(journal, "0123"), "mine.txt")
	want(t, filepath.Join(journal, "00000000000000aa"), "no folder")
	want(t, dir, "1.undone.xlsx")
	if _, err := os.Stat(filepath.Join(journal, "notes.txt")); err != nil {
		t.Error(err)
	}
	tidy(journal, after(31*day))
	want(t, dir, "no folder")
}

// A state of a clock that was wrong does not stop it for ever.
func TestTidyClock(t *testing.T) {
	journal, files := own(t)
	dir := file(t, filepath.Join(files, "a.xlsx"), -1, 10, 40*day)
	(round{Begun: time.Now().Add(900 * day), Next: time.Now().Add(901 * day), Done: true}).write(journal)
	tidy(journal, after(0))
	want(t, dir, "no folder")
}

// Nothing that goes wrong with it is told to the edit, which records its version still.
func TestTidyNeverFailsAnEdit(t *testing.T) {
	journal, files := own(t)
	path := filepath.Join(files, "a.xlsx")
	old := file(t, filepath.Join(files, "old.xlsx"), -1, 10, 40*day)
	for _, n := range []string{stateFile, stateFile + ".new", lockFile, namesFile, keptFile, overFile} {
		// A folder of that name with something in it can be neither written nor removed.
		write(t, filepath.Join(journal, n, "x"), "", time.Now())
		write(t, path, "after", time.Now())
		if err := Record(path, []byte("before "+n), []byte("after"), "sheets test"); err != nil {
			t.Errorf("%s: %v", n, err)
		}
		if _, _, err := Undo(path, false); err != nil {
			t.Errorf("%s: %v", n, err)
		}
		if b, _ := os.ReadFile(path); string(b) != "before "+n {
			t.Errorf("%s: undo gives %q", n, b)
		}
		os.RemoveAll(filepath.Join(journal, n))
		os.Remove(filepath.Join(journal, stateFile))
		os.RemoveAll(filepath.Join(journal, stateFile+".new"))
	}
	if err := Record(path, []byte("b"), []byte("after"), "sheets test"); err != nil {
		t.Error(err)
	}
	want(t, old, "no folder") // an edit does tidy
}

func TestTidyFault(t *testing.T) {
	journal, files := own(t)
	path := filepath.Join(files, "a.xlsx")
	write(t, path, "after", time.Now())
	dir := file(t, filepath.Join(files, "gone.xlsx"), -1, 10, 10*day)
	write(t, filepath.Join(dir, goneFile), "", time.Now().Add(-9*day))
	defer fault.Loud(false)()
	defer fault.Meet(func(place string) {
		if place == "asking a disk for a file" {
			panic("a fault")
		}
	})()
	if err := Record(path, []byte("before"), []byte("after"), "sheets test"); err != nil {
		t.Error(err)
	}
	want(t, dir, "1.json 1.xlsx gone") // not known to be gone
	_ = journal
}

// Many at once, each with files of its own and all of them tidying: every version of today
// can be taken back, and what is old goes.
func TestTidyAtOnce(t *testing.T) {
	journal, files := own(t)
	var old []string
	for i := range 60 {
		old = append(old, file(t, filepath.Join(files, fmt.Sprintf("old%d.xlsx", i)), -1, 100, 40*day, 35*day))
	}
	l := usual()
	var ahead sync.Mutex
	at := time.Now()
	l.now = func() time.Time { // each question a slice later
		ahead.Lock()
		defer ahead.Unlock()
		at = at.Add(sliceEvery / 2)
		return at
	}
	l.slice = 0
	l.bytes = 1000
	var all sync.WaitGroup
	for g := range 6 {
		all.Add(1)
		go func() {
			defer all.Done()
			for i := range 25 {
				path := filepath.Join(files, fmt.Sprintf("%d-%d.xlsx", g, i%5))
				before, after := []byte(fmt.Sprintf("before %d %d", g, i)), []byte(fmt.Sprintf("after %d %d", g, i))
				os.WriteFile(path, after, 0o600)
				if err := Record(path, before, after, "sheets test"); err != nil {
					t.Error(err)
				}
				for range 3 {
					tidy(journal, l)
				}
				_, _, err := Undo(path, false)
				if got, _ := os.ReadFile(path); err != nil || !bytes.Equal(got, before) {
					t.Errorf("undo gives %q, %v; want %q", got, err, before)
				}
			}
		}()
	}
	all.Wait()
	// Two of them may have had one round between them, where a lock looked left behind (the
	// clock runs fast here): the next, with nobody beside it, finds what they passed over.
	os.Remove(filepath.Join(journal, lockFile))
	l.slice = 24 * time.Hour
	for range 2 { // the end of that one, and the next
		at = at.Add(2 * day)
		tidy(journal, l)
	}
	for _, d := range old {
		want(t, d, "no folder")
	}
}

// The folder of a file may be taken away, empty, while a version is written to it.
func TestRecordFolderTaken(t *testing.T) {
	_, files := own(t)
	path := filepath.Join(files, "a.xlsx")
	dir, _, _ := dirFor(path)
	stop := make(chan struct{})
	var taking sync.WaitGroup
	taking.Add(1)
	go func() {
		defer taking.Done()
		for {
			select {
			case <-stop:
				return
			default:
				leave(dir, nil)
				time.Sleep(time.Millisecond)
			}
		}
	}()
	failed := 0
	for range 500 {
		if err := Record(path, []byte("b"), []byte("a"), "sheets test"); err != nil {
			failed++
			if !errors.Is(err, os.ErrNotExist) && !errors.Is(err, syscall.EINVAL) {
				t.Error(err)
			}
		}
		os.RemoveAll(dir)
	}
	close(stop)
	taking.Wait()
	if failed > 5 { // four times in a row
		t.Errorf("%d of 500 not recorded", failed)
	}
}

// What a round writes down of a version it reads again.
func TestHeldComesBack(t *testing.T) {
	for _, h := range []held{{1, false, false, 1, 0}, {999999, true, false, time.Now().UnixNano(), 1 << 40}, {7, false, true, -5, 3}} {
		b := h.append(nil, "00ff00ff00ff00ff")
		got, folder := readHeld(b)
		if got != h || folder != "00ff00ff00ff00ff" || len(b) != recordLen {
			t.Errorf("%v comes back as %v of %s, in %d bytes", h, got, folder, len(b))
		}
	}
	if !slices.Equal(tooMany(nil, 0), nil) {
		t.Error("nothing is too many")
	}
}
