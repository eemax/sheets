// Package undo keeps the previous versions of files sheets overwrites, so
// an agent can take back a bad write. Versions live in the user cache
// directory, not next to the file.
package undo

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"sort"
	"strconv"
	"strings"
	"syscall"
	"time"

	"github.com/eemax/sheets/internal/cache"
	"github.com/eemax/sheets/internal/claim"
)

// Keep is how many versions are kept per file (bounds.go has the other bounds).
const Keep = 20

// Entry describes one recorded change.
type Entry struct {
	Seq     int       `json:"seq"`
	Path    string    `json:"path"`
	Command string    `json:"command"`
	Time    time.Time `json:"time"`
	Before  string    `json:"before"`  // sha256 of the kept bytes, or absent
	After   string    `json:"after"`   // sha256 of what sheets wrote
	Existed bool      `json:"existed"` // false when the change created the file
}

// An empty file has a digest too. Give creation a mark of its own, so
// losing the existed field cannot turn an edit into a removal.
const absent = "absent"

func digest(b []byte) string {
	h := sha256.Sum256(b)
	return hex.EncodeToString(h[:])
}

// root is the journal directory.
func root() (string, error) { return cache.Dir("undo") }

func dirFor(path string) (string, string, error) {
	abs := claim.Real(path)
	r, err := root()
	if err != nil {
		return "", "", err
	}
	return filepath.Join(r, digest([]byte(abs))[:16]), abs, nil
}

// ErrDisabled distinguishes a deliberate opt-out from a recorded version.
var ErrDisabled = errors.New("undo is off (SHEETS_UNDO=off)")

// Record stores the state of path before a change. before is nil when the
// file did not exist.
func Record(path string, before, after []byte, command string) error {
	if strings.EqualFold(os.Getenv("SHEETS_UNDO"), "off") {
		return ErrDisabled
	}
	dir, abs, err := dirFor(path)
	if err != nil {
		return err
	}
	err = record(dir, abs, before, after, command)
	// Another run may take the folder away, empty as it was, before anything is in it (see
	// leave): macOS calls that an invalid argument while it is at it. On a busy machine that
	// may take longer than ten tries in a row, so they wait a little for it.
	for try := 0; try < 10 && (errors.Is(err, os.ErrNotExist) || errors.Is(err, syscall.EINVAL)); try++ {
		time.Sleep(time.Duration(try) * time.Millisecond) // 45 ms in all
		err = record(dir, abs, before, after, command)
	}
	if err == nil {
		tidy(filepath.Dir(dir), usual())
	}
	return err
}

func record(dir, abs string, before, after []byte, command string) error {
	entries, err := list(dir)
	if err != nil {
		return err
	}
	now := time.Now()
	e := Entry{Seq: next(dir, entries, now), Path: abs, Command: command, Time: now.UTC(), After: digest(after), Existed: before != nil}
	e.Before = absent
	if e.Existed {
		e.Before = digest(before)
	}
	meta, _ := json.Marshal(e)
	// The folder is made last and gets its first file at once: empty, it may be taken away.
	if err := os.MkdirAll(dir, 0o700); err != nil {
		return err
	}
	if before != nil {
		if err := os.WriteFile(filepath.Join(dir, name(e.Seq, ".xlsx")), before, 0o600); err != nil {
			return err
		}
	}
	if err := os.WriteFile(filepath.Join(dir, name(e.Seq, ".json")), meta, 0o600); err != nil {
		return err
	}
	entries = append(entries, e)
	for len(entries) > Keep {
		drop(dir, entries[0].Seq)
		entries = entries[1:]
	}
	return nil
}

// maxSeq is the highest number bounds.go writes down.
const maxSeq = 1<<32 - 1

// next is the number of a version recorded now: higher than any in the folder, a file that
// undo moved there among them, and by the clock, so that it is none of a second before this
// one either. A look over the journal beside this may be about to remove an old version by its
// number, and that has to be nobody else's.
func next(dir string, entries []Entry, now time.Time) int {
	seq := 1
	if n := len(entries); n > 0 {
		seq = entries[n-1].Seq + 1
	}
	files, _ := os.ReadDir(dir)
	for _, f := range files {
		if n, ok := seqOf(f.Name(), undoneExt(f.Name())); ok {
			seq = max(seq, n+1)
		}
	}
	if t := now.Unix(); t <= maxSeq/2 { // a clock set to another century would use them up
		seq = max(seq, int(t))
	}
	return seq
}

func name(seq int, ext string) string { return fmt.Sprintf("%06d%s", seq, ext) }

func drop(dir string, seq int) {
	os.Remove(filepath.Join(dir, name(seq, ".json")))
	os.Remove(filepath.Join(dir, name(seq, ".xlsx")))
}

func list(dir string) ([]Entry, error) {
	// The cache directory is a literal name, even when it contains brackets.
	// A folder we cannot read is not an empty history.
	files, err := os.ReadDir(dir)
	if errors.Is(err, os.ErrNotExist) {
		return nil, nil
	}
	if err != nil {
		return nil, err
	}
	var out []Entry
	for _, f := range files {
		seq, ok := seqOf(f.Name(), ".json")
		if !ok {
			continue
		}
		b, err := os.ReadFile(filepath.Join(dir, f.Name()))
		var e Entry
		if err != nil || json.Unmarshal(b, &e) != nil || e.Seq != seq {
			// Do not step past a broken record to an older change, even
			// with --force. A new edit can still record a later one.
			e = Entry{Seq: seq, Command: "(damaged undo record)"}
		}
		out = append(out, e)
	}
	sort.Slice(out, func(i, j int) bool { return out[i].Seq < out[j].Seq })
	return out, nil
}

// List returns the recorded changes to path, oldest first.
func List(path string) ([]Entry, error) {
	dir, _, err := dirFor(path)
	if err != nil {
		return nil, err
	}
	return list(dir)
}

// ErrNothing means no change to take back.
var ErrNothing = errors.New("nothing to undo: no earlier version is left (" + kept + ")")

// kept says which versions there can be.
var kept = fmt.Sprintf("the last %d changes to a file can be undone, for %d days", Keep, MaxAge/(24*time.Hour))

// original gives undo and diff only the very bytes recorded. Reading a
// workbook successfully would not prove that (especially for CSV), and
// even a file sheets cannot open may be what an export replaced.
func (e Entry) original(dir, real string) ([]byte, error) {
	if e.Path != real || !e.Existed && e.Before != absent {
		return nil, fmt.Errorf("cannot verify the undo record for %s: check %s", real, filepath.Join(dir, name(e.Seq, ".json")))
	}
	if !e.Existed {
		return nil, nil
	}
	saved := filepath.Join(dir, name(e.Seq, ".xlsx"))
	if e.Before == "" {
		return nil, fmt.Errorf("cannot verify the undo copy for %s: no checksum was recorded; inspect %s separately", real, saved)
	}
	b, err := os.ReadFile(saved)
	if err != nil {
		return nil, fmt.Errorf("cannot read the undo copy for %s: %w", real, err)
	}
	if digest(b) != e.Before {
		return nil, fmt.Errorf("damaged undo copy for %s: %s does not match its checksum; use another backup", real, saved)
	}
	return b, nil
}

// Undo restores path to its state before the last recorded change. Unless
// force is set it refuses when the file changed since sheets wrote it.
// An outside change and a file whose creation is undone are kept in the
// journal; moved names where.
func Undo(path string, force bool) (e Entry, moved string, err error) {
	dir, real, err := dirFor(path)
	if err != nil {
		return e, "", err
	}
	entries, err := list(dir)
	if err != nil {
		return e, "", err
	}
	if len(entries) == 0 {
		return e, "", ErrNothing
	}
	e = entries[len(entries)-1]
	before, err := e.original(dir, real)
	if err != nil {
		return e, "", err
	}
	// For a replacement, decide on the bytes Save itself saw. Nothing
	// may be overwritten until any outside work is safely out of the way.
	prepare := func(cur []byte) ([]byte, error) {
		if cur == nil && !force {
			return nil, fmt.Errorf("%s no longer exists; pass --force to restore it anyway", path)
		}
		changed := cur != nil && digest(cur) != e.After
		if changed && !force {
			return nil, fmt.Errorf("%s changed since sheets wrote it (edited elsewhere?); pass --force to restore the earlier version anyway", path)
		}
		if cur != nil && (changed || !e.Existed) {
			moved = filepath.Join(dir, strconv.Itoa(next(dir, entries, time.Now()))+undoneExt(path))
			if err := keep(moved, cur); err != nil {
				return nil, fmt.Errorf("cannot keep the current version of %s; nothing changed: %w", path, err)
			}
		}
		return before, nil
	}
	if e.Existed {
		if err := claim.Save(path, prepare, nil); err != nil {
			return e, "", err
		}
	} else {
		if err := claim.Writable(path); err != nil {
			return e, "", err
		}
		was, _ := os.Lstat(real)
		cur, err := claim.Read(path)
		if err != nil && !errors.Is(err, os.ErrNotExist) {
			return e, "", err
		}
		if _, err := prepare(cur); err != nil {
			return e, "", err
		}
		if cur != nil {
			is, err := os.Lstat(real)
			if err != nil || was == nil || !os.SameFile(was, is) || was.Size() != is.Size() || !was.ModTime().Equal(is.ModTime()) {
				return e, "", fmt.Errorf("%s changed during undo; nothing removed, run it again", path)
			}
			if err := os.Remove(real); err != nil {
				return e, "", err
			}
		}
	}
	drop(dir, e.Seq)
	return e, moved, nil
}

// keep never overwrites an earlier rescue, even after an interrupted undo.
func keep(path string, data []byte) error {
	f, err := os.OpenFile(path, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o600)
	if err != nil {
		return err
	}
	if _, err = f.Write(data); err == nil {
		err = f.Sync()
	}
	own, statErr := f.Stat()
	if closeErr := f.Close(); err == nil {
		err = closeErr
	}
	if statErr != nil {
		return statErr
	}
	is, lookupErr := os.Lstat(path)
	if lookupErr != nil {
		return lookupErr
	}
	if !os.SameFile(own, is) {
		return fmt.Errorf("%s was replaced during undo", path)
	}
	if err != nil {
		os.Remove(path) // a partial copy must not fill the cache
		return err
	}
	if is.Size() != int64(len(data)) {
		return fmt.Errorf("%s was cut short during undo", path)
	}
	return nil
}

// Before returns the file as it was before the last n recorded changes
// (n = 1: before the last one), with the oldest of those changes. It also
// reports whether the file still is what sheets last wrote.
func Before(path string, n int) (data []byte, e Entry, current bool, err error) {
	dir, real, err := dirFor(path)
	if err != nil {
		return nil, e, false, err
	}
	entries, err := list(dir)
	if err != nil {
		return nil, e, false, err
	}
	if n < 1 || n > len(entries) {
		if len(entries) == 0 {
			return nil, e, false, ErrNothing
		}
		return nil, e, false, fmt.Errorf("only %d recorded changes to %s (%s)", len(entries), path, kept)
	}
	e = entries[len(entries)-n]
	if cur, err := os.ReadFile(path); err == nil {
		current = digest(cur) == entries[len(entries)-1].After
	}
	data, err = e.original(dir, real)
	return data, e, current, err
}
