package undo

import (
	"encoding/binary"
	"encoding/hex"
	"encoding/json"
	"errors"
	"io"
	"os"
	"path/filepath"
	"runtime"
	"sort"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/fault"
)

// The bounds of the journal, beside Keep for each file. A version goes once it is older
// than MaxAge; all of a file's do once it has been seen gone for GoneAge; and while all of
// them together are over MaxBytes the oldest go first. The latest version of a file that is
// there and was changed within Recent stays whatever the rest say, and so does that of one
// of which nobody can tell whether it is there, for AwayAge.
const (
	MaxAge   = 30 * 24 * time.Hour
	GoneAge  = 7 * 24 * time.Hour
	MaxBytes = 1 << 30
	Recent   = 24 * time.Hour
	AwayAge  = 90 * 24 * time.Hour
)

// sightGap is how far apart two rounds may be that both saw a file gone, for it to have
// been gone in between: it may have been back, and only be gone again since today.
const sightGap = 3 * 24 * time.Hour

// A look over the whole journal is a round. One begins at most once every roundEvery, and
// is made by edits in passing: each gives it a slice at most, and an edit within
// sliceEvery of the last slice gives nothing. So what an edit costs does not grow with the
// journal: one of 5,000 files, within its bounds, takes about a hundred slices. Letting go
// takes longest, so one that grew without bounds gets there over some thousands.
const (
	roundEvery = 24 * time.Hour
	sliceEvery = 5 * time.Second
	slice      = 30 * time.Millisecond
	// lockAge is when a lock was left by a run that was broken off.
	lockAge = time.Minute
)

// Beside the folders of the files, the journal's root holds these of the round's own.
const (
	stateFile = ".round.json"  // where the round is
	lockFile  = ".round.lock"  // there while a run is at it
	namesFile = ".round.names" // the folders, as they were when it began, 16 letters each
	keptFile  = ".round.kept"  // the versions seen so far (see held)
	overFile  = ".round.over"  // those of them that go for MaxBytes, the oldest first
	goneFile  = "gone"         // in a file's folder: its file was seen gone, first when it says, last at its own time
)

// The person may open a file where undo left it. Keep its format in
// the name (including macros); old journals used .xlsx for everything.
func undoneExt(path string) string {
	switch ext := strings.ToLower(filepath.Ext(path)); ext {
	case ".csv", ".tsv", ".xlsm", ".xltm", ".xltx":
		return ".undone" + ext
	default:
		return ".undone.xlsx"
	}
}

// A round is where the look over the journal stands.
type round struct {
	Begun time.Time `json:"begun"`
	Next  time.Time `json:"next"` // when the next slice is due
	// Shy: it lets go of nothing. The first after a long time is, for the clock may be wrong,
	// and all would be past its time at once.
	Shy bool `json:"shy,omitempty"`
	// Looked is how much of namesFile was looked at; Kept is how much of keptFile counts.
	Looked int64 `json:"looked,omitempty"`
	Kept   int64 `json:"kept,omitempty"`
	// Over tells that the folders are done and overFile is being gone through; Dropped is
	// how much of it was. Total is what all versions take, as they were at Summed and
	// without what went since.
	Over    bool      `json:"over,omitempty"`
	Dropped int64     `json:"dropped,omitempty"`
	Total   int64     `json:"total,omitempty"`
	Summed  time.Time `json:"summed,omitzero"`
	Done    bool      `json:"done,omitempty"`
}

// limits are what a test sets otherwise than a run.
type limits struct {
	now   func() time.Time
	slice time.Duration
	bytes int64
}

func usual() limits { return limits{time.Now, slice, MaxBytes} }

// tidy gives the round its slice, where one is due. Nothing that goes wrong in it is the
// edit's concern: what could not be done now is done another time.
func tidy(root string, l limits) {
	var err error
	defer fault.Caught(&err)
	r := readRound(root)
	if !r.due(l.now()) {
		return
	}
	free, ok := lock(root, l.now())
	if !ok {
		return
	}
	defer free()
	if r = readRound(root); !r.due(l.now()) { // another run gave it in between
		return
	}
	err = r.goOn(root, l)
}

func readRound(root string) (r round) {
	b, err := os.ReadFile(filepath.Join(root, stateFile))
	if err != nil || json.Unmarshal(b, &r) != nil {
		return round{}
	}
	return r
}

// due tells whether a slice is. A time further ahead than any that is ever set was set
// under a clock that was wrong.
func (r round) due(now time.Time) bool {
	return !now.Before(r.Next) || r.Next.Sub(now) > roundEvery
}

func (r round) write(root string) error {
	b, err := json.Marshal(r)
	if err != nil {
		return err
	}
	tmp := filepath.Join(root, stateFile+".new") // one run at a time writes it: it has the lock
	if err := os.WriteFile(tmp, b, 0o600); err != nil {
		return err
	}
	return os.Rename(tmp, filepath.Join(root, stateFile))
}

// lock takes the round for this run. Should two runs both take one that was left behind,
// they do the same work twice: nothing in it may be done only once. An edit that records a
// version beside it needs no lock: its number was never another's (see next).
func lock(root string, now time.Time) (free func(), ok bool) {
	path := filepath.Join(root, lockFile)
	if st, err := os.Stat(path); err == nil {
		if age := now.Sub(st.ModTime()); age < lockAge && age > -lockAge {
			return nil, false
		}
		os.Remove(path)
	}
	f, err := os.OpenFile(path, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o600)
	if err != nil {
		return nil, false
	}
	f.Close()
	return func() { os.Remove(path) }, true
}

// goOn goes on with the round, or begins one, until its slice is over.
func (r round) goOn(root string, l limits) error {
	now := l.now()
	if r.Done || r.Begun.IsZero() || r.Begun.After(now) {
		r = round{Begun: now, Shy: !r.Begun.IsZero() && now.Sub(r.Begun).Abs() >= MaxAge}
	}
	// Written before anything is done: where that cannot be, no edit is given the work of a
	// slice time after time.
	r.Next = now.Add(sliceEvery)
	if err := r.write(root); err != nil {
		return err
	}
	end := now.Add(l.slice)
	first := r.Over
	if !r.Over {
		if err := r.folders(root, l, end); err != nil {
			return err
		}
	}
	if r.Over && (first || l.now().Before(end)) {
		if err := r.drop(root, l, end); err != nil {
			return err
		}
	}
	if r.Done {
		r.Next = r.Begun.Add(roundEvery)
	}
	return r.write(root)
}

// folders looks at the folders that are left to look at. After the last it says which
// versions go for the size of them all.
func (r *round) folders(root string, l limits, end time.Time) error {
	if r.Looked == 0 { // reading the names of 20,000 is half a slice: they are read once
		names, err := folderNames(root)
		if err != nil {
			return err
		}
		if err := os.WriteFile(filepath.Join(root, namesFile), []byte(strings.Join(names, "")), 0o600); err != nil {
			return err
		}
	}
	names, more, err := part(filepath.Join(root, namesFile), r.Looked, nameLen)
	if err != nil { // lost: the next slice begins a round anew
		r.Begun = time.Time{}
		return nil
	}
	var kept []byte
	for first := true; len(names) >= nameLen && (first || l.now().Before(end)); names = names[nameLen:] {
		first = false
		folder := string(names[:nameLen])
		for _, h := range look(filepath.Join(root, folder), l.now(), r.Shy) {
			kept = h.append(kept, folder)
		}
		r.Looked += nameLen
	}
	more = more || len(names) >= nameLen
	f, err := os.OpenFile(filepath.Join(root, keptFile), os.O_CREATE|os.O_RDWR, 0o600)
	if err != nil {
		return err
	}
	defer f.Close()
	// What stands after r.Kept is from a slice that was broken off.
	if _, err := f.WriteAt(kept, r.Kept); err != nil {
		return err
	}
	r.Kept += int64(len(kept))
	if err := f.Truncate(r.Kept); err != nil {
		return err
	}
	if more {
		return nil
	}
	b := make([]byte, r.Kept)
	if _, err := f.ReadAt(b, 0); err != nil && err != io.EOF {
		return err
	}
	over, total := tooMany(b, l.bytes)
	if len(over) == 0 || r.Shy {
		r.end(root)
		return nil
	}
	if err := os.WriteFile(filepath.Join(root, overFile), over, 0o600); err != nil {
		return err
	}
	r.Over, r.Total, r.Summed = true, total, l.now()
	return nil
}

// partOf is how many a slice reads of a list at most: more than it gets done.
const partOf = 2000

// part reads of a list the next items, of size bytes each, and tells whether there are more.
func part(path string, from int64, size int) (b []byte, more bool, err error) {
	f, err := os.Open(path)
	if err != nil {
		return nil, false, err
	}
	defer f.Close()
	b = make([]byte, partOf*size)
	n, err := f.ReadAt(b, from)
	if err != nil && err != io.EOF {
		return nil, false, err
	}
	return b[:n], err == nil, nil // the end is met by who reads nothing, at the latest
}

func (r *round) end(root string) {
	r.Done = true
	os.Remove(filepath.Join(root, namesFile))
	os.Remove(filepath.Join(root, keptFile))
	os.Remove(filepath.Join(root, overFile))
}

// nameLen is the length of a folder's name (see dirFor).
const nameLen = 16

// folderNames are the folders of the journal; what else stands there is not ours.
func folderNames(root string) ([]string, error) {
	d, err := os.Open(root)
	if err != nil {
		return nil, err
	}
	defer d.Close()
	names, err := d.Readdirnames(-1)
	if err != nil {
		return nil, err
	}
	out := names[:0]
	for _, n := range names {
		if b, err := hex.DecodeString(n); err == nil && len(n) == nameLen && len(b) == nameLen/2 {
			out = append(out, n)
		}
	}
	return out, nil
}

// A held version is one that a file's folder keeps.
type held struct {
	seq    int
	undone bool  // a file that undo moved here, which has no entry
	stays  bool  // see needed
	time   int64 // of the change, in nanoseconds
	size   int64
	rescue string // name when undone; read afresh before removal, not stored in the round
}

// recordLen is what one takes in keptFile and overFile: folder, seq, undone and stays, time, size.
const recordLen = 8 + 4 + 1 + 8 + 8

func (h held) append(b []byte, folder string) []byte {
	id, _ := hex.DecodeString(folder)
	b = append(b, id...)
	b = binary.BigEndian.AppendUint32(b, uint32(h.seq))
	var is byte
	if h.undone {
		is |= 1
	}
	if h.stays {
		is |= 2
	}
	b = append(b, is)
	b = binary.BigEndian.AppendUint64(b, uint64(h.time))
	return binary.BigEndian.AppendUint64(b, uint64(h.size))
}

func readHeld(b []byte) (h held, folder string) {
	return held{
		seq:    int(binary.BigEndian.Uint32(b[8:])),
		undone: b[12]&1 != 0,
		stays:  b[12]&2 != 0,
		time:   int64(binary.BigEndian.Uint64(b[13:])),
		size:   int64(binary.BigEndian.Uint64(b[21:])),
	}, hex.EncodeToString(b[:8])
}

// tooMany gives of the versions in b those that go for all to take no more than limit, the
// oldest first, and what all of them take.
func tooMany(b []byte, limit int64) (out []byte, total int64) {
	type at struct {
		time, size int64
		i          int
	}
	all := make([]at, 0, len(b)/recordLen)
	for i := 0; i+recordLen <= len(b); i += recordLen {
		h, _ := readHeld(b[i:])
		total += h.size
		if !h.stays {
			all = append(all, at{h.time, h.size, i})
		}
	}
	if total <= limit {
		return nil, total
	}
	sort.Slice(all, func(i, j int) bool { return all[i].time < all[j].time })
	left := total
	for _, a := range all {
		if left <= limit {
			break
		}
		out = append(out, b[a.i:a.i+recordLen]...)
		left -= a.size
	}
	return out, total
}

// drop lets go of the versions of overFile, each only if it still is what it was, and only
// while they are too many: edits and undo let go of some too, so after a day a new round
// counts them all again.
func (r *round) drop(root string, l limits, end time.Time) error {
	b, more, err := part(filepath.Join(root, overFile), r.Dropped, recordLen)
	if err != nil || l.now().Sub(r.Summed).Abs() >= roundEvery {
		r.end(root) // lost, or old: the next round finds them again
		return nil
	}
	for first := true; len(b) >= recordLen; b, r.Dropped = b[recordLen:], r.Dropped+recordLen {
		if !first && !l.now().Before(end) {
			return nil
		}
		first = false
		if r.Total <= l.bytes {
			r.end(root)
			return nil
		}
		h, folder := readHeld(b)
		r.Total -= h.size // it goes, or is gone
		dir := filepath.Join(root, folder)
		have, path := versions(dir, l.now())
		for i, v := range have {
			if v.seq != h.seq || v.undone != h.undone || v.time != h.time {
				continue
			}
			// Its file may have been changed since it was looked at.
			if st, there := statFile(path); needed(have, i, st, there, l.now()) {
				r.Total += h.size
			} else {
				v.remove(dir)
				have = append(have[:i:i], have[i+1:]...)
			}
			break
		}
		leave(dir, have)
	}
	if !more {
		r.end(root)
	}
	return nil
}

// needed tells whether version i stays whatever its age and size: the latest of a file that
// is there and was changed in the last day, by sheets or by anything else, or of one that
// nobody can tell of. Keep the latest rescue for a day too: even a round
// already in progress must not remove it while undo replaces the file.
func needed(have []held, i int, st os.FileInfo, there there, now time.Time) bool {
	// Newer numbers usually stand last. There can be many rescues.
	for j := len(have) - 1; j >= 0; j-- {
		v := have[j]
		if v.undone == have[i].undone && v.seq > have[i].seq {
			return false
		}
	}
	age := now.Sub(time.Unix(0, have[i].time))
	if have[i].undone {
		return age < Recent
	}
	if there == no {
		return false
	}
	if there == unsure {
		return age < AwayAge
	}
	return age < Recent || st != nil && now.Sub(st.ModTime()) < Recent
}

// look lets go of what is past its time in one file's folder, and gives what stays; shy, it
// only marks what is gone.
func look(dir string, now time.Time, shy bool) []held {
	have, path := versions(dir, now)
	there := unsure
	var st os.FileInfo
	if path != "" {
		st, there = statFile(path)
	}
	mark := filepath.Join(dir, goneFile)
	gone := false
	if there == no {
		since := goneSince(mark, now)
		for _, v := range have { // it was there again since, and changed
			if t := time.Unix(0, v.time); !v.undone && t.After(since) {
				since = t
			}
		}
		gone = now.Sub(since) >= GoneAge
	} else if there == yes {
		os.Remove(mark)
	}
	var stay []held
	for i, v := range have {
		age := now.Sub(time.Unix(0, v.time))
		v.stays = needed(have, i, st, there, now)
		if !shy && !v.stays && (age >= MaxAge || gone && !v.undone) {
			v.remove(dir)
			continue
		}
		stay = append(stay, v)
	}
	leave(dir, stay)
	return stay
}

// goneSince notes in a file's mark that it is gone now, and tells since when it has been, as
// far as rounds saw: from now on where the last that did is too long ago.
func goneSince(mark string, now time.Time) time.Time {
	since := now
	if m, err := os.Stat(mark); err == nil && now.Sub(m.ModTime()).Abs() <= sightGap {
		if b, err := os.ReadFile(mark); err == nil {
			if t, err := time.Parse(time.RFC3339Nano, string(b)); err == nil && t.Before(now) {
				since = t
			}
		}
	}
	if since.Equal(now) {
		if os.WriteFile(mark, []byte(now.UTC().Format(time.RFC3339Nano)), 0o600) != nil {
			return now
		}
	}
	os.Chtimes(mark, now, now)
	return since
}

// leave takes away the folder of a file nothing is kept of. Record makes it again should it
// be writing there now.
func leave(dir string, have []held) {
	if len(have) > 0 {
		return
	}
	left, err := os.ReadDir(dir)
	if err != nil || len(left) > 1 || len(left) == 1 && left[0].Name() != goneFile {
		return
	}
	os.Remove(filepath.Join(dir, goneFile))
	os.Remove(dir) // refuses where something is in it by now
}

func (h held) remove(dir string) {
	if h.undone {
		os.Remove(filepath.Join(dir, h.rescue))
		return
	}
	drop(dir, h.seq)
}

// versions are those in a folder, and the file they are of ("": none says). A version
// without its entry is what a run that was broken off left, and goes after a day.
func versions(dir string, now time.Time) (have []held, path string) {
	files, err := os.ReadDir(dir)
	if err != nil {
		return nil, ""
	}
	at := map[int]int{}
	info := func(f os.DirEntry) (size, mtime int64) {
		if st, err := f.Info(); err == nil {
			return st.Size(), st.ModTime().UnixNano()
		}
		return 0, 0
	}
	for _, f := range files {
		seq, ok := seqOf(f.Name(), ".json")
		if !ok {
			continue
		}
		b, err := os.ReadFile(filepath.Join(dir, f.Name()))
		if errors.Is(err, os.ErrNotExist) {
			continue // another run let go of it
		}
		size, mtime := info(f)
		h := held{seq: seq, time: mtime, size: size}
		var e Entry
		// One that cannot be read, or is of a time to come, is as old as its file.
		if err == nil && json.Unmarshal(b, &e) == nil {
			if t := e.Time.UnixNano(); !e.Time.IsZero() && t < mtime+int64(time.Hour) {
				h.time = t
			}
			if e.Path != "" {
				path = e.Path
			}
		}
		at[seq] = len(have)
		have = append(have, h)
	}
	for _, f := range files {
		if seq, ok := seqOf(f.Name(), undoneExt(f.Name())); ok {
			size, mtime := info(f)
			have = append(have, held{seq: seq, undone: true, time: mtime, size: size, rescue: f.Name()})
		} else if seq, ok := seqOf(f.Name(), ".xlsx"); ok {
			size, mtime := info(f)
			if i, ok := at[seq]; ok {
				have[i].size += size
			} else if mtime != 0 && now.Sub(time.Unix(0, mtime)) > Recent {
				os.Remove(filepath.Join(dir, f.Name()))
			}
		}
	}
	return have, path
}

// seqOf reads the number of a journal's file with this ending.
func seqOf(file, ext string) (int, bool) {
	n, ok := strings.CutSuffix(file, ext)
	if !ok || n == "" || strings.Trim(n, "0123456789") != "" {
		return 0, false
	}
	seq, err := strconv.Atoi(n)
	return seq, err == nil && seq >= 0 && seq <= maxSeq
}

// Whether a file is there: a disk that is not in, or does not answer, says neither.
type there int

const (
	unsure there = iota
	yes
	no
)

// statWait is how long a file's disk may take to say whether it is there: one on a network
// that is away would hold the edit up.
const statWait = 200 * time.Millisecond

func statFile(path string) (os.FileInfo, there) {
	type answer struct {
		st  os.FileInfo
		err error
	}
	got := make(chan answer, 1)
	fault.Go("asking a disk for a file", func() {
		st, err := os.Stat(path)
		if errors.Is(err, os.ErrNotExist) && !(diskIn(path) && besideSome(path)) {
			err = os.ErrInvalid
		}
		got <- answer{st, err}
	}, func(f *fault.Fault) { got <- answer{nil, f} })
	late := time.NewTimer(statWait)
	defer late.Stop()
	select {
	case a := <-got:
		switch {
		case a.err == nil:
			return a.st, yes
		case errors.Is(a.err, os.ErrNotExist):
			return nil, no
		}
	case <-late.C:
	}
	return nil, unsure
}

// diskIn tells whether the disk a path names is in: one that people take out and put back
// is at a folder of its own under these.
func diskIn(path string) bool {
	if v := filepath.VolumeName(path); v != "" {
		_, err := os.Stat(v + string(filepath.Separator))
		return err == nil
	}
	var under []string
	switch runtime.GOOS {
	case "darwin":
		under = []string{"/Volumes/", "/Users/*/Library/CloudStorage/"}
	default:
		under = []string{"/run/media/*/", "/run/user/*/gvfs/", "/media/*/", "/media/", "/mnt/"}
	}
under:
	for _, u := range under {
		have, want := strings.Split(path, "/"), strings.Split(u, "/")
		n := len(want) // the folder of the disk itself is the last part
		if len(have) <= n {
			continue
		}
		for i, w := range want[:n-1] {
			if w != "*" && w != have[i] {
				continue under
			}
		}
		if _, err := os.Stat(strings.Join(have[:n], "/")); err != nil {
			return false
		}
	}
	return true
}

// besideSome tells whether something is left where a file was: in its folder or, where that
// is gone too, the nearest above it that is there. A folder that is empty may be where a
// disk goes that is not in.
func besideSome(path string) bool {
	for dir := filepath.Dir(path); ; dir = filepath.Dir(dir) {
		f, err := os.Open(dir)
		if errors.Is(err, os.ErrNotExist) && dir != filepath.Dir(dir) {
			continue
		}
		if err != nil {
			return false
		}
		names, _ := f.Readdirnames(1)
		f.Close()
		return len(names) > 0
	}
}
