package update

import (
	"bytes"
	"compress/gzip"
	"context"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"io/fs"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/claim"
)

// Sums is the file of a release with the SHA-256 of its programs, as sha256sum writes it.
const Sums = "SHA256SUMS"

// Program is the name a release gives its program for a system.
func Program(v Version, goos, goarch string) string {
	return "sheets-" + v.String() + "-" + goos + "-" + goarch + ".gz"
}

const (
	sumsMost    = 64 << 10
	packedMost  = 200 << 20
	programMost = 600 << 20
	updateIn    = 20 * time.Minute // all of it, on a slow line or a slow compiler
)

// A Cannot is why a copy is not updated by itself, and what does it then.
type Cannot struct {
	Why     string
	Command string // "" where there is none
}

func (c *Cannot) Error() string {
	if c.Command == "" {
		return c.Why + "; nothing was changed"
	}
	return c.Why + "; nothing was changed. To update: " + c.Command
}

// Done is an update that was made, or that somebody else had made meanwhile.
type Done struct {
	From, To Version
	Path     string
	Already  bool
}

const draft = ".sheets-update-"

// step is told how far an update is: a test has it end there.
var step = func(string) {}

// Update puts version to in the place of a copy. All is done in a folder beside the program:
// the new one is made there whole, checked, and asked its version, before one rename puts it
// in the other's place. The old one is kept there until the new one has answered from its
// place too, and goes back where it does not. So whenever this ends, however it ends, there is
// a whole program in its place. busy is how long to wait for another who is at it.
func (c Copy) Update(ctx context.Context, to Version, busy time.Duration) (d Done, err error) {
	ctx, stop := context.WithTimeout(ctx, updateIn)
	defer stop()
	d = Done{From: c.Version, To: to, Path: c.Path}
	if !c.can() {
		return d, c.cannot(to)
	}
	if !c.Version.Before(to) {
		return d, fmt.Errorf("%s is not newer than this, %s; nothing was changed", to, c.Version)
	}
	dir := filepath.Dir(c.Path)
	hold, err := claim.Take(c.Path, busy)
	if err != nil {
		if b := (*claim.Busy)(nil); errors.As(err, &b) {
			return d, claim.NewBusy("another sheets update is at work on " + c.Path + "; this one changed nothing")
		}
		return d, &Cannot{"there is no permission to write in " + dir, goInstall(to)}
	}
	defer hold.Release()
	was, err := os.Stat(c.Path)
	if err != nil {
		return d, err
	}
	if is, err := answer(ctx, c.Path); err == nil && !is.Before(to) { // somebody was quicker
		d.To, d.Already = is, true
		return d, nil
	}
	// What an update that was killed left is nobody's now.
	if left, _ := filepath.Glob(filepath.Join(globbed(dir), draft+"*")); left != nil {
		for _, l := range left {
			os.RemoveAll(l)
		}
	}
	tmp, err := os.MkdirTemp(dir, draft)
	if errors.Is(err, fs.ErrPermission) {
		return d, &Cannot{"there is no permission to write in " + dir, goInstall(to)}
	}
	if err != nil {
		return d, unchanged(err)
	}
	defer os.RemoveAll(tmp)
	fresh := filepath.Join(tmp, "sheets")
	if c.Way == WithGo {
		err = build(ctx, tmp, to)
	} else {
		err = fetch(ctx, tmp, fresh, to)
	}
	if err != nil {
		return d, err
	}
	step("made")
	if err := os.Chmod(fresh, was.Mode().Perm()|0o100); err != nil {
		return d, unchanged(err)
	}
	if err := synced(fresh); err != nil {
		return d, unchanged(err)
	}
	if is, err := answer(ctx, fresh); err != nil || is != to {
		return d, fmt.Errorf("the new program did not answer as %s; nothing was changed", to)
	}
	step("answered")
	old := filepath.Join(tmp, "old")
	if err := keep(c.Path, old); err != nil {
		return d, unchanged(err)
	}
	step("old kept")
	if st, err := os.Stat(c.Path); err != nil || !os.SameFile(st, was) || st.Size() != was.Size() || !st.ModTime().Equal(was.ModTime()) {
		return d, claim.NewBusy(c.Path + " was replaced by another program meanwhile; this one changed nothing")
	}
	if err := os.Rename(fresh, c.Path); err != nil {
		return d, unchanged(err)
	}
	step("in place")
	if is, err := answer(ctx, c.Path); err != nil || is != to {
		if err := os.Rename(old, c.Path); err != nil {
			return d, fmt.Errorf("the new program does not answer from its place, and the old one could not be put back: %w", err)
		}
		return d, fmt.Errorf("%s did not answer from its place, so %s was put back", to, c.Version)
	}
	step("answered from its place")
	return d, nil
}

func (c Copy) cannot(to Version) error {
	switch {
	case c.Way == InApp:
		return &Cannot{"this copy is part of an app, which updates it with itself", ""}
	case c.Way == Managed:
		return &Cannot{"this copy is in a package manager's folder (" + filepath.Dir(c.Path) + "): update it with what put it there", ""}
	case runtime.GOOS == "windows":
		return &Cannot{"on Windows sheets cannot replace itself while it runs", goInstall(to)}
	case c.Way == WithGo:
		return &Cannot{"this copy was installed with Go, and there is no go on the PATH", goInstall(to)}
	}
	return &Cannot{"this copy was built from source, not installed from a release", goInstall(to)}
}

func unchanged(err error) error { return fmt.Errorf("%w; nothing was changed", err) }

// globbed is a folder's name for Glob, which reads some of its letters otherwise.
func globbed(dir string) string {
	return strings.NewReplacer(`\`, `\\`, `*`, `\*`, `?`, `\?`, `[`, `\[`).Replace(dir)
}

// build has Go make it, which checks the source against its checksum database.
func build(ctx context.Context, tmp string, v Version) error {
	cmd := exec.CommandContext(ctx, "go", "install", Module+"@"+v.String())
	cmd.Dir, cmd.WaitDelay = tmp, 5*time.Second
	cmd.Env = append(os.Environ(), "GOBIN="+tmp)
	if err := cmd.Run(); err != nil {
		return &Cannot{"go did not install " + v.String() + " (" + ended(err) + ")", goInstall(v)}
	}
	return nil
}

func ended(err error) string {
	if e := (*exec.ExitError)(nil); errors.As(err, &e) {
		return e.ProcessState.String()
	}
	return "it could not be run"
}

// fetch gets a release's program for this system, and lets none pass that is not what the
// release says it is.
func fetch(ctx context.Context, tmp, to string, v Version) error {
	name := Program(v, runtime.GOOS, runtime.GOARCH)
	data, err := small(ctx, partURL(v, Sums), sumsMost)
	if err != nil {
		return &Cannot{"the checksums of " + v.String() + " could not be read: " + err.Error(), goInstall(v)}
	}
	want := ""
	for line := range strings.Lines(string(data)) {
		if sum, of, ok := strings.Cut(strings.TrimSpace(line), "  "); ok && of == name {
			want = sum
		}
	}
	if b, err := hex.DecodeString(want); err != nil || len(b) != sha256.Size {
		return &Cannot{v.String() + " has no program for " + runtime.GOOS + "/" + runtime.GOARCH, goInstall(v)}
	}
	step("checksums read")
	packed := filepath.Join(tmp, "packed")
	r, err := get(ctx, partURL(v, name), time.Minute)
	if err != nil {
		return fmt.Errorf("the program could not be fetched: %w; nothing was changed", err)
	}
	defer r.Close()
	h := sha256.New()
	if err := write(packed, io.TeeReader(r, h), packedMost); err != nil {
		return fmt.Errorf("the program could not be fetched whole: %w; nothing was changed", err)
	}
	step("fetched")
	if hex.EncodeToString(h.Sum(nil)) != want {
		return errors.New("what was fetched is not what the release's checksum says; nothing was changed")
	}
	f, err := os.Open(packed)
	if err != nil {
		return unchanged(err)
	}
	defer f.Close()
	z, err := gzip.NewReader(f)
	if err == nil {
		err = write(to, z, programMost)
	}
	if err != nil {
		return fmt.Errorf("the program could not be unpacked: %w; nothing was changed", err)
	}
	return os.Remove(packed)
}

// write makes a file of what r gives, of at most so many bytes.
func write(path string, r io.Reader, most int64) error {
	f, err := os.OpenFile(path, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o700)
	if err != nil {
		return err
	}
	n, err := io.Copy(f, io.LimitReader(r, most+1))
	if e := f.Close(); err == nil {
		err = e
	}
	if err == nil && n > most {
		err = errTooLong
	}
	if p := (*fs.PathError)(nil); err != nil && !errors.As(err, &p) && !errors.Is(err, errTooLong) {
		return &Unseen{"it broke off"}
	}
	return err
}

func synced(path string) error {
	f, err := os.OpenFile(path, os.O_RDWR, 0)
	if err != nil {
		return err
	}
	defer f.Close()
	return f.Sync()
}

// keep gives a file another name, or where a disk has no links a copy.
func keep(path, as string) error {
	if os.Link(path, as) == nil {
		return nil
	}
	f, err := os.Open(path)
	if err != nil {
		return err
	}
	defer f.Close()
	if err := write(as, f, programMost); err != nil {
		return err
	}
	st, err := f.Stat()
	if err != nil {
		return err
	}
	return os.Chmod(as, st.Mode().Perm())
}

// answer asks a program which version it is.
func answer(ctx context.Context, path string) (Version, error) {
	ctx, stop := context.WithTimeout(ctx, time.Minute)
	defer stop()
	cmd := exec.CommandContext(ctx, path, "version", "--json")
	cmd.Env, cmd.WaitDelay = append(os.Environ(), "SHEETS_UPDATE=off"), time.Second
	out := &bytes.Buffer{}
	cmd.Stdout = out
	if err := cmd.Run(); err != nil {
		return Version{}, err
	}
	var is struct {
		Version string `json:"version"`
	}
	if err := json.Unmarshal(out.Bytes(), &is); err != nil {
		return Version{}, err
	}
	v, ok := ParseVersion(is.Version)
	if !ok {
		return v, errors.New("no version")
	}
	return v, nil
}
