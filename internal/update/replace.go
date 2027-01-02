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
	"slices"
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

// An update works in a folder of its own beside the program. Its name says nothing of whose it
// is, since anyone may give a folder such a name: the file owner in it does, by the program it
// is for. What a killed update left is cleared up only where that says so, by who holds the
// claim on that program, and of it only the files an update makes.
const (
	draft = ".sheets-update-"
	owner = "owner"
)

var drafted = []string{"sheets", "packed", "old"}

func ownedBy(path string) string { return "sheets update of " + path + "\n" }

// clear takes a folder of an update of this program away, and nothing else.
func clear(tmp, path string) {
	st, err := os.Lstat(tmp)
	if err != nil || !st.IsDir() {
		return
	}
	if b, err := readRegular(filepath.Join(tmp, owner)); err != nil || string(b) != ownedBy(path) {
		return
	}
	for _, name := range drafted {
		os.Remove(filepath.Join(tmp, name))
	}
	if left, err := os.ReadDir(tmp); err == nil && len(left) == 1 { // the owner last: until then it can be told again
		os.Remove(filepath.Join(tmp, owner))
		os.Remove(tmp)
	}
}

func readRegular(path string) ([]byte, error) {
	st, err := os.Lstat(path)
	if err != nil {
		return nil, err
	}
	if !st.Mode().IsRegular() || st.Size() > 64<<10 {
		return nil, fs.ErrInvalid
	}
	return os.ReadFile(path)
}

// step is told how far an update is: a test has it end there. fails is asked before each
// thing it does on the disk: a test has the disk be full there.
var (
	step  = func(string) {}
	fails = func(string) error { return nil }
)

// Update puts version to in the place of a copy. All is done in a folder beside the program:
// the new one is made there whole, checked, and asked its version, before the two trade names
// at once (one rename, where a disk cannot do that). The old one is kept there until the new
// one has answered from its place too, and goes back where it does not. So whenever this ends,
// however it ends, there is a whole program in its place. Only the file that c was made of is
// replaced, and only the one put there is taken back: what anyone else puts there meanwhile
// stays. busy is how long to wait for another who is at it.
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
	replaced := func(what string) (Done, error) {
		if is, err := answer(ctx, c.Path); err == nil && !is.Before(to) { // somebody was quicker
			d.To, d.Already = is, true
			return d, nil
		}
		return d, claim.NewBusy(c.Path + " was replaced by another program meanwhile; " + what)
	}
	if is, err := os.Lstat(c.Path); err != nil || !claim.Same(c.is, is) {
		return replaced("this one changed nothing")
	}
	// What was put there before c was made has the identity c knows, but is not what runs.
	if is, err := answer(ctx, c.Path); err == nil && !is.Before(to) {
		d.To, d.Already = is, true
		return d, nil
	} else if err != nil || is != c.Version {
		return d, fmt.Errorf("%s does not answer as %s, which this is; nothing was changed", c.Path, c.Version)
	}
	if left, _ := filepath.Glob(filepath.Join(globbed(dir), draft+"*")); left != nil {
		for _, l := range left {
			clear(l, c.Path)
		}
	}
	tmp, err := "", fails("make the folder")
	if err == nil {
		tmp, err = os.MkdirTemp(dir, draft)
	}
	if errors.Is(err, fs.ErrPermission) {
		return d, &Cannot{"there is no permission to write in " + dir, goInstall(to)}
	}
	if err != nil {
		return d, unchanged(err)
	}
	if err = fails("say whose it is"); err == nil {
		err = os.WriteFile(filepath.Join(tmp, owner), []byte(ownedBy(c.Path)), 0o600)
	}
	if err != nil {
		os.Remove(filepath.Join(tmp, owner))
		os.Remove(tmp)
		return d, unchanged(err)
	}
	keep := false
	defer func() {
		if keep { // it holds what stands nowhere else: no later update may take it for its own
			os.Remove(filepath.Join(tmp, owner))
			return
		}
		clear(tmp, c.Path)
	}()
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
	if err := os.Chmod(fresh, c.is.Mode().Perm()|0o100); err != nil {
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
	if err := linked(c.Path, old); errors.Is(err, fs.ErrNotExist) {
		return replaced("this one changed nothing")
	} else if err != nil {
		return d, unchanged(err)
	}
	step("old kept")
	made, err := os.Lstat(fresh)
	if err != nil {
		return d, unchanged(err)
	}
	if ok, err := exchanged("put in place", fresh, c.Path, c.is); err != nil {
		if came(fresh, made, c.is) {
			keep = true
			return d, fmt.Errorf("%s was replaced by another program meanwhile, whose file could not be put back (%w): it is whole in %s", c.Path, err, fresh)
		}
		return d, unchanged(err)
	} else if !ok {
		return replaced("this one changed nothing")
	}
	step("in place")
	if is, err := answer(ctx, c.Path); err != nil || is != to {
		// The old one goes back only over the one this put there.
		was, _ := os.Lstat(old)
		ok, err := exchanged("put back", old, c.Path, made)
		if err != nil {
			keep = true
			if came(old, was, made) {
				return d, fmt.Errorf("%s was replaced by another program meanwhile, whose file could not be put back (%w): it is whole in %s", c.Path, err, old)
			}
			return d, fmt.Errorf("%s does not answer from its place, and %s could not be put back (%w): it is whole in %s", to, c.Version, err, old)
		}
		if !ok {
			return replaced("what is there now was left as it is")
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

// came tells whether a name of an update's own stands for a file that is none of these: one
// that another put in the program's place, and that came out of it.
func came(name string, known ...fs.FileInfo) bool {
	is, err := os.Lstat(name)
	return err == nil && !slices.ContainsFunc(known, func(k fs.FileInfo) bool { return k != nil && os.SameFile(k, is) })
}

// exchanged puts a file in the place of the one that was there, and tells whether it did: not
// where another stands there by now. Its name's link and a look by the system change what else
// is known of a file (ctime), so the claim is given it as it is at this moment.
func exchanged(what, from, place string, was fs.FileInfo) (bool, error) {
	if err := fails(what); err != nil {
		return false, err
	}
	is, err := os.Lstat(place)
	if err != nil || !claim.Same(was, is) {
		return false, nil
	}
	return claim.Exchange(from, place, is)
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
	if err := fails("write " + filepath.Base(path)); err != nil {
		return err
	}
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
	if err := fails("sync"); err != nil {
		return err
	}
	f, err := os.OpenFile(path, os.O_RDWR, 0)
	if err != nil {
		return err
	}
	defer f.Close()
	return f.Sync()
}

// linked gives a file another name, or where a disk has no links a copy.
func linked(path, as string) error {
	if fails("link the old") == nil && os.Link(path, as) == nil {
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
