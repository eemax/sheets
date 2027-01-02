package update

import (
	"io/fs"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"runtime/debug"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/words"
)

// Module is what go install is given.
const Module = "github.com/eemax/sheets/cmd/sheets"

// Built is "release" in a program that scripts/release made, set as it is built.
var Built = ""

// A Way is how a copy of sheets came to be where it is.
type Way int

const (
	Other    Way = iota // built from a checkout, or nobody knows
	Released            // a file of a release, put there by hand
	WithGo              // go install …@version, which Go built from what its checksum database vouches for
	InApp               // inside an app, which brings its own and tells of it itself
	Managed             // in the folder of a package manager, which would not know of a change
)

// A Copy is one installed sheets.
type Copy struct {
	Version Version
	Way     Way
	Path    string      // the program itself
	Called  string      // as it was called; another path than Path where that is a link to it
	is      fs.FileInfo // the file at Path when this was asked: only that is ever replaced
}

// Running is the copy that runs, whose version is as it says itself.
func Running(version string) Copy {
	c := Copy{}
	c.Version, _ = ParseVersion(version)
	exe, err := os.Executable()
	if err != nil {
		return c
	}
	c.Path, c.Called = exe, exe
	if real, err := filepath.EvalSymlinks(exe); err == nil {
		c.Path = real
	}
	// Linux gives the program itself, and not the link it was called by.
	if by, err := exec.LookPath(os.Args[0]); err == nil {
		if by, err = filepath.Abs(by); err == nil {
			if real, err := filepath.EvalSymlinks(by); err == nil && real == c.Path {
				c.Called = by
			}
		}
	}
	c.Way = wayOf(c.Path, c.Called)
	return c.seen()
}

// Installed is the copy at a path of its own, whose version and way are known.
func Installed(path string, v Version, way Way) Copy {
	return Copy{Version: v, Way: way, Path: path, Called: path}.seen()
}

func (c Copy) seen() Copy {
	c.is, _ = os.Lstat(c.Path)
	return c
}

func wayOf(paths ...string) Way {
	for _, path := range paths {
		parts := strings.Split(filepath.ToSlash(path), "/")
		for i, p := range parts {
			if strings.HasSuffix(strings.ToLower(p), ".app") && i+1 < len(parts) && parts[i+1] == "Contents" {
				return InApp
			}
		}
		if slices.ContainsFunc(parts, func(p string) bool {
			return slices.Contains([]string{"Cellar", "Caskroom", "node_modules", "site-packages"}, p)
		}) || strings.HasPrefix(path, "/nix/store/") || strings.HasPrefix(path, "/snap/") {
			return Managed
		}
	}
	if Built == "release" {
		return Released
	}
	if bi, ok := debug.ReadBuildInfo(); ok && bi.Path == Module && bi.Main.Sum != "" {
		return WithGo
	}
	return Other
}

// can tells whether Update does it for this copy.
func (c Copy) can() bool {
	switch c.Way {
	case Released:
		return runtime.GOOS != "windows" // where a program that runs cannot be replaced at once
	case WithGo:
		_, err := exec.LookPath("go")
		return err == nil && runtime.GOOS != "windows"
	}
	return false
}

// Command is how this copy is brought to a version, as a person would type it; "" where
// something else sees to it.
func (c Copy) Command(to Version) string {
	switch {
	case c.Way == InApp || c.Way == Managed:
		return ""
	case c.can():
		return c.Self() + " update"
	}
	return goInstall(to)
}

func goInstall(v Version) string { return "go install " + Module + "@" + v.String() }

// Self is the program as it is called: by its name where that finds it, else by its path.
func (c Copy) Self() string {
	if on, err := exec.LookPath("sheets"); err == nil {
		if real, err := filepath.EvalSymlinks(on); err == nil && real == c.Path {
			return "sheets"
		}
	}
	return words.Quote(c.Called)
}

// Linked tells that the program stands in another folder than it was called in.
func (c Copy) Linked() bool {
	return filepath.Dir(c.Called) != filepath.Dir(c.Path) && c.Called != c.Path
}
