// Command release makes the files a release of sheets carries beside its notes, in a folder:
// latest.txt, which installed copies read once a day, and with --build the programs and their
// SHA256SUMS. It publishes nothing. docs/updates.md says how a release is made.
//
//	go run ./scripts/release --version v0.1.2 --kind damage --previous old/latest.txt --out dist
package main

import (
	"bufio"
	"compress/gzip"
	"crypto/sha256"
	"flag"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/update"
)

func main() {
	if err := run(os.Args[1:], os.Stdout); err != nil {
		fmt.Fprintln(os.Stderr, "error:", err)
		os.Exit(1)
	}
}

func run(args []string, say io.Writer) error {
	f := flag.NewFlagSet("release", flag.ContinueOnError)
	version := f.String("version", "", "the release, like v0.1.2")
	kind := f.String("kind", "", "ordinary, or damage where it mends something that could damage a file")
	previous := f.String("previous", "", "latest.txt of the release before, or none for the first to have one")
	date := f.String("date", time.Now().UTC().Format(time.DateOnly), "its day")
	builds := f.String("build", "", "systems to build programs for, like darwin/arm64,linux/amd64")
	out := f.String("out", "", "the folder to make them in, which must not exist")
	if err := f.Parse(args); err != nil {
		return err
	}
	if f.NArg() > 0 {
		return fmt.Errorf("what is %q", f.Arg(0))
	}
	if *kind != "ordinary" && *kind != "damage" {
		return fmt.Errorf("say --kind ordinary, or --kind damage where it mends something that could damage a file")
	}
	var before update.Latest
	switch *previous {
	case "":
		return fmt.Errorf("give --previous, the latest.txt of the release before (or none): it may name a release that mended damage, which has to stay known")
	case "none":
	default:
		data, err := os.ReadFile(*previous)
		if err != nil {
			return err
		}
		ok := false
		if before, ok = update.ParseFile(data); !ok {
			return fmt.Errorf("%s is no %s", *previous, update.FileName)
		}
	}
	next, err := before.Next(*version, *date, *kind == "damage")
	if err != nil {
		return err
	}
	if *out == "" {
		return fmt.Errorf("give --out, a folder to make")
	}
	if err := source(next.Version); err != nil {
		return err
	}
	if err := os.Mkdir(*out, 0o755); err != nil {
		return err
	}
	var sums strings.Builder
	for system := range strings.SplitSeq(*builds, ",") {
		if system == "" {
			continue
		}
		goos, goarch, ok := strings.Cut(system, "/")
		if !ok {
			return fmt.Errorf("%q is no system, like darwin/arm64", system)
		}
		name := update.Program(next.Version, goos, goarch)
		sum, err := build(filepath.Join(*out, name), goos, goarch, next.Version)
		if err != nil {
			return fmt.Errorf("%s: %w", name, err)
		}
		fmt.Fprintf(&sums, "%s  %s\n", sum, name)
	}
	if sums.Len() > 0 {
		if err := os.WriteFile(filepath.Join(*out, update.Sums), []byte(sums.String()), 0o644); err != nil {
			return err
		}
	}
	// Last: who reads it is told of the others.
	if err := os.WriteFile(filepath.Join(*out, update.FileName), next.File(), 0o644); err != nil {
		return err
	}
	fmt.Fprintf(say, "%s:\n%s", filepath.Join(*out, update.FileName), next.File())
	return nil
}

// source wants the checkout to be what the release's tag names, with no change beside: Go
// builds the module from the tag, so a program or a file made from anything else would say a
// version it is not. A test has it otherwise.
var source = func(v update.Version) error {
	git := func(args ...string) (string, error) {
		out, err := exec.Command("git", args...).Output()
		return strings.TrimSpace(string(out)), err
	}
	head, err := git("rev-parse", "HEAD")
	if err != nil {
		return fmt.Errorf("a release is made in a git checkout: %w", err)
	}
	if tagged, err := git("rev-parse", "--verify", "--quiet", "refs/tags/"+v.String()+"^{commit}"); err != nil {
		return fmt.Errorf("there is no tag %s: it names the source the release is made from", v)
	} else if tagged != head {
		return fmt.Errorf("the tag %s is on another commit than this checkout", v)
	}
	if changed, err := git("status", "--porcelain", "--untracked-files=all"); err != nil || changed != "" {
		return fmt.Errorf("the checkout has changes of its own, which the tag %s has not: make the release in a clean one", v)
	}
	return nil
}

var level = gzip.BestCompression // a test has less time

// build makes the program for a system, packed, and gives the checksum of that.
func build(to, goos, goarch string, v update.Version) (string, error) {
	plain := to + ".tmp"
	defer os.Remove(plain)
	const at = "github.com/eemax/sheets/internal/"
	cmd := exec.Command("go", "build", "-trimpath", "-ldflags", "-s -w -X "+at+"cli.Version="+v.String()+" -X "+at+"update.Built=release", "-o", plain, update.Module)
	cmd.Env = append(os.Environ(), "GOOS="+goos, "GOARCH="+goarch, "CGO_ENABLED=0")
	cmd.Stderr = os.Stderr
	if err := cmd.Run(); err != nil {
		return "", err
	}
	in, err := os.Open(plain)
	if err != nil {
		return "", err
	}
	defer in.Close()
	f, err := os.OpenFile(to, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o644)
	if err != nil {
		return "", err
	}
	h := sha256.New()
	whole := bufio.NewWriterSize(io.MultiWriter(f, h), 1<<20) // gzip gives it in pieces of some 200 bytes
	z, _ := gzip.NewWriterLevel(whole, level)
	_, err = io.Copy(z, in)
	if e := z.Close(); err == nil {
		err = e
	}
	if e := whole.Flush(); err == nil {
		err = e
	}
	if e := f.Close(); err == nil {
		err = e
	}
	return fmt.Sprintf("%x", h.Sum(nil)), err
}
