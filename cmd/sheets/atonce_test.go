//go:build unix

package main

import (
	"bytes"
	"errors"
	"fmt"
	"math/rand/v2"
	"os"
	"os/exec"
	"path/filepath"
	"strconv"
	"strings"
	"sync"
	"syscall"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/claim"
)

// Commands that run at once on one file: what each says it saved is in it.

// beside is one run of the program in dir, and its exit status.
func besideRun(dir string, env []string, kill time.Duration, stdin string, args ...string) (string, int) {
	cmd := exec.Command("sheets", args...)
	cmd.Dir = dir
	cmd.Env = append(append(os.Environ(), "SHEETS_CACHE_DIR="+filepath.Join(dir, "cache")), env...)
	cmd.Stdin = strings.NewReader(stdin)
	var out bytes.Buffer
	cmd.Stdout, cmd.Stderr = &out, &out
	if err := cmd.Start(); err != nil {
		return err.Error(), -1
	}
	if kill > 0 {
		time.AfterFunc(kill, func() { cmd.Process.Signal(syscall.SIGKILL) })
	}
	err := cmd.Wait()
	if exit := (*exec.ExitError)(nil); errors.As(err, &exit) {
		return out.String(), exit.ExitCode()
	} else if err != nil {
		return err.Error(), -1
	}
	return out.String(), 0
}

// TestNoEditIsLost has 20 commands of many kinds at one file, some of them killed: ROUNDS=n
// for more.
func TestNoEditIsLost(t *testing.T) {
	rounds := 4
	if n, err := strconv.Atoi(os.Getenv("ROUNDS")); err == nil {
		rounds = n
	}
	for _, name := range []string{"book.xlsx", "new.xlsx", "list.csv"} {
		t.Run(name, func(t *testing.T) {
			t.Parallel()
			for round := range rounds {
				noEditLost(t, name, round)
			}
		})
	}
}

func noEditLost(t *testing.T, name string, round int) {
	dir := t.TempDir()
	sheet := "Data!"
	if name == "list.csv" {
		sheet = ""
	}
	run := func(kill time.Duration, stdin string, args ...string) (string, int) {
		return besideRun(dir, nil, kill, stdin, args...)
	}
	if name != "new.xlsx" { // which all of them would make
		if out, code := run(0, "Key\tV\nb\t1\na\t2\n", "write", name, sheet+"A1"); code != 0 {
			t.Fatal(out)
		}
	}
	const n = 20
	var wg sync.WaitGroup
	codes, says := make([]int, n), make([]string, n)
	for i := range n {
		at, value := fmt.Sprintf("%sZ%d", sheet, i+10), strconv.Itoa(1000+i)
		args, stdin := []string{"set", name, at, value}, ""
		switch i % 5 {
		case 1:
			args, stdin = []string{"write", name, at}, value+"\n"
		case 2:
			args, stdin = []string{"do", name}, "set "+at+" "+value+"\nset "+at+" "+value+"\n"
		case 3:
			if name == "book.xlsx" { // goes without the rows of the file
				args = []string{"do", name, "style Data!A1 bold", "set " + at + " " + value, "note Data!A1 " + value}
			}
		case 4:
			if i == 4 && name != "new.xlsx" { // changes no value
				args = []string{"sort", name, sheet + "A1:B3", "Key"}
			}
		}
		kill := time.Duration(0)
		if round > 0 && i%4 == 0 {
			kill = time.Duration(rand.IntN(400)+1) * time.Millisecond
		}
		wg.Go(func() { says[i], codes[i] = run(kill, stdin, args...) })
	}
	wg.Wait()
	out, code := run(0, "", "read", name, sheet+"Z10:Z"+strconv.Itoa(9+n), "--json")
	if code != 0 {
		t.Fatalf("round %d: %s", round, out)
	}
	for i := range n {
		if i == 4 && name != "new.xlsx" {
			if codes[i] == 0 {
				first, _ := run(0, "", "read", name, sheet+"A2:A2", "--json")
				if !strings.Contains(first, `"a"`) {
					t.Errorf("round %d: sorted, and the first is %s", round, first)
				}
			}
			continue
		}
		switch there := strings.Contains(out, strconv.Itoa(1000+i)); {
		case codes[i] == 0 && !there:
			t.Errorf("round %d: command %d said it saved, and its edit is gone: %s", round, i, says[i])
		case codes[i] > 0:
			t.Errorf("round %d: command %d failed: %s", round, i, says[i])
		}
	}
	began := time.Now()
	if out, code := run(0, "", "set", name, sheet+"AA1", "1"); code != 0 || time.Since(began) > 20*time.Second {
		t.Errorf("round %d: the next command after %v: %s", round, time.Since(began), out)
	}
	files, _ := os.ReadDir(dir)
	for _, f := range files {
		if f.Name() != name && f.Name() != "cache" {
			t.Errorf("round %d: %s is left behind", round, f.Name())
		}
	}
}

// TestBusy: a file that stays claimed is left alone, and can still be read.
func TestBusy(t *testing.T) {
	dir := t.TempDir()
	at := filepath.Join(dir, "book.xlsx")
	if out, code := besideRun(dir, nil, 0, "", "set", at, "S!A1", "5"); code != 0 {
		t.Fatal(out)
	}
	before, _ := os.ReadFile(at)
	c, err := claim.Take(at, 0)
	if err != nil {
		t.Fatal(err)
	}
	wait := []string{"SHEETS_WAIT=0.2"}
	for _, args := range [][]string{{"set", at, "S!A1", "6"}, {"style", at, "S!A1", "bold"}, {"do", at, "set S!A1 6"}, {"undo", at}, {"fmt", at}, {"check", at, "--fix"},
		{"convert", at, at + ".csv"}} {
		out, code := besideRun(dir, wait, 0, "", args...)
		if args[0] == "convert" { // it only reads the busy one
			if code != 0 {
				t.Errorf("%v: exit %d: %s", args, code, out)
			}
			continue
		}
		if code != 3 || !strings.Contains(out, "busy") || !strings.Contains(out, "nothing was changed") {
			t.Errorf("%v: exit %d: %s", args, code, out)
		}
	}
	for _, args := range [][]string{{"read", at}, {"info", at}, {"undo", at, "--list"}, {"fmt", at, "--dry-run"}, {"set", at, "S!A1", "6", "--dry-run"}, {"style", at, "S!A1", "bold", "--dry-run"},
		{"do", at, "read S", "info"}, {"query", at, "select 1"}, {"check", at},
		{"chart", "list", at}, {"note", at, "--list"}, {"style", at, "--list"}, {"cond", at, "S", "--list"}, {"view", at}} { // all of them: TestReadingNeverWaits
		if out, code := besideRun(dir, []string{"SHEETS_WAIT=30"}, 5*time.Second, "", args...); code != 0 && !strings.Contains(out, "no tables") {
			t.Errorf("%v: exit %d: %s", args, code, out)
		}
	}
	if now, _ := os.ReadFile(at); !bytes.Equal(now, before) {
		t.Error("the file is not as it was")
	}
	c.Release()
	if out, code := besideRun(dir, wait, 0, "", "set", at, "S!A1", "6"); code != 0 {
		t.Errorf("exit %d: %s", code, out)
	}
}

// TestOneFileOfManyNames: edits by a link, another folder's or another spelling reach the one
// file, whose names stay as they are.
func TestOneFileOfManyNames(t *testing.T) {
	dir := t.TempDir()
	at := func(name string) string { return filepath.Join(dir, name) }
	if out, code := besideRun(dir, nil, 0, "", "set", at("book.xlsx"), "S!A1", "1"); code != 0 {
		t.Fatal(out)
	}
	names := []string{"book.xlsx", "soft.xlsx", "hard.xlsx", "folder/book.xlsx"}
	for _, err := range []error{os.Symlink("book.xlsx", at("soft.xlsx")), os.Link(at("book.xlsx"), at("hard.xlsx")), os.Symlink(".", at("folder"))} {
		if err != nil {
			t.Fatal(err)
		}
	}
	if _, err := os.Stat(at("BOOK.xlsx")); err == nil {
		names = append(names, "BOOK.xlsx")
	}
	var wg sync.WaitGroup
	for i := range 20 {
		wg.Go(func() {
			if out, code := besideRun(dir, nil, 0, "", "set", at(names[i%len(names)]), fmt.Sprintf("S!B%d", i+1), strconv.Itoa(1000+i)); code != 0 {
				t.Errorf("exit %d: %s", code, out)
			}
		})
	}
	wg.Wait()
	for _, name := range names {
		out, _ := besideRun(dir, nil, 0, "", "read", at(name), "S!B1:B20")
		for i := range 20 {
			if !strings.Contains(out, strconv.Itoa(1000+i)) {
				t.Errorf("%s has no %d", name, 1000+i)
			}
		}
	}
	if to, err := os.Readlink(at("soft.xlsx")); err != nil || to != "book.xlsx" {
		t.Errorf("the link is gone: %v", err)
	}
	// A change by one of the names the system takes for the same path is undone by another.
	// A hard link has a journal of its own, and undo leaves alone what that one changed.
	if out, code := besideRun(dir, nil, 0, "", "set", at(names[len(names)-1]), "S!C1", "5"); code != 0 {
		t.Fatal(out)
	}
	if out, code := besideRun(dir, nil, 0, "", "undo", at("soft.xlsx")); code != 0 {
		t.Errorf("undo: %s", out)
	}
}

// TestChangedMeanwhile: another program replaces the file while a command works on it.
func TestChangedMeanwhile(t *testing.T) {
	for _, name := range []string{"book.xlsx", "list.csv"} {
		dir := t.TempDir()
		at, pipe := filepath.Join(dir, name), filepath.Join(dir, "pipe")
		if out, code := besideRun(dir, nil, 0, "", "set", at, "A1", "1"); code != 0 {
			t.Fatal(out)
		}
		theirs, _ := os.ReadFile(at)
		theirs = append(bytes.Clone(theirs), "\n"...)
		if err := syscall.Mkfifo(pipe, 0o600); err != nil {
			t.Fatal(err)
		}
		done := make(chan struct{})
		var out string
		var code int
		go func() {
			defer close(done)
			out, code = besideRun(dir, nil, 0, "", "do", at, "set B1 2", "write C1 -i pipe")
		}()
		f, err := os.OpenFile(pipe, os.O_WRONLY, 0) // the batch has read the workbook by now
		if err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(at+".new", theirs, 0o644); err != nil {
			t.Fatal(err)
		}
		if err := os.Rename(at+".new", at); err != nil {
			t.Fatal(err)
		}
		f.WriteString("3\n")
		f.Close()
		<-done
		if now, _ := os.ReadFile(at); code != 3 || !strings.Contains(out, "another program") || !bytes.Equal(now, theirs) {
			t.Errorf("%s: exit %d, theirs kept %v: %s", name, code, bytes.Equal(now, theirs), out)
		}
	}
}

// TestInterrupted: a command that is interrupted says whether the file was saved, and leaves
// nothing beside it.
func TestInterrupted(t *testing.T) {
	dir := t.TempDir()
	at, pipe := filepath.Join(dir, "book.xlsx"), filepath.Join(dir, "pipe")
	if out, code := besideRun(dir, nil, 0, "", "set", at, "S!A1", "1"); code != 0 {
		t.Fatal(out)
	}
	before, _ := os.ReadFile(at)
	if err := syscall.Mkfifo(pipe, 0o600); err != nil {
		t.Fatal(err)
	}
	cmd := exec.Command("sheets", "do", at, "write S!C1 -i pipe")
	cmd.Dir = dir
	cmd.Env = append(os.Environ(), "SHEETS_CACHE_DIR="+filepath.Join(dir, "cache"))
	var out bytes.Buffer
	cmd.Stderr = &out
	if err := cmd.Start(); err != nil {
		t.Fatal(err)
	}
	f, err := os.OpenFile(pipe, os.O_WRONLY, 0)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	cmd.Process.Signal(syscall.SIGTERM) // ctrl-C may be ignored where the tests run
	cmd.Wait()
	if now, _ := os.ReadFile(at); cmd.ProcessState.ExitCode() != 143 || !strings.Contains(out.String(), "nothing was saved") || !bytes.Equal(now, before) {
		t.Errorf("%v: %s", cmd.ProcessState, out.String())
	}
	if left, _ := filepath.Glob(filepath.Join(dir, ".*")); len(left) > 0 {
		t.Errorf("left behind: %v", left)
	}
}

func TestClosedOutput(t *testing.T) {
	dir := t.TempDir()
	for _, args := range [][]string{{"do", "book.xlsx", "set S!A1 first", "set S!A2 second"}, {"set", "book.xlsx", "S!A2", "last"}} {
		r, w, err := os.Pipe()
		if err != nil {
			t.Fatal(err)
		}
		r.Close()
		cmd := exec.Command("sheets", args...)
		cmd.Dir = dir
		cmd.Stdout = w
		cmd.Stderr = w
		err = cmd.Run()
		w.Close()
		if err != nil {
			t.Fatal(err)
		}
		if _, err := os.Stat(filepath.Join(dir, ".book.xlsx.sheets-lock")); !os.IsNotExist(err) {
			t.Fatalf("lock after %v: %v", args, err)
		}
		out, code := besideRun(dir, nil, 0, "", "read", "book.xlsx")
		if code != 0 || !strings.Contains(out, "first") || !strings.Contains(out, strings.TrimPrefix(args[len(args)-1], "set S!A2 ")) {
			t.Fatalf("%v: %s", args, out)
		}
	}
}
