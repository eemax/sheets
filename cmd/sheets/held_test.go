package main

import (
	"bytes"
	"cmp"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"reflect"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/undo"
	releases "github.com/eemax/sheets/internal/update"
	"github.com/eemax/sheets/internal/xlsxtest"
)

// TestScriptsHeld runs every script once more, each command first on the
// workbook held in memory, through the package a program uses, and then on the
// file as ever: both have to say the same and leave the same file, to the byte.
func TestScriptsHeld(t *testing.T) {
	for _, dir := range []string{"testdata", filepath.Join("testdata", "both")} {
		if raceSlow > 1 && dir != "testdata" {
			continue // the race detector: what it finds; the plain run has them all
		}
		t.Run(filepath.Base(dir), func(t *testing.T) { runScripts(t, dir, "always", "SHEETS_HELD=1") })
	}
}

// heldMain is main, comparing.
func heldMain() {
	fault.Loud(true)                                    // else a panic would pass for a refusal
	if v := os.Getenv("SHEETS_TEST_VERSION"); v != "" { // a release, whose server the test is (update_test.go)
		cli.Version, releases.Built, releases.Base = v, "release", os.Getenv("SHEETS_TEST_BASE")
	}
	if os.Getenv("SHEETS_HELD") == "" || os.Getenv("SHEETS_STREAM") != "always" {
		main()
		return
	}
	cli.EndOnSignal(os.Stderr)
	args := os.Args[1:]
	stdin, _ := io.ReadAll(os.Stdin)
	compare := runHeld(args, stdin)
	in := io.Reader(os.Stdin)
	if len(stdin) > 0 {
		in = bytes.NewReader(stdin)
	}
	var out, both bytes.Buffer // a program is given what is said beside the output with it
	code := cli.Main(args, in, io.MultiWriter(os.Stdout, &out, &both), io.MultiWriter(os.Stderr, &both))
	if compare != nil {
		err := compare(out.String(), code)
		if err != nil && both.Len() > out.Len() {
			err = compare(both.String(), code)
		}
		if err != nil {
			fmt.Fprintf(os.Stderr, "HELD DIFFERS: %v\n", err)
			code = 99
		}
	}
	os.Exit(code)
}

// runHeld runs a command line on a held workbook, and gives what compares it
// with the command line's own run; nil for one a held workbook has no use for.
func runHeld(args []string, stdin []byte) func(out string, code int) error {
	at := -1
	for i, a := range args {
		if a == "--help" || a == "-h" {
			return nil
		}
		if at < 0 && !strings.HasPrefix(a, "-") {
			if _, err := book.FormatOf(a); err == nil && strings.Contains(a, ".") {
				at = i
			}
		}
	}
	if at < 1 {
		return nil
	}
	for _, a := range args[at:] {
		if st, err := os.Stat(a); err == nil && st.Mode().Perm()&0o200 == 0 {
			return nil // what may not be written on the disk is no matter in memory
		}
	}
	switch args[slices.IndexFunc(args, func(a string) bool { return !strings.HasPrefix(a, "-") })] {
	case "undo", "skill", "completion", "help", "update", "version":
		return nil
	case "diff":
		if len(args) < 3 || at != 1 || strings.HasPrefix(args[2], "-") {
			return nil // it asks the undo list
		}
		if len(args) == 8 || len(args) == 10 { // git's form, whose files are on the disk
			if w, err := sheets.New("book.xlsx"); err != nil {
				return func(string, int) error { return err }
			} else if _, err := w.Run(sheets.Cmd(args...)); err == nil {
				return func(string, int) error { return errors.New("held, git's form is not refused") }
			}
			return nil
		}
	case "render":
		if !slices.ContainsFunc(args, func(a string) bool { return a == "-o" || strings.HasPrefix(a, "--output") }) {
			return nil // it names the drawing after the file's folder
		}
	}
	file := args[at]
	data, err := os.ReadFile(file)
	var w *sheets.Workbook
	switch {
	case err == nil:
		w, err = sheets.Open(filepath.Base(file), data)
	case os.IsNotExist(err):
		w, err = sheets.New(filepath.Base(file))
	}
	var c *sheets.Change
	if err == nil {
		words := append(append([]string{}, args[:at]...), args[at+1:]...)
		// The files it may name are given by those names.
		files := map[string][]byte{}
		for _, dir := range []string{".", filepath.Dir(file)} {
			beside, _ := os.ReadDir(dir)
			for _, e := range beside {
				name := filepath.Join(dir, e.Name())
				if b, err := os.ReadFile(name); err == nil && name != filepath.Clean(file) {
					files[name] = b
				}
			}
		}
		if files[w.Name()] != nil {
			return nil
		}
		c, err = w.Run(sheets.Command{Words: words, Input: string(stdin), Files: files})
	}
	return func(out string, code int) error {
		if err != nil {
			if code == 0 && !strings.Contains(out, "\nUsage:\n") { // or the help was asked for
				return fmt.Errorf("held, it is refused: %w", err)
			}
			return nil
		}
		want := code == 1
		if c.Said[0].Problems != want {
			return fmt.Errorf("the command line exits with %d; held, problems found: %v", code, c.Said[0].Problems)
		}
		// The command line goes on to what might be done next.
		said := c.Said[0].Text + c.Report()
		if volatile(c.After) {
			return nil // RAND gives each another number
		}
		if slices.Contains(args, "--json") {
			if err := sameJSON(c.Said[0].Text, out, file, c.Report()); err != nil {
				return err
			}
		} else if got, want := plain(said, file, false), plain(out, file, true); got != want {
			return fmt.Errorf("it says\n%s\nand the command line\n%s", got, want)
		}
		for name, made := range c.Said[0].Files {
			if theirs, err := os.ReadFile(name); err != nil || !bytes.Equal(theirs, made) {
				if strings.HasSuffix(name, ".xlsx") && err == nil {
					if err = xlsxtest.SameParts(theirs, made); err == nil {
						continue
					}
				}
				return fmt.Errorf("the file it made, %s, is another one: %v\n%.3000s\nnot\n%.3000s", name, err, made, theirs)
			}
		}
		now, err := os.ReadFile(file)
		if err != nil {
			return nil
		}
		mine, err := c.After.Bytes()
		if err != nil {
			return err
		}
		if strings.Contains(string(now), "RAND") || volatile(c.After) {
			return nil
		}
		theirs, err := sheets.Open(w.Name(), now)
		if err != nil {
			return err
		}
		return cmp.Or(sameCells(theirs, c.After), xlsxtest.SameParts(now, mine))
	}
}

func volatile(w *sheets.Workbook) bool {
	for _, sheet := range w.Sheets() {
		for _, c := range w.Cells(w.Used(sheet)) {
			if strings.Contains(c.Formula, "RAND") || strings.Contains(c.Formula, "NOW(") {
				return true
			}
		}
	}
	return false
}

func sameCells(a, b *sheets.Workbook) error {
	if x, y := a.Sheets(), b.Sheets(); !slices.Equal(x, y) {
		return fmt.Errorf("sheets %q, held %q", x, y)
	}
	for _, sheet := range a.Sheets() {
		if x, y := a.Used(sheet), b.Used(sheet); x != y {
			return fmt.Errorf("%s is used to %v, held %v", sheet, x, y)
		}
		for p, c := range a.Cells(a.Used(sheet)) {
			if d := b.Cell(p); c != d {
				return fmt.Errorf("%v is %+v, held %+v", p, c, d)
			}
		}
	}
	return nil
}

// sameJSON compares what is said as JSON. The command line's carries the change
// report and what to do next, which a held workbook gives apart.
func sameJSON(held, out, file, report string) error {
	read := func(s string) (any, error) {
		s = strings.ReplaceAll(s, file, filepath.Base(file))
		var v any
		d := json.NewDecoder(strings.NewReader(s))
		if err := d.Decode(&v); err != nil {
			return nil, fmt.Errorf("%w: %s", err, s)
		}
		if m, ok := v.(map[string]any); ok {
			for _, k := range []string{"change", "next", "finish", "replaced"} {
				delete(m, k)
			}
			if ws, ok := m["warnings"].([]any); ok { // the report's, which is given apart
				if ws = slices.DeleteFunc(ws, func(w any) bool { return strings.Contains(report, fmt.Sprintf("warning: %v\n", w)) }); len(ws) == 0 {
					delete(m, "warnings")
				} else {
					m["warnings"] = ws
				}
			}
		}
		return v, nil
	}
	got, err := read(held)
	want, err2 := read(out)
	if m, ok := want.(map[string]any); ok {
		delete(m, "undo")
		if m["undo_warning"] == undo.ErrDisabled.Error() {
			delete(m, "undo_warning")
		}
	}
	if err := cmp.Or(err, err2); err != nil {
		return err
	}
	if !reflect.DeepEqual(got, want) {
		return fmt.Errorf("it says\n%s\nand the command line\n%s", held, out)
	}
	return nil
}

// plain leaves out the disk's journal, what comes next and what a file replaced there.
func plain(s, file string, disk bool) string {
	var out []string
	for _, l := range strings.Split(strings.ReplaceAll(s, file, filepath.Base(file)), "\n") {
		if disk && (strings.HasPrefix(l, "undo with: ") || l == undo.ErrDisabled.Error()) {
			continue
		}
		if !strings.HasPrefix(l, "next: ") && !strings.HasPrefix(l, "      ") && !strings.HasPrefix(l, "replaced ") && l != "" {
			out = append(out, l)
		}
	}
	return strings.Join(out, "\n")
}
