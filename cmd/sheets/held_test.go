package main

import (
	"archive/zip"
	"bytes"
	"cmp"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/cli"
)

// TestScriptsHeld runs every script once more, each command first on the
// workbook held in memory, through the package a program uses, and then on the
// file as ever: both have to say the same and leave the same file, to the byte.
func TestScriptsHeld(t *testing.T) {
	for _, dir := range []string{"testdata", filepath.Join("testdata", "both")} {
		t.Run(filepath.Base(dir), func(t *testing.T) { runScripts(t, dir, "always", "SHEETS_HELD=1") })
	}
}

// heldMain is main, comparing.
func heldMain() {
	args := os.Args[1:]
	held := os.Getenv("SHEETS_HELD") != "" && os.Getenv("SHEETS_STREAM") == "always"
	var stdin []byte
	if held {
		stdin, _ = io.ReadAll(os.Stdin)
	}
	var compare func(out string, code int) error
	if held {
		compare = runHeld(args, stdin)
	}
	in := io.Reader(os.Stdin)
	if len(stdin) > 0 {
		in = bytes.NewReader(stdin)
	}
	var out bytes.Buffer
	code := cli.Main(args, in, io.MultiWriter(os.Stdout, &out), os.Stderr)
	if compare != nil {
		if err := compare(out.String(), code); err != nil {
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
		if a == "--json" || a == "--help" || a == "-h" || strings.HasPrefix(a, "--against") {
			return nil // JSON carries the change report within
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
	switch args[0] {
	case "undo", "skill", "completion", "convert", "diff", "render", "help", "expect":
		return nil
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
		c, err = w.Run(sheets.Command{Words: words, Input: string(stdin)})
	}
	return func(out string, code int) error {
		if err != nil {
			if code == 0 {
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
		if got, want := plain(said, file), plain(out, file); got != want {
			return fmt.Errorf("it says\n%s\nand the command line\n%s", got, want)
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
		return cmp.Or(sameCells(theirs, c.After), sameParts(now, mine))
	}
}

// sameParts compares two files part by part: a workbook made anew says when, and
// its zip then differs.
func sameParts(a, b []byte) error {
	if bytes.Equal(a, b) {
		return nil
	}
	x, err := zip.NewReader(bytes.NewReader(a), int64(len(a)))
	if err != nil {
		return fmt.Errorf("the file is another one: %d bytes, %d held", len(a), len(b))
	}
	y, err := zip.NewReader(bytes.NewReader(b), int64(len(b)))
	if err != nil {
		return err
	}
	if len(x.File) != len(y.File) {
		return fmt.Errorf("the file has %d parts, %d held", len(x.File), len(y.File))
	}
	for i, f := range x.File {
		g := y.File[i]
		if f.Name != g.Name {
			return fmt.Errorf("part %d is %s, held %s", i, f.Name, g.Name)
		}
		p, q := content(f), content(g)
		if loose(f.Name, p) != loose(f.Name, q) {
			at := 0
			for at < len(p) && at < len(q) && p[at] == q[at] {
				at++
			}
			from := max(at-80, 0)
			return fmt.Errorf("%s is another one:\n%.200s\nheld\n%.200s", f.Name, p[from:], q[from:])
		}
	}
	return nil
}

var times = regexp.MustCompile(`\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ|v2 [0-9a-f]{64}`) // and the print of the results, which counts the strings

// loose leaves out what differs from one run to the next, on disk too: the
// order of the package's types, and of the shared strings (what the cells hold
// is compared by sameCells).
func loose(part, s string) string {
	switch {
	case part == "[Content_Types].xml":
		types := strings.Split(s, "<")
		slices.Sort(types)
		s = strings.Join(types, "<")
	case part == "xl/sharedStrings.xml":
		return ""
	case strings.HasPrefix(part, "xl/worksheets/"):
		s = shared.ReplaceAllString(s, "")
	}
	return times.ReplaceAllString(s, "")
}

var shared = regexp.MustCompile(`t="s"><v>\d+`)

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

func content(f *zip.File) string {
	r, err := f.Open()
	if err != nil {
		return err.Error()
	}
	defer r.Close()
	b, err := io.ReadAll(r)
	if err != nil {
		return err.Error()
	}
	return string(b)
}

func plain(s, file string) string {
	var out []string
	for _, l := range strings.Split(strings.ReplaceAll(s, file, filepath.Base(file)), "\n") {
		if !strings.HasPrefix(l, "next: ") && !strings.HasPrefix(l, "      ") && l != "" {
			out = append(out, l)
		}
	}
	return strings.Join(out, "\n")
}
