// Command compare has two builds of sheets make the same random edits of the same
// workbooks, and compares what they say and the files they leave, part by part.
//
//	go run ./internal/compare [-seed 1] [-n 500] [-jobs 2] OLD NEW FOLDER|FILE...
//
// It tries what scripts/compare-builds.py does not: the looks, notes, links, rules and
// views, and cells copied, moved and cleared. A file is held to be the same where it says
// the same in other words (xlsxtest.SameSpelledOut). Each difference is printed with its
// seed, which makes it again (-seed 647 -n 1), and is to be read: it should be a change
// that was meant. It exits 1 when there are any.
package main

import (
	"bytes"
	"errors"
	"flag"
	"fmt"
	"io/fs"
	"math/rand"
	"os"
	"os/exec"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/internal/xlsxtest"
)

func main() {
	seed, n, jobs := flag.Int("seed", 1, "of the first edit"), flag.Int("n", 500, "how many edits"), flag.Int("jobs", 2, "at once")
	flag.Parse()
	if flag.NArg() < 3 {
		flag.Usage()
		os.Exit(2)
	}
	differ, err := compare(flag.Arg(0), flag.Arg(1), flag.Args()[2:], *seed, *n, *jobs)
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(2)
	}
	if differ > 0 {
		os.Exit(1)
	}
}

func compare(before, now string, from []string, seed, n, jobs int) (differ int, err error) {
	var books []string
	for _, f := range from {
		err := filepath.WalkDir(f, func(p string, d fs.DirEntry, err error) error {
			if err == nil && !d.IsDir() && strings.HasSuffix(p, ".xlsx") && !strings.HasPrefix(d.Name(), "~$") {
				books = append(books, p)
			}
			return err
		})
		if err != nil {
			return 0, err
		}
	}
	if len(books) == 0 {
		return 0, errors.New("no workbooks there")
	}
	for _, b := range []*string{&before, &now} {
		if *b, err = filepath.Abs(*b); err != nil {
			return 0, err
		}
	}
	dir, err := os.MkdirTemp("", "compare")
	if err != nil {
		return 0, err
	}
	defer os.RemoveAll(dir)
	var mu sync.Mutex
	count := map[string]int{}
	next := 0
	var g fault.Group
	for w := range jobs {
		at := filepath.Join(dir, strconv.Itoa(w))
		g.Go("compare edits", func() {
			for {
				mu.Lock()
				i := next
				next++
				mu.Unlock()
				if i >= n {
					return
				}
				kind, what, wrong := one(before, now, at, books, seed+i)
				mu.Lock()
				if wrong != nil {
					err, next = errors.Join(err, wrong), n
				}
				if count[kind]++; what != "" {
					fmt.Printf("%s: seed %d: %s\n", kind, seed+i, what)
				}
				mu.Unlock()
			}
		})
	}
	if g.Wait(); err != nil {
		return 0, err
	}
	fmt.Printf("%d the same, %d refused by both, %d unreadable, %d said otherwise, %d left otherwise\n",
		count["same"], count["refused"], count["unreadable"], count["said"], count["left"])
	return count["said"] + count["left"], nil
}

// one makes the edit of a seed with both builds.
func one(before, now, dir string, books []string, seed int) (kind, what string, err error) {
	r := rand.New(rand.NewSource(int64(seed)))
	book := books[r.Intn(len(books))]
	data, err := os.ReadFile(book)
	if err != nil {
		return "", "", err
	}
	wb, err := xlsx.ReadBytes(data)
	if err != nil || len(wb.Sheets) == 0 {
		return "unreadable", "", nil
	}
	args := edit(r, wb.Sheets[r.Intn(len(wb.Sheets))])
	what = fmt.Sprintf("%s: sheets %s", filepath.Base(book), strings.Join(args, " "))
	a, saidA, codeA, err := run(before, filepath.Join(dir, "old"), data, args)
	if err != nil {
		return "", "", err
	}
	b, saidB, codeB, err := run(now, filepath.Join(dir, "new"), data, args)
	switch {
	case err != nil:
		return "", "", err
	case codeA != codeB || saidA != saidB:
		return "said", fmt.Sprintf("%s\n  old (%d): %.300s\n  new (%d): %.300s", what, codeA, saidA, codeB, saidB), nil
	case codeA != 0:
		return "refused", "", nil
	}
	if err := xlsxtest.SameSpelledOut(a, b); err != nil {
		return "left", fmt.Sprintf("%s\n  %.900s", what, err), nil
	}
	return "same", "", nil
}

const file = "t.xlsx"

func run(binary, dir string, data []byte, args []string) (left []byte, said string, code int, err error) {
	at := filepath.Join(dir, file)
	if err = errors.Join(os.MkdirAll(dir, 0o755), os.WriteFile(at, data, 0o644)); err != nil {
		return nil, "", 0, err
	}
	c := exec.Command(binary, args...)
	c.Dir, c.Env = dir, append(os.Environ(), "GOMAXPROCS=1", "SHEETS_UNDO=off", "SHEETS_CACHE_DIR="+filepath.Join(dir, "cache"))
	var out bytes.Buffer
	c.Stdout, c.Stderr = &out, &out
	if err = c.Run(); c.ProcessState == nil {
		return nil, "", 0, err
	}
	left, err = os.ReadFile(at)
	return left, out.String(), c.ProcessState.ExitCode(), err
}

// edit is a command on cells about where those of a sheet stand.
func edit(r *rand.Rand, s *grid.Sheet) []string {
	const cols = 8
	rows := max(s.Rows(), 1)
	on := "'" + strings.ReplaceAll(s.Name, "'", "''") + "'!"
	letter := func() string { return grid.ColName(1 + r.Intn(cols)) }
	cell := func() string { return on + letter() + strconv.Itoa(1+r.Intn(rows+2)) }
	block := func() string {
		c, row := 1+r.Intn(cols), 1+r.Intn(rows+1)
		return on + grid.CellName(row, c) + ":" + grid.CellName(row+r.Intn(6), min(cols, c+r.Intn(3)))
	}
	col := func() string { c := letter(); return on + c + ":" + c }
	lines := func() string { row := 1 + r.Intn(rows+1); return fmt.Sprintf("%d:%d", row, row+r.Intn(2)) }
	all := [][]string{
		{"copy", block(), cell()}, {"copy", col(), col()}, {"copy", block(), cell(), "--format"}, {"copy", block(), cell(), "--values"},
		{"move", block(), cell()}, {"move", block(), cell()},
		{"clear", block()}, {"clear", block(), "--all"}, {"clear", col(), "--format"},
		{"style", block(), "bold", "fill=yellow"}, {"style", col(), "format=currency"}, {"style", on + lines(), "italic"},
		{"style", block(), "merge"}, {"style", on + lines(), "height=31"}, {"style", block(), "border=all"},
		{"note", cell(), "hi there"}, {"link", cell(), "https://example.com/"},
		{"view", s.Name, "--freeze", "B2"}, {"view", s.Name, "--hide", lines()}, {"view", s.Name, "--zoom", "120"},
		{"cond", block(), "> 5", "fill=red"}, {"validate", block(), "list", "a,b"},
		{"set", cell(), "7"}, {"fill", block(), "1", "2"}, {"replace", "1", "22"},
		{"rows insert", on + strconv.Itoa(1+r.Intn(rows+1))}, {"rows delete", on + strconv.Itoa(1+r.Intn(rows+1))}, {"rows group", on + lines()},
		{"cols insert", on + letter()}, {"cols delete", on + letter()},
	}
	a := all[r.Intn(len(all))]
	return slices.Concat(strings.Fields(a[0]), []string{file}, a[1:])
}
