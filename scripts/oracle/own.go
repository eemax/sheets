package main

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"time"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// Families of cases asked in workbooks of their own (excel.OwnMark): a hundred
// formulas at a time, so that desktop Excel is free for others in between, and
// without asking the thousands of the other lists again. The raw answers are
// kept beside theirs, a folder a workbook: recorded/groupby-1.

// recordOwn asks both Excels about families, writes their fixtures, and keeps
// the raw answers.
func recordOwn(families []string) error {
	data, cases, err := readOwn()
	if err != nil {
		return err
	}
	_, batches := excel.Batches(cases)
	known := map[string]bool{}
	for _, b := range batches {
		known[b[0].Family] = true
	}
	for _, f := range families {
		if !known[f] {
			return fmt.Errorf("%s is no family with workbooks of its own (a line %q in its list makes it one)", f, excel.OwnMark)
		}
	}
	batches = slices.DeleteFunc(batches, func(b []excel.Case) bool { return !slices.Contains(families, b[0].Family) })
	books := make([][]byte, len(batches))
	for i, b := range batches {
		if books[i], err = excel.CaseBook(data, b); err != nil {
			return err
		}
	}
	tmp := make([]string, len(batches))
	names := ownNames(batches)
	raw := filepath.Join(rawDir(), "record-"+time.Now().Format("2006-01-02")+"-own")
	for i := range batches {
		tmp[i] = filepath.Join(raw, names[i])
		if err := errors.Join(os.MkdirAll(tmp[i], 0o755),
			os.WriteFile(filepath.Join(tmp[i], "cases.xlsx"), books[i], 0o644),
			os.WriteFile(filepath.Join(tmp[i], askedName), []byte(askedSum(books[i])), 0o644)); err != nil {
			return err
		}
	}
	webDone := make(chan error, 1)
	go func() { // the web, whose lock is none
		g, err := newGraph()
		for i := range batches {
			if err != nil {
				break
			}
			var r *excel.Reply
			if r, err = g.Ask(uploadName(names[i]), books[i]); err == nil {
				err = writeJSON(filepath.Join(tmp[i], "web.json"), r)
			}
			if err != nil {
				err = fmt.Errorf("%s, on the web: %w", names[i], err)
			}
		}
		if g != nil {
			fmt.Printf("%d Graph calls\n", g.Calls.Load())
		}
		webDone <- err
	}()
	var derr error
	for i := range batches {
		if derr = askDesktop(tmp[i], books[i]); derr != nil {
			derr = fmt.Errorf("%s, on the desktop: %w", names[i], derr)
			break
		}
		fmt.Printf("%s: %d formulas\n", names[i], len(batches[i]))
	}
	if err := errors.Join(derr, <-webDone); err != nil {
		return err
	}
	for i := range batches {
		if err := keepRawIn(tmp[i], filepath.Join(keptDir, names[i])); err != nil {
			return err
		}
	}
	return writeOwn(answersDir, keptDir, batches)
}

func readOwn() (*excel.Data, []excel.Case, error) {
	data, err := excel.ReadData(filepath.Join(casesDir, "data.txt"))
	if err != nil {
		return nil, nil, err
	}
	cases, err := excel.ReadCases(casesDir)
	return data, cases, err
}

// ownNames names each workbook: its family and which of its it is.
func ownNames(batches [][]excel.Case) []string {
	out, n := make([]string, len(batches)), 0
	for i, b := range batches {
		if n++; i == 0 || batches[i-1][0].Family != b[0].Family {
			n = 1
		}
		out[i] = fmt.Sprintf("%s-%d", b[0].Family, n)
	}
	return out
}

// askDesktop has desktop Excel compute one workbook, holding its lock.
func askDesktop(dir string, book []byte) error {
	free, err := lockDesktop("oracle record")
	if err != nil {
		return err
	}
	defer free()
	d, err := excel.NewDesktop()
	if err != nil {
		return err
	}
	defer d.Close()
	d.Timeout = 5 * time.Minute
	saved, _, err := d.Edit("cases.xlsx", book, "", "")
	if err != nil {
		return err
	}
	return errors.Join(writeJSON(filepath.Join(dir, "desktop.json"), d.Source), os.WriteFile(filepath.Join(dir, "desktop.xlsx"), saved, 0o644))
}

// lockDesktop takes the lock of desktop Excel, which every session on this Mac
// shares (docs/excel-oracle.md), and gives what frees it.
func lockDesktop(owner string) (func(), error) {
	lock := filepath.Join(rawDir(), "desktop.lock")
	for i := 0; os.Mkdir(lock, 0o755) != nil; i++ {
		if i == 600 {
			return nil, fmt.Errorf("%s has been taken for 20 minutes", lock)
		}
		time.Sleep(2 * time.Second)
	}
	free := func() { os.RemoveAll(lock) }
	if err := os.WriteFile(filepath.Join(lock, "owner"), []byte(owner+"\n"), 0o644); err != nil {
		free()
		return nil, err
	}
	return free, nil
}

// writeOwn writes the fixtures of families from the raw answers kept.
func writeOwn(out, kept string, batches [][]excel.Case) error {
	files, total, differ := map[string]*excel.Answers{}, 0, 0
	names := ownNames(batches)
	for i, b := range batches {
		desk, src, web, err := readRaw(filepath.Join(kept, names[i]))
		if err != nil {
			return err
		}
		a := files[b[0].Family]
		if a == nil {
			a = &excel.Answers{Desktop: src.String(), Web: web.Source.String()}
			files[b[0].Family] = a
		}
		for _, c := range b {
			r, col, _ := grid.ParseCell(c.Cell)
			d, w := desk.Sheet(c.Family), web.Sheet(c.Family)
			if d == nil || w == nil || d.Cells[[2]int{r, col}] == nil {
				return fmt.Errorf("%s!%s: no answer", c.Family, c.Cell)
			}
			c.Want = d.Result(r, col)
			if got := webResult(w, r, col, c); excel.CompareGrids(c.Want, got) == excel.Differs {
				c.Web = got
				differ++
			}
			total++
			a.Cases = append(a.Cases, c)
		}
		prefixes(b, desk)
	}
	for _, name := range sortedKeys(files) {
		if err := os.WriteFile(filepath.Join(out, name+".txt"), files[name].Bytes(), 0o644); err != nil {
			return err
		}
	}
	fmt.Printf("%d answers in %d files with workbooks of their own; desktop Excel and Excel for the web differ on %d\n", total, len(files), differ)
	return nil
}
