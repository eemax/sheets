package main

import (
	"archive/zip"
	"bytes"
	"crypto/sha256"
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

const (
	casesDir   = "internal/engine/testdata/excel/cases"
	answersDir = "internal/engine/testdata/excel"
)

// rawDir is where raw answers go, outside the repo.
func rawDir() string {
	if d := os.Getenv("ORACLE_RAW"); d != "" {
		return d
	}
	home, _ := os.UserHomeDir()
	return filepath.Join(home, "sheets-evals", "excel")
}

// record asks both Excels the case lists, and writes their answers as the
// fixtures the tests hold sheets to. With names of families, only those, which
// have workbooks of their own (see own.go).
func record(args []string) error {
	fs := flag.NewFlagSet("record", flag.ExitOnError)
	dir := fs.String("raw", "", "folder for the raw answers (outside the repo; with --from-raw, those kept in it)")
	again := fs.Bool("from-raw", false, "write the fixtures from raw answers kept before, asking nothing")
	families := parse(fs, args)
	if len(families) > 0 {
		return recordOwn(families)
	}
	switch {
	case *dir == "" && *again:
		*dir = keptDir
	case *dir == "":
		*dir = filepath.Join(rawDir(), "record-"+time.Now().Format("2006-01-02"))
	}
	data, err := excel.ReadData(filepath.Join(casesDir, "data.txt"))
	if err != nil {
		return err
	}
	cases, err := excel.ReadCases(casesDir)
	if err != nil {
		return err
	}
	cases, _ = excel.Batches(cases) // the families with workbooks of their own are asked by name
	book, err := excel.CaseBook(data, cases)
	if err != nil {
		return err
	}
	deskFile, deskSource, webFile, askedFile := filepath.Join(*dir, "desktop.xlsx"), filepath.Join(*dir, "desktop.json"), filepath.Join(*dir, "web.json"), filepath.Join(*dir, askedName)
	if *again {
		if err := sameAsked(*dir, book); err != nil {
			return err
		}
	} else {
		if err := os.MkdirAll(*dir, 0o755); err != nil {
			return err
		}
		if err := errors.Join(os.WriteFile(filepath.Join(*dir, "cases.xlsx"), book, 0o644), os.WriteFile(askedFile, []byte(askedSum(book)), 0o644)); err != nil {
			return err
		}
		type answer struct {
			calls int64
			err   error
		}
		webDone := make(chan answer, 1)
		go func() { // the two Excels at once: they share nothing
			g, err := newGraph()
			if err != nil {
				webDone <- answer{0, err}
				return
			}
			r, err := g.Ask(uploadName("cases"), book)
			if err == nil {
				err = writeJSON(webFile, r)
			}
			webDone <- answer{g.Calls.Load(), err}
		}()
		derr := func() error {
			d, err := excel.NewDesktop()
			if err != nil {
				return err
			}
			defer d.Close()
			d.Timeout = 2 * time.Minute
			saved, _, err := d.Edit("cases.xlsx", book, "", "")
			if err != nil {
				return err
			}
			if err := writeJSON(deskSource, d.Source); err != nil {
				return err
			}
			return os.WriteFile(deskFile, saved, 0o644)
		}()
		w := <-webDone
		if err := errors.Join(derr, w.err); err != nil {
			return err
		}
		fmt.Printf("%d Graph calls\n", w.calls)
	}
	desk, src, web, err := readRaw(*dir)
	if err != nil {
		return err
	}
	if err := writeAnswers(answersDir, cases, desk, src, web); err != nil {
		return err
	}
	return keepRaw(*dir)
}

// keptDir holds a copy of the raw answers, from which a test makes the
// fixtures again: they are Excel's, unedited, and this path still works.
const keptDir = "scripts/oracle/testdata/recorded"

// askedName is the file, beside raw answers, that says what was asked.
const askedName = "asked.txt"

// askedSum is the sum of a case book's parts, however they are compressed.
func askedSum(book []byte) string {
	h := sha256.New()
	z, err := zip.NewReader(bytes.NewReader(book), int64(len(book)))
	if err != nil {
		return "not a workbook\n"
	}
	for _, f := range z.File {
		fmt.Fprintf(h, "%s %d\n", f.Name, f.UncompressedSize64)
		if r, err := f.Open(); err == nil {
			io.Copy(h, r)
			r.Close()
		}
	}
	return fmt.Sprintf("%x\n", h.Sum(nil))
}

// sameAsked makes sure that raw answers are to the case lists as they are.
func sameAsked(dir string, book []byte) error {
	kept, err := os.ReadFile(filepath.Join(dir, askedName))
	if err != nil {
		return err
	}
	if string(kept) != askedSum(book) {
		return errors.New("the case lists changed since these raw answers: record again, without --from-raw")
	}
	return nil
}

func keepRaw(dir string) error { return keepRawIn(dir, keptDir) }

func keepRawIn(dir, kept string) error {
	if a, err := filepath.Abs(dir); err == nil {
		if b, err := filepath.Abs(kept); err == nil && a == b {
			return nil // they are the kept ones
		}
	}
	if err := os.MkdirAll(kept, 0o755); err != nil {
		return err
	}
	for _, f := range []string{"desktop.xlsx", "desktop.json", "web.json", askedName} {
		b, err := os.ReadFile(filepath.Join(dir, f))
		if err == nil && f == "desktop.xlsx" {
			b, err = excel.Anonymous(b)
		}
		if err == nil {
			err = os.WriteFile(filepath.Join(kept, f), b, 0o644)
		}
		if err != nil {
			return err
		}
	}
	return nil
}

// readRaw reads the answers record kept in a folder.
func readRaw(dir string) (desk *excel.Book, src excel.Source, web *excel.Reply, err error) {
	web = &excel.Reply{}
	for f, v := range map[string]any{"web.json": web, "desktop.json": &src} {
		b, err := os.ReadFile(filepath.Join(dir, f))
		if err != nil {
			return nil, src, nil, err
		}
		if err := json.Unmarshal(b, v); err != nil {
			return nil, src, nil, err
		}
	}
	saved, err := os.ReadFile(filepath.Join(dir, "desktop.xlsx"))
	if err != nil {
		return nil, src, nil, err
	}
	desk, err = excel.ReadBook(saved)
	return desk, src, web, err
}

func writeAnswers(out string, cases []excel.Case, desk *excel.Book, src excel.Source, web *excel.Reply) error {
	files := map[string]*excel.Answers{}
	differ := 0
	for _, c := range cases {
		a := files[c.Family]
		if a == nil {
			a = &excel.Answers{Desktop: src.String(), Web: web.Source.String()}
			files[c.Family] = a
		}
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
		a.Cases = append(a.Cases, c)
	}
	for _, name := range sortedKeys(files) {
		if err := os.WriteFile(filepath.Join(out, name+".txt"), files[name].Bytes(), 0o644); err != nil {
			return err
		}
	}
	all, err := excel.ReadCases(casesDir)
	if err != nil {
		return err
	}
	listed := map[string]bool{"known": true}
	for _, c := range all {
		listed[c.Family] = true
	}
	old, _ := filepath.Glob(filepath.Join(out, "*.txt"))
	for _, f := range old {
		if n := strings.TrimSuffix(filepath.Base(f), ".txt"); !listed[n] {
			fmt.Printf("%s has no case list any more: delete it\n", f)
		}
	}
	fmt.Printf("%d answers in %d files; desktop Excel and Excel for the web differ on %d\n", len(cases), len(files), differ)
	prefixes(cases, desk)
	return nil
}

// webResult is what a formula spills to in Excel for the web, whose answers
// do not say how far: the cells filled in the room its case has.
func webResult(s *excel.ReplySheet, row, col int, of excel.Case) excel.Grid {
	rows, cols := 1, 1
	if of.Dynamic {
		for r := 0; r < of.Room(); r++ {
			for c := 0; c < 40; c++ {
				if s.At(row+r, col+c).Kind != excel.Blank {
					rows, cols = max(rows, r+1), max(cols, c+1)
				}
			}
		}
	}
	var g excel.Grid
	for r := range rows {
		var line []excel.Value
		for c := range cols {
			line = append(line, s.At(row+r, col+c))
		}
		g = append(g, line)
	}
	return g
}

var stored = regexp.MustCompile(`[A-Za-z_][A-Za-z0-9_.]*\(`)

// prefixes says where Excel stores a function under another name than
// sheets writes.
func prefixes(cases []excel.Case, desk *excel.Book) {
	seen := map[string]bool{}
	for _, c := range cases {
		r, col, _ := grid.ParseCell(c.Cell)
		k := desk.Sheet(c.Family).Cells[[2]int{r, col}]
		ours, theirs := stored.FindAllString(formula.ToFile(c.Formula), -1), stored.FindAllString(k.Stored, -1)
		if len(ours) != len(theirs) {
			continue
		}
		for i := range ours {
			if s := ours[i] + " → " + theirs[i]; !strings.EqualFold(ours[i], theirs[i]) && !seen[s] {
				seen[s] = true
				fmt.Printf("stored otherwise by Excel: sheets writes %s, Excel %s\n", ours[i], theirs[i])
			}
		}
	}
}
