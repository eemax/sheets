package main

import (
	"errors"
	"flag"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"time"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

// Opened is what desktop Excel did with a file.
type Opened struct {
	File    string      `json:"file"`
	Outcome string      `json:"outcome"` // opened, refused (it would ask to repair), blocked, error
	Detail  string      `json:"detail,omitempty"`
	PDF     string      `json:"pdf,omitempty"`
	Saved   string      `json:"saved,omitempty"` // the file as Excel saved it again
	Compare *Comparison `json:"comparison,omitempty"`
}

// desktop opens files in desktop Excel, one by one, between a good file
// it must open and a broken one it must refuse.
func desktop(args []string) error {
	fs := flag.NewFlagSet("desktop", flag.ExitOnError)
	out := fs.String("out", "", "folder for the PDFs, the files Excel saved and report.json")
	wait := fs.Duration("timeout", 40*time.Second, "give up on a file Excel takes longer over")
	noPDF := fs.Bool("no-pdf", false, "print nothing: the step that hung Excel twice (docs/excel-oracle.md)")
	paths := parse(fs, args)
	files, err := workbooks(paths, "*")
	if err != nil {
		return err
	}
	if *out == "" || len(files) == 0 {
		return errors.New("desktop wants --out <dir> and workbooks")
	}
	if err := os.MkdirAll(*out, 0o755); err != nil {
		return err
	}
	d, err := excel.NewDesktop()
	if err != nil {
		return err
	}
	defer d.Close()
	d.Timeout = *wait
	report := struct {
		Source   excel.Source `json:"source"`
		Controls []Opened     `json:"controls"`
		Files    []Opened     `json:"files"`
	}{Source: d.Source}
	controls := func(when string) error {
		good, broken := faultBooks()
		for name, data := range map[string][]byte{"good": good, "broken": broken} {
			_, _, err := d.Edit("control-"+name+".xlsx", data, "", "")
			o := openedAs("control "+name+", "+when, err)
			report.Controls = append(report.Controls, o)
			if want := map[string]string{"good": "opened", "broken": "refused"}[name]; o.Outcome != want {
				return fmt.Errorf("the %s control file was %s, not %s (%s): what Excel says of the others means nothing", name, o.Outcome, want, o.Detail)
			}
		}
		return nil
	}
	defer func() { writeJSON(filepath.Join(*out, "report.json"), report) }()
	if err := controls("before"); err != nil {
		return err
	}
	counts := map[string]int{}
	for _, f := range files {
		data, err := os.ReadFile(f)
		if err != nil {
			return err
		}
		name := strings.TrimSuffix(filepath.Base(f), filepath.Ext(f))
		pdf := filepath.Join(*out, name+".pdf")
		if *noPDF {
			pdf = ""
		}
		saved, _, err := d.Edit(name+".xlsx", data, "", pdf)
		o := openedAs(f, err)
		if err == nil {
			o.PDF, o.Saved = pdf, filepath.Join(*out, name+".saved.xlsx")
			if err := os.WriteFile(o.Saved, saved, 0o644); err != nil {
				return err
			}
			b, err := excel.ReadBook(saved)
			if err != nil {
				return fmt.Errorf("%s as Excel saved it: %w", f, err)
			}
			if o.Compare, err = compare(data, savedAnswers{b}); err != nil {
				o.Detail = err.Error()
			} else {
				o.Compare.print(os.Stdout, name, 5)
			}
		}
		counts[o.Outcome]++
		if o.Outcome != "opened" {
			fmt.Printf("%s: %s: %s\n", name, o.Outcome, o.Detail)
		}
		report.Files = append(report.Files, o)
		if errors.Is(err, excel.ErrBlocked) || errors.Is(err, excel.ErrBusy) {
			return fmt.Errorf("stopped at %s: %w", f, err)
		}
	}
	if err := controls("after"); err != nil {
		return err
	}
	fmt.Printf("%d files:", len(files))
	for _, k := range sortedKeys(counts) {
		fmt.Printf(" %s %d;", k, counts[k])
	}
	fmt.Printf(" the good control opened and the broken one was refused, before and after\n  asked %s\n", d.Source)
	return nil
}

func openedAs(name string, err error) Opened {
	o := Opened{File: name, Outcome: "opened"}
	switch {
	case errors.Is(err, excel.ErrRefused):
		o.Outcome = "refused"
	case errors.Is(err, excel.ErrBlocked):
		o.Outcome = "blocked"
	case err != nil:
		o.Outcome = "error"
	}
	if err != nil {
		o.Detail = err.Error()
	}
	return o
}

// faultBooks gives a good workbook, and the same one with two merged ranges
// that overlap, which Excel calls damaged.
func faultBooks() (good, broken []byte) {
	w := excel.NewWriter()
	w.Sheet("S")
	for r := 1; r <= 3; r++ {
		w.Cell(r, 1, excel.Num(float64(r)), "")
		w.Formula(r, 2, fmt.Sprintf("A%d*2", r), excel.Plain)
	}
	good, _ = w.Bytes()
	w.Tail = `<mergeCells count="2"><mergeCell ref="D1:E2"/><mergeCell ref="D1:E2"/></mergeCells>`
	broken, _ = w.Bytes()
	return good, broken
}

// plant shows, against the real Excel for the web, that the oracle catches
// what it is for: a wrong stored value, a broken file, a missing prefix.
func plant([]string) error {
	g, err := newGraph()
	if err != nil {
		return err
	}
	good, broken := faultBooks()
	book, err := excel.ReadBook(good)
	if err != nil {
		return err
	}
	stored := func(wrong bool) []byte {
		data, _ := book.Inject(func(_ string, row, col int) (excel.Value, bool) {
			v := float64(row * 2)
			if wrong && row == 2 {
				v = 5
			}
			return excel.Num(v), col == 2
		})
		return data
	}
	w := excel.NewWriter()
	w.Sheet("S")
	w.Cell(1, 1, excel.Str("a"), "")
	w.Raw = true
	w.Formula(1, 2, `TEXTJOIN("-",TRUE,A1:A2)`, excel.Plain)
	w.Cell(2, 1, excel.Str("b"), "")
	unprefixed, _ := w.Bytes()

	failed := 0
	say := func(ok bool, what, saw string) {
		word := "caught"
		if !ok {
			word = "MISSED"
			failed++
		}
		fmt.Printf("%s: %s: %s\n", word, what, saw)
	}
	c, src, err := askAbout(g, "right", stored(false))
	if err != nil {
		return err
	}
	if c.Counts["stored"]+c.Counts["differ"] != 0 || c.Counts["agree"] != 3 {
		return fmt.Errorf("the workbook with nothing planted should agree on 3 formulas: %v", c.Counts)
	}
	fmt.Println("nothing planted: 3 of 3 formulas agree")
	c, _, err = askAbout(g, "wrong", stored(true))
	if err != nil {
		return err
	}
	saw := fmt.Sprint(c.Counts)
	for _, o := range c.All {
		if o.Stored != "" {
			saw = fmt.Sprintf("%s!%s holds %s, Excel gives %s", o.Sheet, o.Cell, o.Stored, o.Excel)
		}
	}
	say(c.Counts["stored"] == 1, "a wrong value (5 where 4 belongs)", saw)
	_, _, err = askAbout(g, "broken", broken)
	code, ok := excel.WillNotOpen(err)
	say(ok, "a broken file (two merges over the same cells)", fmt.Sprintf("Excel would not open it: %s", code))
	c, _, err = askAbout(g, "prefix", unprefixed)
	if err != nil {
		return err
	}
	say(c.Counts["unprefixed"] == 1 && c.All[0].Excel == "#NAME?", "a missing _xlfn. prefix (TEXTJOIN)", c.All[0].Why)
	fmt.Printf("asked %s; %d calls\n", src, g.Calls.Load())
	if failed > 0 {
		return fmt.Errorf("%d planted faults missed", failed)
	}
	return nil
}
