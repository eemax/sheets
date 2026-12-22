package main

import (
	"bufio"
	"errors"
	"flag"
	"fmt"
	"os"
	"strings"
	"sync"
	"time"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

const loadsFile = "internal/formula/testdata/excel_loads.txt"

// loads types formulas into a scratch workbook of desktop Excel, which leaves
// the cell as it was for one it cannot load, and says where the answers are
// not the ones recorded in excel_loads.txt. With words, only the functions
// named. Formulas are typed 25 at a time, each batch a workbook of its own.
// With --web it asks Excel for the web, which spares a
// desktop that a long run of questions can hang (docs/excel-oracle.md); --in
// gives other formulas, one a line, and prints each answer.
func loads(args []string) error {
	fs := flag.NewFlagSet("loads", flag.ExitOnError)
	web := fs.Bool("web", false, "ask Excel for the web")
	in := fs.String("in", "", "a file of formulas to ask about, instead of the recorded ones")
	group := fs.Int("group", 1, "with --web, how many to ask at once: more for a list Excel mostly takes")
	args = parse(fs, args)
	name := loadsFile
	if *in != "" {
		name = *in
	}
	f, err := os.Open(name)
	if err != nil {
		return err
	}
	defer f.Close()
	type line struct{ answer, formula string }
	var ls []line
	sc := bufio.NewScanner(f)
	for sc.Scan() {
		answer, formula, ok := strings.Cut(sc.Text(), "\t")
		if *in != "" {
			answer, formula, ok = "", sc.Text(), sc.Text() != ""
		}
		if !ok || strings.HasPrefix(answer, "#") {
			continue
		}
		wanted := len(args) == 0
		for _, a := range args {
			wanted = wanted || strings.HasPrefix(formula, strings.ToUpper(a)+"(")
		}
		if wanted {
			ls = append(ls, line{answer, formula})
		}
	}
	if err := sc.Err(); err != nil {
		return err
	}
	w := excel.NewWriter()
	w.Sheet("S")
	w.Cell(1, 1, excel.Num(1), "")
	w.Cell(1, 2, excel.Num(2), "")
	book, err := w.Bytes()
	if err != nil {
		return err
	}
	if *web {
		g, err := newGraph()
		if err != nil {
			return err
		}
		g.Tries, g.Timeout = 2, 15*time.Second // a formula it chokes on is left unanswered
		answers := make([]string, len(ls))
		next := make(chan [2]int)
		var wg sync.WaitGroup
		errs := make([]error, 4)
		for w := range errs {
			wg.Add(1)
			go func() {
				defer wg.Done()
				s, err := g.Open(uploadName(fmt.Sprint("loads", w)), book)
				if err != nil {
					errs[w] = err
					for range next {
					}
					return
				}
				defer s.Close()
				// A group with one Excel does not take is refused whole: halves of
				// it are asked then.
				var ask func(from, to int)
				ask = func(from, to int) {
					var rows [][]string
					for _, l := range ls[from:to] {
						rows = append(rows, []string{"=" + l.formula})
					}
					err := s.Do("PATCH", fmt.Sprintf("%s/range(address='F1:F%d')", excel.SheetPath("S"), len(rows)), map[string]any{"formulas": rows}, nil)
					var ge *excel.GraphError
					switch {
					case err == nil:
						for i := from; i < to; i++ {
							answers[i] = "kept"
						}
					case to-from > 1:
						ask(from, (from+to)/2)
						ask((from+to)/2, to)
					case errors.As(err, &ge) && ge.Status == 400:
						answers[from] = "refused"
					default:
						answers[from] = "unanswered: " + err.Error()
					}
				}
				for part := range next {
					ask(part[0], part[1])
				}
			}()
		}
		for i := 0; i < len(ls); i += *group {
			next <- [2]int{i, min(i+*group, len(ls))}
		}
		close(next)
		wg.Wait()
		wrong := 0
		for i, l := range ls {
			if *in != "" || answers[i] != l.answer {
				fmt.Printf("%s\t%s\n", answers[i], l.formula)
				wrong++
			}
		}
		fmt.Fprintf(os.Stderr, "%d formulas asked of Excel for the web, %d calls\n", len(ls), g.Calls.Load())
		if err := errors.Join(errs...); err != nil || *in != "" {
			return err
		}
		if wrong > 0 {
			return fmt.Errorf("%d answers are not the desktop's in %s", wrong, loadsFile)
		}
		return nil
	}
	d, err := excel.NewDesktop()
	if err != nil {
		return err
	}
	defer d.Close()
	quote := func(s string) string {
		return `"` + strings.ReplaceAll(strings.ReplaceAll(s, `\`, `\\`), `"`, `\"`) + `"`
	}
	wrong := 0
	for i := 0; i < len(ls); i += 25 {
		part := ls[i:min(i+25, len(ls))]
		var fs []string
		for _, l := range part {
			fs = append(fs, quote("="+l.formula))
		}
		_, res, err := d.Edit("loads.xlsx", book, `set s to sheet 1 of wb
set res to ""
repeat with f in {`+strings.Join(fs, ", ")+`}
set c to range "F9" of s
clear contents c
try
set formula2 of c to (contents of f)
end try
if has formula of c then
set res to res & "k"
else
set res to res & "r"
end if
end repeat
clear contents range "F9" of s`, "")
		if err != nil {
			return fmt.Errorf("after %d formulas, at =%s: %w", i, part[0].formula, err)
		}
		if len(res) != len(part) {
			return fmt.Errorf("Excel answered %q to %d formulas", res, len(part))
		}
		for n, l := range part {
			if *in != "" {
				fmt.Printf("%s\t%s\n", map[byte]string{'k': "kept", 'r': "refused"}[res[n]], l.formula)
			} else if got := map[byte]string{'k': "kept", 'r': "refused"}[res[n]]; got != l.answer {
				wrong++
				fmt.Printf("=%s: %s, and recorded as %s\n", l.formula, got, l.answer)
			}
		}
	}
	fmt.Fprintf(os.Stderr, "%d formulas typed, asked %s\n", len(ls), d.Source)
	if wrong > 0 {
		return fmt.Errorf("%d answers are not the ones in %s", wrong, loadsFile)
	}
	return nil
}
