package main

import (
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// caseAnswers are the recorded answers of some cases, as a workbook's.
type caseAnswers struct {
	data  *excel.Data
	cells map[string]excel.Value
	sizes map[string][2]int
}

func newCaseAnswers(data *excel.Data, cases []excel.Case) *caseAnswers {
	a := &caseAnswers{data: data, cells: map[string]excel.Value{}, sizes: map[string][2]int{}}
	for _, c := range cases {
		r, col, _ := grid.ParseCell(c.Cell)
		for i, line := range c.Want {
			for j, v := range line {
				a.cells[key(c.Family, r+i, col+j)] = v
				n := a.sizes[c.Family]
				a.sizes[c.Family] = [2]int{max(n[0], r+i), max(n[1], col+j)}
			}
		}
	}
	return a
}

func (a *caseAnswers) at(sheet string, row, col int) (excel.Value, bool) {
	if v, ok := a.data.At(sheet, row, col); ok {
		return v, true
	}
	return a.cells[key(sheet, row, col)], true
}

func (a *caseAnswers) size(sheet string) [2]int { return a.sizes[sheet] }

// product compares the recorded cases with what sheets computes from the
// workbook that holds them: its reader, engine and check --fix, not the
// engine alone, which TestExcelRecorded holds. A formula that makes sheets
// fail is found by halving, and reported.
func product(args []string) error {
	fs := flag.NewFlagSet("product", flag.ExitOnError)
	out := fs.String("out", "", "where to write every outcome but agreement, as JSON lines")
	parse(fs, args)
	data, err := excel.ReadData(filepath.Join(casesDir, "data.txt"))
	if err != nil {
		return err
	}
	listed, err := excel.ReadCases(casesDir)
	if err != nil {
		return err
	}
	own := map[string]bool{} // families whose workbook has more sheets of data
	for _, c := range listed {
		own[c.Family] = own[c.Family] || c.Own
	}
	files, _ := filepath.Glob(filepath.Join(answersDir, "*.txt"))
	total := &Comparison{Counts: map[string]int{}}
	var lines []string
	add := func(o Outcome) {
		j, _ := json.Marshal(o)
		lines = append(lines, string(j))
	}
	var look func(part []excel.Case) error
	look = func(part []excel.Case) error {
		book, err := excel.CaseBook(data, part)
		if err != nil {
			return err
		}
		c, err := compare(book, newCaseAnswers(data, part))
		var crash *crashed
		if errors.As(err, &crash) {
			if len(part) > 1 {
				return errors.Join(look(part[:len(part)/2]), look(part[len(part)/2:]))
			}
			fmt.Printf("sheets crashes on %s!%s %s: %s\n", part[0].Family, part[0].Cell, part[0].Text(), crash.what)
			total.Counts["crash"]++
			total.Formulas++
			add(Outcome{Sheet: part[0].Family, Cell: part[0].Cell, Formula: part[0].Formula, Kind: "crash", Excel: part[0].Want.String(), Why: crash.what})
			return nil
		}
		if err != nil {
			return err
		}
		total.Formulas += c.Formulas
		for k, n := range c.Counts {
			total.Counts[k] += n
		}
		if c.FixError != "" {
			fmt.Printf("%s: %s\n", part[0].Family, c.FixError)
		}
		for _, o := range c.Notable {
			add(o)
		}
		return nil
	}
	for _, f := range files {
		family := strings.TrimSuffix(filepath.Base(f), ".txt")
		if family == "known" {
			continue
		}
		b, err := os.ReadFile(f)
		if err != nil {
			return err
		}
		a, err := excel.ParseAnswers(family, b)
		if err != nil {
			return err
		}
		for i := range a.Cases {
			a.Cases[i].Own = own[family]
		}
		if err := look(a.Cases); err != nil {
			return err
		}
	}
	fmt.Printf("%d recorded cases, through sheets' own files:", total.Formulas)
	for _, k := range sortedKeys(total.Counts) {
		fmt.Printf(" %s %d;", k, total.Counts[k])
	}
	fmt.Println()
	if *out != "" {
		return os.WriteFile(*out, []byte(strings.Join(lines, "\n")+"\n"), 0o644)
	}
	return nil
}
