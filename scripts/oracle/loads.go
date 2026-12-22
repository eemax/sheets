package main

import (
	"bufio"
	"fmt"
	"os"
	"strings"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

const loadsFile = "internal/formula/testdata/excel_loads.txt"

// loads types formulas into a scratch workbook of desktop Excel, which leaves
// the cell as it was for one it cannot load, and says where the answers are
// not the ones recorded in excel_loads.txt. With words, only the functions
// named. Formulas are typed 25 at a time, each batch a workbook of its own.
func loads(args []string) error {
	f, err := os.Open(loadsFile)
	if err != nil {
		return err
	}
	defer f.Close()
	type line struct{ answer, formula string }
	var ls []line
	sc := bufio.NewScanner(f)
	for sc.Scan() {
		answer, formula, ok := strings.Cut(sc.Text(), "\t")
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
			if got := map[byte]string{'k': "kept", 'r': "refused"}[res[n]]; got != l.answer {
				wrong++
				fmt.Printf("=%s: %s, and recorded as %s\n", l.formula, got, l.answer)
			}
		}
	}
	fmt.Printf("%d formulas typed, asked %s\n", len(ls), d.Source)
	if wrong > 0 {
		return fmt.Errorf("%d answers are not the ones in %s", wrong, loadsFile)
	}
	return nil
}
