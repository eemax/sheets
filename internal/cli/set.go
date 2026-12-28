package cli

import (
	"errors"
	"fmt"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

type setResult struct {
	File     string         `json:"file"`
	Cells    []setCell      `json:"cells"`
	Formulas *formulaReport `json:"formulas,omitempty"`
	Warnings []string       `json:"warnings,omitempty"`
}

type setCell struct {
	Ref   string `json:"ref"`
	Input string `json:"input"`
	Cells int    `json:"cells"`
	New   string `json:"created,omitempty"` // "file" or "sheet", when the cell made it
}

// spillsOver tells whether values spilled from a cell would meet others, for
// which Excel shows #SPILL!.
func spillsOver(s *grid.Sheet, row, col int, v [][]grid.Cell, taken map[[2]int]bool) bool {
	for i, line := range v {
		for j := range line {
			at := [2]int{row + i, col + j}
			if (i > 0 || j > 0) && (taken[at] || at[0] > grid.MaxRows || at[1] > grid.MaxCols || s != nil && s.Get(at[0], at[1]).Kind != grid.Empty) {
				return true
			}
		}
	}
	return false
}

func (a *app) setCmd() *cobra.Command {
	var raw bool
	cmd := &cobra.Command{
		Use:   "set <file> <cell> <value> [<cell> <value> ...]",
		Short: "Set cells to values or formulas",
		Long: `Set one or more cells. A cell is Sheet!B4 or B4 (first sheet). Values are
typed like 'sheets write' input; start a formula with =.

A range fills every cell. Formulas are filled the way Excel fills down or
right, shifting relative references:

  sheets set book.xlsx 'Data!E2:E100' '=C2*D2'    # E3 gets =C3*D3, ...
  sheets set book.xlsx 'Data!E2:E100' '=C{r}*D{r}' # the same; {r} is the row
  sheets set book.xlsx 'Data[Margin]' '=C{r}/D{r}' # the Margin column's data rows

A table reference names the cells of a table, as for sheets style: the
table is a sheet holding one, or an Excel table; its column must have a
header already.

An empty value clears a cell. A missing file is created.
` + newSheetHelp,
		Args: func(cmd *cobra.Command, args []string) error {
			if len(args) < 3 || len(args)%2 == 0 {
				return errors.New("expected <file> followed by <cell> <value> pairs")
			}
			return nil
		},
		RunE: func(cmd *cobra.Command, args []string) error {
			ed, err := a.lineEditor(args[0], true)
			if err != nil {
				return err
			}
			defer ed.Close()
			res := setResult{File: args[0]}
			var toEval []cellRef
			// A CSV file holds values: formulas there compute them, all from
			// the file as it stands before this command, so that one may
			// read the cells it replaces (=ROUND(D{r}*1.05,2) over D).
			vo, valuesOnly := ed.(book.ValuesOnly)
			valuesOnly = valuesOnly && vo.HoldsValues()
			type write struct {
				sheet    string
				row, col int
				v        input.Value
			}
			var writes []write
			told := "" // the sheet an address before this one names
			for i := 1; i < len(args); i += 2 {
				var sheet string
				var rg *grid.Range
				made := ""
				if strings.Contains(args[i], "[") {
					// A table reference: the cells it names (Sales[Margin],
					// that column's data rows).
					if sheet, rg, err = analyze.Resolve(ed.Workbook(), args[i]); err == nil {
						a.leftOut(ed.Workbook(), sheet, args[i], rg)
					}
				} else {
					var created bool
					if sheet, created, rg, err = sheetFor(ed, args[0], args[i]); created {
						made = "sheet"
					}
					if ed.Created() && i == 1 {
						made = "file"
					}
				}
				if err != nil {
					for j := 2; j < i; j += 2 {
						if name := strings.TrimSpace(args[j]); name != "" && strings.Contains(strings.ToLower(args[i]), "["+strings.ToLower(name)+"]") {
							return fmt.Errorf("%w; its header is only being written here: set it first, in a command (or a line of do) before this one", err)
						}
					}
					return err
				}
				if r, err := grid.ParseRef(args[i], func(n string) bool { return ed.Workbook().Sheet(n) != nil }); err == nil && !strings.Contains(args[i], "[") {
					if r.Sheet != "" {
						told = sheet
					} else if told != "" && !strings.EqualFold(told, sheet) {
						return fmt.Errorf("%q names no sheet, and would go to the first, %s, though an address before it names %s: say which, as %s or %s; nothing was written",
							args[i], grid.QuoteSheet(sheet), grid.QuoteSheet(told), shellQuote(grid.QuoteSheet(told)+"!"+args[i]), shellQuote(grid.QuoteSheet(sheet)+"!"+args[i]))
					}
				}
				if rg == nil {
					return fmt.Errorf("%q: give a cell such as B4 or Sheet!B4", args[i])
				}
				if rg.OpenDown() || rg.OpenRight() {
					return fmt.Errorf("%q: whole rows or columns cannot be set; give a bounded range", args[i])
				}
				v := input.Parse(args[i+1], raw)
				if v.Formula != "" {
					if v.Formula, err = sheetTableRefs(ed.Workbook(), v.Formula); err != nil {
						return err
					}
				}
				for r := rg.R1; r <= rg.R2; r++ {
					for c := rg.C1; c <= rg.C2; c++ {
						cv := v
						if v.Formula != "" && formula.HasRowPlaceholder(v.Formula) {
							cv.Formula = formula.FillRow(v.Formula, r)
							toEval = append(toEval, writtenAt(sheet, r, c, cv.Formula))
						} else if v.Formula != "" {
							cv.Formula = formula.Shift(v.Formula, r-rg.R1, c-rg.C1)
							toEval = append(toEval, writtenAt(sheet, r, c, cv.Formula))
						}
						writes = append(writes, write{sheet, r, c, cv})
					}
				}
				res.Cells = append(res.Cells, setCell{Ref: grid.FormatRef(sheet, *rg), Input: args[i+1], Cells: rg.Rows() * rg.Cols(), New: made})
			}
			var computed []string
			if valuesOnly {
				var unknown []string
				taken := map[[2]int]bool{} // cells written, and those spilled into
				for _, w := range writes {
					taken[[2]int{w.row, w.col}] = true
				}
				for k, w := range writes {
					if w.v.Formula == "" {
						continue
					}
					v, why, ok := vo.EvalAt(w.sheet, w.row, w.col, w.v.Formula)
					if !ok {
						unknown = append(unknown, fmt.Sprintf("%s (%s)", grid.CellName(w.row, w.col), why))
						continue
					}
					if spillsOver(ed.Workbook().Sheet(w.sheet), w.row, w.col, v, taken) {
						v = [][]grid.Cell{{{Kind: grid.Error, Text: "#SPILL!"}}}
					}
					for i, line := range v {
						for j, x := range line {
							value := input.Value{Kind: x.Kind, Num: x.Num, Text: x.Text, Bool: x.Bool, Result: true}
							if r, err := strconv.ParseFloat(grid.FormatNumber(x.Num), 64); err == nil && x.Kind == grid.Number {
								value.Num = r // without the noise of binary arithmetic behind the 15th digit
							}
							if i == 0 && j == 0 {
								writes[k].v = value
								continue
							}
							taken[[2]int{w.row + i, w.col + j}] = true
							writes = append(writes, write{w.sheet, w.row + i, w.col + j, value})
						}
					}
					computed = append(computed, grid.CellName(w.row, w.col))
				}
				if len(unknown) > 0 {
					return fmt.Errorf("%s holds values only, and the sheets calculator cannot compute %s; nothing was saved", args[0], strings.Join(unknown[:min(5, len(unknown))], ", "))
				}
			}
			var check xlsx.EntryCheck
			kept := keptTexts{}
			same := !ed.Created() && !valuesOnly
			original := ed
			if r := a.runEd; r != nil {
				// The last line saves the whole run, even if only an earlier line wrote.
				same = same && !r.pending
				original = r.Editor
			}
			for _, c := range res.Cells {
				same = same && c.New == ""
			}
			for _, w := range writes {
				same = same && check.Same(original, w.sheet, w.row, w.col, w.v)
				kept.add(w.sheet, w.row, w.col, w.v)
				if err := ed.Set(w.sheet, w.row, w.col, w.v); err != nil {
					return err
				}
			}
			if err := a.saveRange(args[0], ed, same); err != nil {
				return err
			}

			res.Warnings = append(ed.Warnings(), kept.say(ed.Workbook())...)
			if len(computed) > 0 {
				list := computed
				if len(list) > 5 {
					list = append(list[:5:5], fmt.Sprintf("and %d more", len(computed)-5))
				}
				res.Warnings = append(res.Warnings, fmt.Sprintf("%s is a CSV file, which holds values: %s saved as %s, computed from the values before this change (convert the file to .xlsx to keep formulas)",
					args[0], strings.Join(list, ", "), map[bool]string{true: "its result", false: "their results"}[len(computed) == 1]))
			}
			if a.runEd != nil && len(toEval) > 0 && a.runEd.left > 1 {
				a.afterSave = func() error {
					res.Formulas = evaluateFormulas(ed, toEval, true)
					return a.showSet(res)
				}
				return nil
			}
			res.Formulas = evaluateFormulas(ed, toEval, true)
			return a.showSet(res)
		},
	}
	cmd.Flags().BoolVar(&raw, "raw", false, "store values as text, never as numbers or formulas")
	return cmd
}

func (a *app) showSet(res setResult) error {
	if a.json {
		return a.printJSON(res)
	}
	a.printDryRun()
	for _, c := range res.Cells {
		line := fmt.Sprintf("%s ← %s", c.Ref, c.Input)
		if c.Cells > 1 {
			line += fmt.Sprintf(" (%d cells)", c.Cells)
		}
		if c.New != "" {
			line += " (new " + c.New + ")"
		}
		a.say(c.New != "", "%s\n", line)
	}
	a.printFormulaReport(res.Formulas)
	a.printWarnings(res.Warnings)
	return nil
}
