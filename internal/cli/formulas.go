package cli

import (
	"fmt"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// formulaReport tells an agent what the formulas it just wrote evaluate to.
type formulaReport struct {
	Values      []formulaValue `json:"values,omitempty"`      // a few results, to sanity-check
	Errors      []formulaValue `json:"errors,omitempty"`      // #DIV/0!, #REF!, ...
	Unevaluated []formulaValue `json:"unevaluated,omitempty"` // the calculator cannot compute these; Excel will
	More        int            `json:"more,omitempty"`        // results evaluated but not listed
	Skipped     int            `json:"skipped,omitempty"`     // not looked at for this report, which stops at a limit; they are worked out all the same
	NoSheet     []noSheet      `json:"no_sheet,omitempty"`    // sheets they name that are not there
}

// noSheet is a sheet formulas name and the workbook does not have.
type noSheet struct {
	Name    string   `json:"name"`
	Cells   []string `json:"cells"` // the first of them
	Count   int      `json:"count"`
	Nearest string   `json:"nearest,omitempty"` // the sheet there is of nearly that name
}

type formulaValue struct {
	Ref   string `json:"ref"`
	Value any    `json:"value,omitempty"`
	Note  string `json:"note,omitempty"`
}

type cellRef struct {
	sheet    string
	row, col int
	spills   bool     // a dynamic array: the value shown is its first element
	names    []string // the sheets its formula names
}

// writtenAt is a cell given a formula.
func writtenAt(sheet string, row, col int, f string) cellRef {
	return cellRef{sheet, row, col, spills(f), formula.SheetsNamed(f)}
}

// spills tells whether a formula returns an array, which spills: a
// function returning one (=SORT(A2:A9)), or arithmetic over a range
// (=A2:A9*2).
func spills(f string) bool {
	return engine.Spills(formula.TableShapes(formula.ToFile(f)))
}

const (
	maxEvaluate    = 2000
	maxListed      = 5
	maxErrorListed = 10
)

// evaluator gives what a cell holds after a change: Editor.Evaluate.
type evaluator interface {
	Evaluate(sheet string, row, col int) (v grid.Cell, note string, ok bool)
	SheetList() []string // hidden ones marked
}

// evaluateFormulas evaluates written formulas. qualify prefixes refs with
// their sheet, for commands that may touch several sheets.
func evaluateFormulas(ed evaluator, cells []cellRef, qualify bool) *formulaReport {
	if len(cells) == 0 {
		return nil
	}
	rep := &formulaReport{}
	refOf := func(c cellRef) string {
		if qualify {
			return grid.FormatRef(c.sheet, grid.Range{R1: c.row, C1: c.col, R2: c.row, C2: c.col})
		}
		return grid.CellName(c.row, c.col)
	}
	rep.NoSheet = noSheets(ed, cells, refOf)
	for i, c := range cells {
		if i == maxEvaluate {
			rep.Skipped = len(cells) - i
			break
		}
		ref := refOf(c)
		v, note, ok := ed.Evaluate(c.sheet, c.row, c.col)
		switch {
		case !ok:
			rep.Unevaluated = append(rep.Unevaluated, formulaValue{Ref: ref, Note: note})
		case v.Kind == grid.Error:
			rep.Errors = append(rep.Errors, formulaValue{Ref: ref, Value: v.Text, Note: note})
		case len(rep.Values) < maxListed:
			fv := formulaValue{Ref: ref, Value: plainValue(v)}
			if c.spills && spillsAt(ed, c) {
				fv.Note = "spills"
			}
			rep.Values = append(rep.Values, fv)
		default:
			rep.More++
		}
	}
	return rep
}

// An array-capable function can return just one value.
func spillsAt(ed evaluator, c cellRef) bool {
	if st, ok := ed.(*savedState); ok {
		if s := st.wb.Sheet(c.sheet); s != nil {
			r, ok := s.SpillFrom(c.row, c.col)
			return ok && (r.Rows() > 1 || r.Cols() > 1)
		}
	}
	a, ok := ed.(interface{ SpillsAt(string, int, int) bool })
	return ok && a.SpillsAt(c.sheet, c.row, c.col)
}

// noSheets are the sheets that formulas written name and the workbook does not have, as it
// is now.
func noSheets(ed evaluator, cells []cellRef, refOf func(cellRef) string) (out []noSheet) {
	var have []string
	at := map[string]int{}
	for _, c := range cells {
		for _, name := range c.names {
			k := strings.ToLower(name)
			i, known := at[k]
			if !known {
				if have == nil {
					for _, n := range ed.SheetList() {
						have = append(have, strings.TrimSuffix(n, " (hidden)"))
					}
				}
				i = -1
				if !slices.ContainsFunc(have, func(n string) bool { return strings.ToLower(n) == k }) {
					i = len(out)
					out = append(out, noSheet{Name: name, Nearest: grid.Nearest(name, have)})
				}
				at[k] = i
			}
			if i < 0 {
				continue
			}
			if out[i].Count++; out[i].Count <= maxListed {
				out[i].Cells = append(out[i].Cells, refOf(c))
			}
		}
	}
	return out
}

func (a *app) printFormulaReport(r *formulaReport) {
	if r == nil {
		return
	}
	for _, n := range r.NoSheet {
		line := fmt.Sprintf("no sheet %s: %s", grid.QuoteSheet(n.Name), strings.Join(n.Cells, ", "))
		if n.Count > len(n.Cells) {
			line += fmt.Sprintf(", … %d more", n.Count-len(n.Cells))
		}
		line += map[bool]string{true: " names", false: " name"}[n.Count == 1] + " a sheet the workbook does not have"
		if n.Nearest != "" {
			line += fmt.Sprintf(" (did you mean %s?)", grid.QuoteSheet(n.Nearest))
		}
		a.printf("%s\n", line)
	}
	if len(r.Values) > 0 {
		var parts []string
		for _, f := range r.Values {
			p := f.Ref + " = " + showValue(f.Value)
			if f.Note != "" {
				p += " (" + f.Note + ")"
			}
			parts = append(parts, p)
		}
		line := "formulas: " + strings.Join(parts, ", ")
		if r.More > 0 {
			line += fmt.Sprintf(", … %d more", r.More)
		}
		a.say(false, "%s\n", line)
	}
	if len(r.Errors) > 0 {
		var parts []string
		for _, f := range r.Errors[:min(len(r.Errors), maxErrorListed)] {
			p := f.Ref + " " + fmt.Sprint(f.Value)
			if f.Note != "" {
				p += " (" + f.Note + ")"
			}
			parts = append(parts, p)
		}
		line := fmt.Sprintf("%s: %s", plural(len(r.Errors), "formula error"), strings.Join(parts, ", "))
		if r.Skipped > 0 {
			line = fmt.Sprintf("%s among the first %s formulas: %s", plural(len(r.Errors), "error"), grid.FormatNumber(maxEvaluate), strings.Join(parts, ", "))
		}
		if len(r.Errors) > maxErrorListed {
			line += ", …"
		}
		a.printf("%s\n", line)
	}
	if len(r.Unevaluated) > 0 {
		// Group by reason: usually one function explains them all.
		byNote := map[string][]string{}
		for _, f := range r.Unevaluated {
			byNote[f.Note] = append(byNote[f.Note], f.Ref)
		}
		notes := make([]string, 0, len(byNote))
		for n := range byNote {
			notes = append(notes, n)
		}
		sort.Strings(notes)
		for _, n := range notes {
			refs := byNote[n]
			list := strings.Join(refs[:min(len(refs), maxListed)], ", ")
			if len(refs) > maxListed {
				list += fmt.Sprintf(", … %d more", len(refs)-maxListed)
			}
			a.printf("not evaluated: %s: %s\n", list, n)
		}
	}
	if a.batch {
		a.skippedFormulas += r.Skipped
	} else {
		a.printSkipped(r.Skipped)
	}
}

func (a *app) printSkipped(n int) {
	if n > 0 {
		a.printf("%s beyond the first %s per command omitted here. See the change report for errors and unknowns.\n", plural(n, "formula"), grid.FormatNumber(maxEvaluate))
	}
}

func (a *app) printWarnings(ws []string) {
	for _, w := range ws {
		a.printf("warning: %s\n", w)
	}
}
