package cli

import (
	"errors"
	"fmt"
	"slices"
	"sort"
	"strings"
	"text/tabwriter"
	"time"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/lint"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

// checkResult is what check reports.
type checkResult struct {
	Sheet string `json:"sheet,omitempty"`
	File  string `json:"file"`
	// Fixed: --fix saved a change (false on a dry run, or with nothing
	// to change).
	Fixed    bool           `json:"fixed"`
	Formulas *checkFormulas `json:"formulas,omitempty"`
	Compared *checkCompared `json:"compared,omitempty"`
	// Changes are what --fix changed (or, on a dry run, would change).
	Changes  []checkChange  `json:"changes,omitempty"`
	Errors   int            `json:"errors"`
	Warnings int            `json:"warnings"`
	Notes    int            `json:"notes"`
	Findings []checkFinding `json:"findings"`
}

// checkFormulas counts formulas by the state of their stored results.
type checkFormulas struct {
	Total      int `json:"total"`
	Vouched    int `json:"vouched"` // stored by Excel (or vouched for by a sheets stamp)
	Missing    int `json:"missing"`
	Stale      int `json:"stale"`
	Unprefixed int `json:"unprefixed"`
	// Of the missing and stale: computed by sheets (stored by --fix),
	// computed to what the file already holds, and unknown.
	Computable int `json:"computable"`
	Confirmed  int `json:"confirmed"`
	Unknown    int `json:"unknown"`
}

// checkCompared is the comparison of Excel's results with the sheets
// calculator's.
type checkCompared struct {
	Compared     int `json:"compared"`
	Agree        int `json:"agree"`
	Differ       int `json:"differ"`
	Uncomputable int `json:"uncomputable"`
	// ReadsUnstored: not compared, as they read a result Excel did not
	// store.
	ReadsUnstored int `json:"reads_unstored,omitempty"`
	OutOfTime     int `json:"out_of_time,omitempty"`
}

type checkChange struct {
	Change  string   `json:"change"`
	Sheet   string   `json:"sheet"`
	Cells   []string `json:"cells"`
	Count   int      `json:"count"`
	Message string   `json:"message"`
}

type checkFinding struct {
	Rule     string        `json:"rule"`
	Severity lint.Severity `json:"severity"`
	Sheet    string        `json:"sheet,omitempty"`
	Cells    []string      `json:"cells,omitempty"`
	Count    int           `json:"count,omitempty"`
	Message  string        `json:"message"`
}

// maxCellsJSON bounds the cells a JSON finding or change lists; count has
// them all.
const maxCellsJSON = 20

// checkTime bounds computing results, and comparing Excel's with the
// calculator's.
var checkTime = xlsx.CheckOptions{Budget: 2 * time.Minute, Compare: 10 * time.Second}

func (a *app) checkCmd() *cobra.Command {
	var (
		fix     bool
		failOn  string
		against string
		receipt string
		replace bool
	)
	cmd := &cobra.Command{
		Use:   "check <file> [sheet|cell]",
		Short: "Check formula results and problems; --fix stores every result sheets can compute",
		Long: `Check a workbook, whatever wrote it, before handing it over: formulas with
no stored result (openpyxl stores none, so pandas and previews read blanks)
or a stale one, results sheets cannot know and why, formula errors,
functions stored without the _xlfn. prefix Excel needs (#NAME? in Excel),
results Excel stored that the sheets calculator does not agree with, and
everything lint finds. It writes nothing.

--fix stores every result sheets can compute and adds missing prefixes, in
one change. A result Excel stored is never replaced, and
nothing else changes. Running it again changes nothing.

Exits 1 on errors, as lint does (--fail-on warning|note|never). On a CSV
file it runs lint.

Give a sheet for its findings and workbook-wide problems, or a cell to
explain its result alone (exit 0).

  sheets check book.xlsx Sales!D5

--against before.xlsx reports what changed since that version, whoever
wrote either file: inputs and formulas that changed; computed values that
moved, each with its cause upstream (an input or formula change, rows
added, removed or moved, a name changed); values that moved with nothing
upstream changed (unexplained); features lost (charts, validations,
conditional formats, shapes, pictures, names, tables, sparklines, notes,
links, filters, slicers, pivot tables, page breaks, protected ranges,
scenarios), or left reading #REF!; what else there is less of (merged
cells, frozen panes, protection, macros and the like are counted, not
compared); values
sheets cannot compare (unknown); then the check of the file. Rows moved, as by a sort,
are moved rows, not changes. What of the two cannot be told apart is said not to
be compared. It exits 1 on that, on values unexplained, features
lost, or the check's errors, and its second line says which. Text lists a few of each; --json all.

--receipt out.md writes a Markdown report with the first 25 entries in
each section and pictures of up to three changed ranges. Use fresh names or
--replace to update the report. Existing pictures are kept.

  sheets check book.xlsx --against before.xlsx
  sheets check book.xlsx --against before.xlsx --receipt receipt.md`,
		Args: cobra.RangeArgs(1, 2),
		RunE: func(cmd *cobra.Command, args []string) error {
			var sheet string
			if len(args) == 2 {
				if err := idle(cmd, "with a sheet or cell, which only reports", "fix", "against", "receipt"); err != nil {
					return err
				}
				wb, err := a.open(args[0])
				if err != nil {
					return err
				}
				sh, rg, explicit, err := target(wb, args[1])
				if err != nil {
					return err
				}
				if explicit {
					if err := idle(cmd, "with a cell, of which it only says why its result is not known", "fail-on"); err != nil {
						return err
					}
					return a.whyUnknown(wb, sh, rg, args[1])
				}
				sheet = sh.Name
			}
			threshold := lint.Severity(99)
			if failOn != "never" {
				s, ok := lint.ParseSeverity(failOn)
				if !ok {
					return fmt.Errorf("--fail-on %q: use error, warning, note or never", failOn)
				}
				threshold = s
			}
			if replace && receipt == "" {
				return fmt.Errorf("--replace requires --receipt")
			}
			if receipt != "" && against == "" {
				return fmt.Errorf("--receipt writes what --against reports: give --against before.xlsx too")
			}
			if receipt != "" && a.dryRun {
				return fmt.Errorf("--receipt writes files, and --dry-run writes none: leave out one of them (--against alone changes nothing)")
			}
			if against != "" && fix {
				return fmt.Errorf("--against reports and changes nothing: run sheets check --fix on its own")
			}
			res, cr, err := a.checkFile(args[0], fix)
			if err != nil {
				return err
			}
			if sheet != "" {
				// Formulas on the sheet can read any other. Judge the whole
				// workbook, then limit findings and exit status together.
				res.Sheet = sheet
				res.Formulas, res.Compared = nil, nil // workbook-wide counts
				res.Findings = slices.DeleteFunc(res.Findings, func(f checkFinding) bool { return f.Sheet != "" && f.Sheet != sheet })
				res.Changes = slices.DeleteFunc(res.Changes, func(c checkChange) bool { return c.Sheet != "" && c.Sheet != sheet })
			}
			fail := false
			for _, f := range res.Findings {
				switch f.Severity {
				case lint.Error:
					res.Errors++
				case lint.Warning:
					res.Warnings++
				default:
					res.Notes++
				}
				fail = fail || f.Severity >= threshold
			}
			if against != "" {
				earlier, err := a.beside(against)
				if err != nil {
					return err
				}
				r, err := a.against(args[0], earlier, res, cr)
				if err != nil {
					return err
				}
				r.Errors, r.Warnings, r.Notes = res.Errors, res.Warnings, res.Notes
				r.Fails = againstFails(r, threshold)
				if receipt != "" {
					if r.Receipt, err = a.writeReceipt(receipt, r, replace); err != nil {
						return err
					}
				}
				if a.json {
					if err := a.printJSON(r); err != nil {
						return err
					}
				} else {
					a.printAgainst(r)
					if r.Receipt != nil {
						a.printReceipt(r.Receipt)
					}
				}
				if len(r.Fails) > 0 {
					return errSilent
				}
				return nil
			}
			if res.Fixed {
				a.offerUndo = res.File
			}
			if a.json {
				if err := a.printJSON(res); err != nil {
					return err
				}
			} else {
				a.printCheck(res, fix)
			}
			if fail {
				return errSilent
			}
			return nil
		},
	}
	f := cmd.Flags()
	f.BoolVar(&fix, "fix", false, "store every result sheets can compute and add missing prefixes")
	f.StringVar(&against, "against", "", "report what changed since this earlier version of the file, and why")
	f.BoolVar(&replace, "replace", false, "replace the named .md receipt, using fresh picture names")
	f.StringVar(&receipt, "receipt", "", "with --against: write the report as Markdown for a person, with before and after pictures beside it")
	f.StringVar(&failOn, "fail-on", "error", "exit 1 on findings this severe: error, warning, note or never")
	return cmd
}

// cellReason is what check says of one cell.
type cellReason struct {
	Cell    string `json:"cell"`
	Formula string `json:"formula,omitempty"`
	Unknown bool   `json:"unknown"`
	Why     string `json:"why,omitempty"`
	From    string `json:"from,omitempty"` // the cell that comes from
}

// whyUnknown says why the result of one cell is not known.
func (a *app) whyUnknown(wb *grid.Workbook, s *grid.Sheet, rg grid.Range, ref string) error {
	if rg.R1 != rg.R2 || rg.C1 != rg.C2 {
		return fmt.Errorf("%s is more than one cell: give one, or none to check the whole workbook", ref)
	}
	name := func(sheet string, row, col int) string {
		return grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col})
	}
	res := cellReason{Cell: name(s.Name, rg.R1, rg.C1), Formula: dataTableText(s, rg.R1, rg.C1)}
	if c := s.At(rg.R1, rg.C1); c != nil && c.Formula != "" {
		res.Formula = "=" + formula.ShowAt(c.Formula)
	}
	why, from := xlsx.WhyUnknown(wb, s.Name, rg.R1, rg.C1, nil)
	if why != "" {
		res.Unknown, res.Why, res.From = true, why, name(from.Sheet, from.Row, from.Col)
	}
	switch {
	case a.json:
		return a.printJSON(res)
	case res.Formula == "":
		a.printf("%s holds no formula\n", res.Cell)
	case !res.Unknown:
		v := wb.Value(s, rg.R1, rg.C1)
		a.printf("%s %s has a result: %s\n", res.Cell, res.Formula, grid.Display(v, wb.FormatOf(v), wb.Date1904))
	case res.From == res.Cell:
		a.printf("%s %s has no result sheets can know: %s\n", res.Cell, res.Formula, res.Why)
	default:
		at, there := wb.Sheet(from.Sheet), ""
		if at != nil {
			if table := dataTableText(at, from.Row, from.Col); table != "" {
				there = " " + table
			} else {
				there = " =" + formula.ShowAt(at.Get(from.Row, from.Col).Formula)
			}
		}
		a.printf("%s %s has no result sheets can know, for it reads %s%s: %s\n", res.Cell, res.Formula, res.From, there, res.Why)
	}
	return nil
}

// checkFile checks a file, fixing it with fix; it gives the results too
// (nil for a CSV file).
func (a *app) checkFile(path string, fix bool) (*checkResult, *xlsx.CheckResult, error) {
	res := &checkResult{File: path}
	kind, err := book.FormatOf(path)
	if err != nil {
		return nil, nil, err
	}
	if kind == "csv" {
		// A CSV file holds values: there are no results to compute.
		wb, err := a.open(path)
		if err != nil {
			return nil, nil, err
		}
		res.Findings = lintFindings(lint.Check(wb, lint.Options{}))
		return res, nil, nil
	}
	data, err := xlsx.Peek(path)
	if err != nil {
		return nil, nil, err
	}
	cr, err := xlsx.CheckResults(path, data, checkTime)
	if err != nil {
		return nil, nil, err
	}
	if fix && cr.FixError != "" {
		return nil, nil, errors.New(cr.FixError)
	}
	fc := &checkFormulas{Total: cr.Formulas, Vouched: cr.Vouched, Missing: cr.Missing, Stale: cr.Stale, Unprefixed: cr.Unprefixed,
		Confirmed: cr.Confirmed, Unknown: len(cr.Unknown)}
	for _, c := range cr.Changes {
		if c.Kind == "stored" || c.Kind == "replaced" {
			fc.Computable++
		}
	}
	res.Formulas = fc
	if cr.Compared+cr.Uncomputable+cr.NotCompared+cr.ReadsUnstored > 0 {
		res.Compared = &checkCompared{Compared: cr.Compared, Agree: cr.Agreed, Differ: len(cr.Differ), Uncomputable: cr.Uncomputable, OutOfTime: cr.NotCompared, ReadsUnstored: cr.ReadsUnstored}
	}
	res.Changes = append(changeGroups(cr.Changes), restoredChanges(cr.Restored)...)
	wb := cr.Before
	own := []checkFinding{}
	refused := cr.Refused
	if fix {
		// What is left once fixed.
		if !a.dryRun {
			if err := xlsx.SaveFixed(path, cr); err != nil {
				return nil, nil, err
			}
			res.Fixed = cr.Data != nil
		}
		if cr.Data != nil {
			// What the fix stores tells the session what the file holds now:
			// a result an earlier step of a batch left out is back, one that
			// moved is moved, and an error stored where none was is new (as
			// with the editors, a result the file marked out of date or
			// lacked was not known, so it did not move).
			a.trackBytes(path, data, cr.Data, a.fixResults(cr.Changes)...)
		}
		wb = cr.After
		if cr.Data != nil {
			refused = cr.Left
		}
	} else {
		own = append(own, fixable(cr.Changes)...)
	}
	if cr.FixError != "" && xlsx.Damage(wb) == nil {
		own = append(own, checkFinding{Rule: "fix-failed", Severity: lint.Error,
			Message: "sheets cannot work out what --fix would store, so the results above are not checked: " + cr.FixError})
	}
	for _, sheet := range wb.Torn {
		own = append(own, checkFinding{Rule: "broken-rows", Severity: lint.Error, Sheet: sheet,
			Message: xlsx.BrokenRows(sheet)})
	}
	issues := cr.PackageProblems
	if cr.Repaired > 0 {
		res.Changes = append(res.Changes, checkChange{Change: "restored", Count: cr.Repaired, Message: "removed duplicate content types or unused links to missing images"})
	}
	if fix {
		issues = cr.PackageLeft
	}
	for _, problem := range issues {
		own = append(own, checkFinding{Rule: "broken-part", Severity: lint.Error, Message: problem})
	}
	for _, problem := range wb.PartDamage {
		own = append(own, checkFinding{Rule: "broken-part", Severity: lint.Error, Message: problem})
	}
	own = append(own, pivotFindings(wb)...)
	own = append(refusedFindings(refused), own...)
	own = append(own, untoldFindings(wb, own)...)
	if fix && cr.Data != nil {
		data = cr.Data
	}
	rules := ruleFormulas(xlsx.Unpack(data))
	own = append(own, overFindings(wb, own)...)
	own = append(own, overRules(wb, rules, own)...)
	own = append(own, unknownFindings(cr.Unknown, !fix)...)
	own = append(own, skippedFindings(cr)...)
	own = append(own, differFindings(cr.Differ, cr.Saved)...)
	res.Findings = append(own, lintFindings(lint.Check(wb, lint.Options{Rules: rules}))...)
	sort.SliceStable(res.Findings, func(i, j int) bool { return res.Findings[i].Severity > res.Findings[j].Severity })
	return res, cr, nil
}

// maxRefused bounds the refusals listed one by one; a last finding counts
// the rest.
const maxRefused = 20

// refusedFindings are what Excel refuses the file for, each with its cell.
func refusedFindings(rs []xlsx.Refusal) []checkFinding {
	var out []checkFinding
	for i, r := range rs {
		if i == maxRefused {
			out = append(out, checkFinding{Rule: "will-not-open", Severity: lint.Error, Count: len(rs) - i,
				Message: fmt.Sprintf("and %d more like these", len(rs)-i)})
			break
		}
		f := checkFinding{Rule: "will-not-open", Severity: lint.Error, Sheet: r.Sheet,
			Message: "Excel will not open this file: " + r.Why + ". What to do: " + r.Do}
		if r.Row > 0 {
			f.Cells, f.Count = []string{grid.CellName(r.Row, r.Col)}, 1
		} else if _, ref, ok := strings.Cut(r.Where, "!"); ok && r.Sheet != "" {
			f.Cells, f.Count = []string{ref}, 1
		} else {
			f.Message = "Excel will not open this file: " + r.String() + ". What to do: " + r.Do
		}
		out = append(out, f)
	}
	return out
}

// restoredChanges are the errors stored as Excel stores them, by sheet.
func restoredChanges(rs []xlsx.Refusal) []checkChange {
	var out []checkChange
	for _, r := range rs {
		if r.Packing() {
			out = append(out, checkChange{Change: "restored", Count: 1, Message: "packed the file's parts again, saying how (it would not open the file)"})
			continue
		}
		if r.Row == 0 { // the calculation chain, the other that is of no cell
			out = append(out, checkChange{Change: "restored", Count: 1, Message: "left out the file's list of formula cells, which named one without a formula; Excel makes it again (it would not open the file)"})
			continue
		}
		if n := len(out); n == 0 || out[n-1].Cells == nil || out[n-1].Sheet != r.Sheet {
			out = append(out, checkChange{Change: "restored", Sheet: r.Sheet})
		}
		c := &out[len(out)-1]
		c.Count++
		if len(c.Cells) < maxCellsJSON {
			c.Cells = append(c.Cells, grid.CellName(r.Row, r.Col))
		}
		c.Message = fmt.Sprintf("stored %s as Excel does (it would not open the file)", countOf(c.Count, "error"))
	}
	return out
}

// fixResults are the results check --fix stored, dropped or replaced, as
// the session follows them: only the cells it already follows (an earlier
// step of a batch worked on them) and the errors it stored, which is all
// the report can use of them.
func (a *app) fixResults(cs []xlsx.Change) []xlsx.ResultChange {
	var out []xlsx.ResultChange
	for _, c := range cs {
		if c.Kind != "stored" && c.Kind != "replaced" && c.Kind != "dropped" {
			continue
		}
		rc := xlsx.ResultChange{Sheet: c.Sheet, Row: c.Row, Col: c.Col, After: c.After, Now: c.Kind != "dropped", Reached: true}
		follows := a.session.follows(c.Sheet, c.Row, c.Col)
		if rc.Now && c.After.Kind != grid.Error && !follows {
			continue
		}
		if !rc.Now {
			if !follows {
				continue
			}
			rc.After, rc.Why = grid.Cell{}, c.Why
		}
		out = append(out, rc)
	}
	return out
}

func lintFindings(fs []lint.Finding) []checkFinding {
	out := []checkFinding{}
	for _, f := range fs {
		out = append(out, checkFinding{Rule: f.Rule, Severity: f.Severity, Sheet: f.Sheet, Cells: capCells(f.Cells), Count: len(f.Cells), Message: f.Message})
	}
	return out
}

func capCells(cells []string) []string {
	if len(cells) > maxCellsJSON {
		return cells[:maxCellsJSON]
	}
	return cells
}

// cellGroup gathers cells under a key, in the order first seen.
type cellGroup struct {
	key, sheet string
	cells      []string
	first      xlsx.Change
	fns        []string
}

type groups struct {
	list []*cellGroup
	at   map[string]*cellGroup
}

func (g *groups) add(key, sheet string, row, col int) *cellGroup {
	k := sheet + "\x00" + key
	if g.at == nil {
		g.at = map[string]*cellGroup{}
	}
	x := g.at[k]
	if x == nil {
		x = &cellGroup{key: key, sheet: sheet}
		g.at[k] = x
		g.list = append(g.list, x)
	}
	x.cells = append(x.cells, grid.CellName(row, col))
	return x
}

// changeGroups groups what fixing changes by kind and sheet (and why, for
// results dropped).
func changeGroups(cs []xlsx.Change) []checkChange {
	var g groups
	for _, c := range cs {
		key := c.Kind
		if c.Kind == "dropped" {
			root, _ := rootReason(c.Why)
			key += "\x00" + root
		}
		x := g.add(key, c.Sheet, c.Row, c.Col)
		if len(x.cells) == 1 {
			x.first = c
		}
		for _, fn := range c.Functions {
			if !contains(x.fns, fn) {
				x.fns = append(x.fns, fn)
			}
		}
	}
	order := map[string]int{"prefixed": 0, "stored": 1, "replaced": 2, "filled": 3, "cleared": 4, "dropped": 5}
	sort.SliceStable(g.list, func(i, j int) bool { return order[g.list[i].first.Kind] < order[g.list[j].first.Kind] })
	var out []checkChange
	for _, x := range g.list {
		n, c := len(x.cells), x.first
		var msg string
		switch c.Kind {
		case "prefixed":
			msg = fmt.Sprintf("added the _xlfn. prefix Excel needs to %s: %s", countOf(n, "formula"), strings.Join(x.fns, ", "))
		case "stored":
			msg = fmt.Sprintf("stored %s where there %s none (%s = %s)", countOf(n, "computed result"), map[bool]string{true: "was", false: "were"}[n == 1], cellName(c), showCell(c.After))
		case "replaced":
			msg = fmt.Sprintf("replaced %s %s with the computed %s (%s: %s → %s)", countOf(n, "result"), map[bool]string{true: "an earlier sheets stored", false: "marked out of date"}[c.Own], map[bool]string{true: "one", false: "ones"}[n == 1], cellName(c), showBeside(c.Before, c.After), showBeside(c.After, c.Before))
		case "dropped":
			root, _ := rootReason(c.Why)
			msg = fmt.Sprintf("removed %s marked out of date that sheets cannot compute (%s)", countOf(n, "result"), root) + whenExcel(root, n)
		case "filled":
			msg = fmt.Sprintf("filled %s of an array formula's result", countOf(n, "cell"))
		case "cleared":
			msg = fmt.Sprintf("cleared %s of an array formula's old result", countOf(n, "cell"))
		}
		out = append(out, checkChange{Change: c.Kind, Sheet: x.sheet, Cells: capCells(x.cells), Count: n, Message: msg})
	}
	return out
}

func cellName(c xlsx.Change) string { return grid.CellName(c.Row, c.Col) }

// Show all the digits only when rounding would hide the difference.
func showBeside(c, other grid.Cell) string {
	v := showCell(c)
	if v == showCell(other) {
		switch c.Kind {
		case grid.Number:
			return grid.WholeNumber(c.Num)
		case grid.Text:
			a, b := []rune(c.Text), []rune(other.Text)
			i := 0
			for i < min(len(a), len(b)) && a[i] == b[i] {
				i++
			}
			if i >= 40 {
				return fmt.Sprintf("from character %d: %q", i+1, grid.Truncate(string(a[i:]), 40))
			}
		}
	}
	return v
}

// fixable are the findings a report makes of what --fix would change.
func fixable(cs []xlsx.Change) []checkFinding {
	var g groups
	for _, c := range cs {
		if c.Kind != "stored" && c.Kind != "replaced" {
			continue // prefixes: lint's; results dropped: unknown
		}
		x := g.add(c.Kind, c.Sheet, c.Row, c.Col)
		if len(x.cells) == 1 {
			x.first = c
		}
	}
	var out []checkFinding
	for _, x := range g.list {
		n, c := len(x.cells), x.first
		var f checkFinding
		if c.Kind == "stored" {
			f = checkFinding{Rule: "missing-result", Severity: lint.Error,
				Message: fmt.Sprintf("%s no stored result, so pandas, openpyxl and previews read %s; sheets computes %s (%s = %s): sheets check --fix stores %s",
					countOf(n, "formula")+map[bool]string{true: " has", false: " have"}[n == 1], map[bool]string{true: "a blank", false: "blanks"}[n == 1],
					map[bool]string{true: "it", false: "them"}[n == 1], cellName(c), showCell(c.After), map[bool]string{true: "it", false: "them"}[n == 1])}
		} else {
			whose := "the file marks as out of date"
			if c.Own {
				whose = "an earlier sheets stored"
			}
			f = checkFinding{Rule: "stale-result", Severity: lint.Error,
				Message: fmt.Sprintf("%s a result "+whose+" that differs from what sheets computes (%s holds %s, sheets gets %s): sheets check --fix replaces %s",
					countOf(n, "formula")+map[bool]string{true: " holds", false: " hold"}[n == 1], cellName(c), showBeside(c.Before, c.After), showBeside(c.After, c.Before),
					map[bool]string{true: "it", false: "them"}[n == 1])}
		}
		f.Sheet, f.Cells, f.Count = x.sheet, capCells(x.cells), n
		out = append(out, f)
	}
	return out
}

// unknownFindings group the formulas whose results sheets cannot know by
// why; report marks stale results, which --fix removes.
func unknownFindings(us []xlsx.Unknown, report bool) []checkFinding {
	var g groups
	through := map[*cellGroup]int{}
	for _, u := range us {
		root, via := rootReason(u.Why)
		key := root
		if u.Kept {
			key = "kept\x00" + root
		} else if report && u.Stale {
			key = "stale\x00" + root
		}
		x := g.add(key, u.Sheet, u.Row, u.Col)
		if via {
			through[x]++
		}
	}
	var out []checkFinding
	for _, x := range g.list {
		n := len(x.cells)
		root := x.key
		stale := strings.HasPrefix(root, "stale\x00")
		kept := strings.HasPrefix(root, "kept\x00")
		root = strings.TrimPrefix(strings.TrimPrefix(root, "stale\x00"), "kept\x00")
		msg := fmt.Sprintf("%s no result sheets can know: %s", countOf(n, "formula")+map[bool]string{true: " has", false: " have"}[n == 1], root)
		if k := through[x]; k > 0 && k < n {
			msg += fmt.Sprintf(" (for %d of them, in a formula they read)", k)
		} else if k > 0 {
			msg += " (in a formula " + map[bool]string{true: "it reads", false: "they read"}[n == 1] + ")"
		}
		if stale {
			msg += fmt.Sprintf("; %s a result marked as out of date, which sheets check --fix removes", map[bool]string{true: "it holds", false: "they hold"}[n == 1])
		}
		if kept {
			msg += fmt.Sprintf("; the %s stored may be out of date, and stay%s in the file", map[bool]string{true: "result", false: "results"}[n == 1], map[bool]string{true: "s", false: ""}[n == 1])
		}
		msg += whenExcel(root, n)
		out = append(out, checkFinding{Rule: "unknown-result", Severity: lint.Warning, Sheet: x.sheet, Cells: capCells(x.cells), Count: n, Message: msg})
	}
	return out
}

// skippedFindings say which prefixes --fix leaves out, and why.
func skippedFindings(cr *xlsx.CheckResult) []checkFinding {
	var out []checkFinding
	if cr.Withheld != "" {
		out = append(out, checkFinding{Rule: "prefix-not-added", Severity: lint.Warning,
			Message: "sheets check --fix adds no _xlfn. prefix to this workbook's formulas: " + cr.Withheld + "; enter them again with sheets set"})
	}
	var g groups
	for _, s := range cr.Skipped {
		x := g.add(s.Why, s.Sheet, s.Row, s.Col)
		_ = x
	}
	for _, x := range g.list {
		n := len(x.cells)
		out = append(out, checkFinding{Rule: "prefix-not-added", Severity: lint.Warning, Sheet: x.sheet, Cells: capCells(x.cells), Count: n,
			Message: fmt.Sprintf("sheets check --fix adds no _xlfn. prefix to %s: %s", countOf(n, "formula"), x.key)})
	}
	return out
}

// differFindings are results Excel stored that the calculator does not
// agree with: notes, as Excel's result is kept. In a file sheets saved since, one may
// be of an earlier sheets.
func differFindings(ds []xlsx.Difference, saved bool) []checkFinding {
	whose, than, kept := "Excel", "Excel stored", "Excel's"
	if saved {
		whose, than, kept = "stored", "the file holds, from Excel or an earlier sheets,", "the stored"
	}
	bySheet := map[string][]xlsx.Difference{}
	var order []string
	for _, d := range ds {
		if bySheet[d.Sheet] == nil {
			order = append(order, d.Sheet)
		}
		bySheet[d.Sheet] = append(bySheet[d.Sheet], d)
	}
	var out []checkFinding
	for _, sheet := range order {
		list := bySheet[sheet]
		var cells, ex []string
		for i, d := range list {
			cells = append(cells, grid.CellName(d.Row, d.Col))
			if i < 2 {
				ex = append(ex, fmt.Sprintf("%s =%s: "+whose+" %s, sheets %s", grid.CellName(d.Row, d.Col), formula.ShowAt(d.Formula), showBeside(d.Excel, d.Calc), showBeside(d.Calc, d.Excel)))
			}
		}
		n := len(list)
		out = append(out, checkFinding{Rule: "calc-differs", Severity: lint.Note, Sheet: sheet, Cells: capCells(cells), Count: n,
			Message: fmt.Sprintf("the sheets calculator gets another result than "+than+" for %s (%s); "+kept+" %s kept", countOf(n, "formula"), strings.Join(ex, "; "),
				map[bool]string{true: "result is", false: "results are"}[n == 1])})
	}
	return out
}

// rootReason is why a result is unknown at its source: "it reads X,
// whose result is unknown here (why)" gives why, and via.
func rootReason(why string) (root string, via bool) {
	root, from := xlsx.RootReason(why)
	return root, from != ""
}

// whenExcel says when Excel gives formulas unknown for a reason their
// results: on open, but not for #NAME?, a circular reference, or a link
// to another workbook.
func whenExcel(root string, n int) string {
	switch {
	case strings.Contains(root, "what-if data table") || strings.Contains(root, "iterative calculation") || strings.Contains(root, "precision as displayed"):
		return "; recalculate in Excel"
	case strings.Contains(root, "#NAME?") || strings.HasPrefix(root, "circular"):
		return ""
	case strings.Contains(root, "another workbook"):
		return "; Excel updates " + map[bool]string{true: "it", false: "them"}[n == 1] + " when that workbook is at hand"
	}
	return "; Excel computes " + map[bool]string{true: "it", false: "them"}[n == 1] + " on open"
}

func showCell(c grid.Cell) string {
	switch c.Kind {
	case grid.Text:
		s := c.Text
		if len([]rune(s)) > 40 {
			s = string([]rune(s)[:40]) + "…"
		}
		return fmt.Sprintf("%q", s)
	case grid.Error:
		return c.Text
	case grid.Bool:
		return strings.ToUpper(fmt.Sprint(c.Bool))
	case grid.Number:
		return grid.FormatNumber(c.Num)
	}
	return "nothing"
}

func countOf(n int, word string) string {
	if n == 1 {
		return "1 " + word
	}
	return grid.FormatNumber(float64(n)) + " " + word + "s"
}

func (a *app) printCheck(res *checkResult, fix bool) {
	if fix {
		a.printDryRun()
	}
	f := res.Formulas
	switch {
	case res.Sheet != "":
		a.printf("%s: findings for %s and workbook-wide problems\n", res.File, grid.QuoteSheet(res.Sheet))
	case f == nil:
		a.printf("%s: a CSV file holds values, so only lint applies\n", res.File)
	case f.Total == 0:
		a.printf("%s: no formulas\n", res.File)
	default:
		line := fmt.Sprintf("%s: %s; results: %d stored and vouched for, %d missing, %d stale", res.File, countOf(f.Total, "formula"), f.Vouched, f.Missing, f.Stale)
		if f.Missing+f.Stale > 0 {
			line += fmt.Sprintf(" (sheets computes %d", f.Computable+f.Confirmed)
			if f.Unknown > 0 {
				line += fmt.Sprintf(", %d unknown", f.Unknown)
			}
			line += ")"
		}
		a.printf("%s\n", line)
	}
	if c := res.Compared; c != nil {
		line := fmt.Sprintf("stored results against the sheets calculator: %d agree, %d differ", c.Agree, c.Differ)
		if c.Uncomputable > 0 {
			line += fmt.Sprintf(", %d it cannot compute", c.Uncomputable)
		}
		if c.ReadsUnstored > 0 {
			line += fmt.Sprintf(", %d not compared as they read results that are missing or out of date", c.ReadsUnstored)
		}
		if c.OutOfTime > 0 {
			line += fmt.Sprintf(", %d left out of time", c.OutOfTime)
		}
		a.printf("%s\n", line)
	}
	if fix {
		switch {
		case len(res.Changes) == 0:
			a.printf("nothing to fix\n")
		case res.Fixed:
			a.printf("fixed (one change):\n")
		default:
			a.printf("--fix would change:\n")
		}
		tw := tabwriter.NewWriter(a.stdout, 0, 0, 2, ' ', 0)
		for _, c := range res.Changes {
			fmt.Fprintf(tw, "%s\t%s\t%s\n", c.Change, changeCells(c), c.Message)
		}
		tw.Flush()
	}
	if len(res.Findings) == 0 {
		a.printf("no problems found\n")
	} else {
		a.printf("%s, %s, %s\n", plural(res.Errors, "error"), plural(res.Warnings, "warning"), plural(res.Notes, "note"))
		tw := tabwriter.NewWriter(a.stdout, 0, 0, 2, ' ', 0)
		for _, f := range res.Findings {
			fmt.Fprintf(tw, "%s\t%s\t%s\n", f.Severity, findingCells(f), f.Message)
		}
		tw.Flush()
	}
	switch {
	case fix && a.undoCommand() != "":
		a.hint("sheets diff %s", fileArgument(res.File))
	case !fix && f != nil && (len(res.Changes) > 0):
		a.hint("sheets check --fix %s", fileArgument(res.File))
	}
}

// untoldFindings are the cells that hold what sheets cannot read, and Excel hardly (a
// date that is none), but for those said already.
func untoldFindings(wb *grid.Workbook, said []checkFinding) (out []checkFinding) {
	for _, s := range wb.Sheets {
		for _, rg := range s.WhatIf {
			out = append(out, checkFinding{Rule: "what-if-data-table", Severity: lint.Warning, Sheet: s.Name, Cells: []string{rg.String()}, Count: 1, Message: "this what-if data table shows stored results only. Recalculate in Excel to update it"})
		}
		f := checkFinding{Rule: "no-value", Severity: lint.Warning, Sheet: s.Name,
			Message: "the file holds something here that is no value, so it reads as ? and what refers to it cannot be told: write a value"}
		s.Each(s.Used(), func(row, col int, c *grid.Cell) {
			if !c.Pending || c.Formula != "" {
				return
			}
			if _, ok := s.WhatIfAt(row, col); ok {
				return
			}
			if _, ok := s.ArrayAt(row, col); ok {
				return
			}
			at := grid.CellName(row, col)
			if slices.ContainsFunc(said, func(o checkFinding) bool { return o.Sheet == s.Name && slices.Contains(o.Cells, at) }) {
				return
			}
			if f.Count++; len(f.Cells) < maxCellsListed {
				f.Cells = append(f.Cells, at)
			}
		})
		if f.Count > 0 {
			out = append(out, f)
		}
	}
	return out
}

// overFindings are the formulas that go over one of Excel's limits on entering them, but
// for those it does not open. Excel computes them, and takes no change of them.
func overFindings(wb *grid.Workbook, said []checkFinding) (out []checkFinding) {
	for _, s := range wb.Sheets {
		f := checkFinding{Rule: "over-limit", Severity: lint.Warning, Sheet: s.Name}
		s.Each(s.Used(), func(row, col int, c *grid.Cell) {
			if c.Formula == "" {
				return
			}
			err := formula.Enterable(c.Formula)
			if err == nil {
				return
			}
			at := grid.CellName(row, col)
			if slices.ContainsFunc(said, func(o checkFinding) bool {
				return o.Rule == "will-not-open" && o.Sheet == s.Name && slices.Contains(o.Cells, at)
			}) {
				return
			}
			if f.Count++; f.Count == 1 {
				f.Message = "Excel opens this formula and lets nobody enter or change it: " + err.Error()
			}
			if len(f.Cells) < maxCellsListed {
				f.Cells = append(f.Cells, at)
			}
		})
		if f.Count > 0 {
			out = append(out, f)
		}
	}
	return out
}

// overRules says so of the formulas that names, conditional formats and validations have.
func overRules(wb *grid.Workbook, rules []grid.RuleFormula, said []checkFinding) (out []checkFinding) {
	add := func(sheet, what, f string, cells []string) {
		err := formula.Enterable(formula.Unmarked(f))
		if err == nil || formula.Loadable(formula.ToFile(f)) != nil && slices.ContainsFunc(said, func(o checkFinding) bool {
			return o.Rule == "will-not-open" && o.Sheet == sheet && strings.Join(o.Cells, " ") == strings.Join(cells, " ")
		}) {
			return
		}
		k := checkFinding{Rule: "over-limit", Severity: lint.Warning, Sheet: sheet, Cells: cells, Count: len(cells),
			Message: "Excel lets nobody enter or change the formula of " + what + ": " + err.Error()}
		if !slices.ContainsFunc(out, func(o checkFinding) bool {
			return o.Sheet == k.Sheet && o.Message == k.Message && slices.Equal(o.Cells, k.Cells)
		}) {
			out = append(out, k)
		}
	}
	for _, n := range wb.Names {
		add("", "name "+n.Name, n.Ref, nil)
	}
	for _, r := range rules {
		add(r.Sheet, "a "+r.Kind, r.Formula, strings.Fields(r.Where))
	}
	return out
}

func changeCells(c checkChange) string {
	return cellCount(c.Sheet, c.Cells, c.Count)
}

func findingCells(f checkFinding) string {
	return cellCount(f.Sheet, f.Cells, f.Count)
}

// cellCount renders Sheet!A1, B2 (+5 more), from the cells listed and
// their count.
func cellCount(sheet string, cells []string, count int) string {
	if len(cells) == 0 {
		return "(workbook)"
	}
	shown := cells[:min(len(cells), maxCellsListed)]
	s := grid.QuoteSheet(sheet) + "!" + strings.Join(shown, ", ")
	if count > len(shown) {
		s += fmt.Sprintf(" (+%s more)", grid.FormatNumber(float64(count-len(shown))))
	}
	return s
}
