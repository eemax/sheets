package cli

import (
	"errors"
	"fmt"
	"strings"

	"github.com/dop251/goja"
	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/undo"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

type nameItem struct {
	Name     string `json:"name"`
	RefersTo string `json:"refers_to,omitempty"`
	Sheet    string `json:"sheet,omitempty"` // whose own it is
}

type nameResult struct {
	File string `json:"file"`
	Done string `json:"done"`
	nameItem
	Was      string   `json:"was,omitempty"`      // what it referred to before
	Renamed  string   `json:"renamed,omitempty"`  // the name before
	Formulas int      `json:"formulas,omitempty"` // cell formulas using it
	Uses     []string `json:"uses,omitempty"`     // the first places using it
	Notes    []string `json:"notes,omitempty"`
	Warnings []string `json:"warnings,omitempty"`
	DryRun   bool     `json:"dry_run,omitempty"`
}

func (a *app) nameCmd() *cobra.Command {
	var list, rename, del, force bool
	var sheet string
	cmd := &cobra.Command{
		Use:   "name <file> <cells> <name>",
		Short: "Name a cell or range, or rename, list and delete names",
		Long: `Name a cell or range, for formulas to use (=Units*Tax_Rate). A name that
exists moves to the new cells. --rename changes a name and every use of it:
formulas on all sheets, conditional formats, validations, charts, tables and
other names. --delete refuses while something uses the name, unless --force
(formulas using it then show #NAME?, as in Excel).

  sheets name book.xlsx Rates!B2 Tax_Rate
  sheets name book.xlsx 'Sales[Price]' Prices
  sheets name book.xlsx --rename Tax_Rate VAT
  sheets name book.xlsx --delete VAT
  sheets name book.xlsx --list

A name belongs to the workbook. With --sheet it is that sheet's own, which
formulas on other sheets write as Rates!Tax_Rate; the same name may exist for
the workbook and for sheets, and on its sheet the sheet's own is used.

Names hold letters, digits, _ . \ and ?, begin with a letter, _ or \, and
look like no cell (ABC123, R1C1). Upper and lower case are the same.`,
		Args: func(cmd *cobra.Command, args []string) error {
			n := 0
			for _, on := range []bool{list, rename, del} {
				if on {
					n++
				}
			}
			switch {
			case n > 1:
				return errors.New("give one of --rename, --delete and --list")
			case force && !del:
				return errors.New("--force goes with --delete")
			case list && len(args) != 1:
				return errors.New("expected <file> --list (names of one sheet's own: --sheet)")
			case rename && len(args) != 3:
				return errors.New("expected <file> --rename <old> <new>, like: sheets name book.xlsx --rename Tax_Rate VAT")
			case del && len(args) != 2:
				return errors.New("expected <file> --delete <name>, like: sheets name book.xlsx --delete Tax_Rate")
			case n == 0 && len(args) != 3:
				return errors.New("expected <file> <cells> <name>, like: sheets name book.xlsx Rates!B2 Tax_Rate; or --rename, --delete, --list")
			}
			return nil
		},
		RunE: func(cmd *cobra.Command, args []string) error {
			if list {
				return a.listNames(args[0], sheet)
			}
			ed, err := book.Edit(args[0], false)
			if err != nil {
				return err
			}
			defer ed.Close()
			var res nameResult
			switch {
			case rename:
				res, err = renameName(ed, args[1], sheet, args[2])
			case del:
				res, err = a.deleteName(ed, args[0], args[1], sheet, force)
			default:
				res, err = setName(ed, args[1], args[2], sheet)
			}
			if err != nil {
				return err
			}
			if err := ed.Save(a.dryRun); err != nil {
				return err
			}
			a.track(args[0], ed)
			res.File, res.DryRun, res.Warnings = args[0], a.dryRun, ed.Warnings()
			if a.json {
				return a.printJSON(res)
			}
			a.printDryRun()
			a.printf("%s\n", res.Done)
			for _, n := range res.Notes {
				a.printf("note: %s\n", n)
			}
			a.printWarnings(res.Warnings)
			return nil
		},
	}
	f := cmd.Flags()
	f.BoolVar(&list, "list", false, "list names")
	f.BoolVar(&rename, "rename", false, "rename a name and every use of it")
	f.BoolVar(&del, "delete", false, "delete a name")
	f.BoolVar(&force, "force", false, "delete a name still in use")
	f.StringVar(&sheet, "sheet", "", "the name is this sheet's own")
	return cmd
}

// nameTarget is what a name is to refer to: cells given as other commands
// take them, on the name's own sheet when they name none.
// Cells of an Excel table named by it (Sales[Net]) stay so, as in Excel: the
// name then goes on meaning the column as the table grows.
func nameTarget(wb *grid.Workbook, ref, own string) (string, error) {
	if to, ok := analyze.TableRef(wb, ref); ok {
		return to, nil
	}
	if s := wb.Sheet(own); own != "" && s != nil {
		if r, err := grid.ParseRange(ref); err == nil {
			return formula.Reference(s.Name, r), nil
		}
	}
	sheet, r, err := analyze.Resolve(wb, ref)
	if err != nil {
		return "", err
	}
	if r == nil {
		return "", fmt.Errorf("%q is a whole sheet: give the cells to name, like %s", ref, grid.QuoteSheet(sheet)+"!B2")
	}
	return formula.Reference(sheet, *r), nil
}

func setName(ed book.Editor, ref, name, sheet string) (nameResult, error) {
	if strings.ContainsAny(name, "!:[") {
		if _, err := nameTarget(ed.Workbook(), name, sheet); err == nil {
			return nameResult{}, fmt.Errorf("the cells come first, then the name: sheets name <file> %s %s", shellQuote(name), shellQuote(ref))
		}
	}
	to, err := nameTarget(ed.Workbook(), ref, sheet)
	if err != nil {
		return nameResult{}, err
	}
	ch, err := ed.SetName(name, sheet, to, "")
	if err != nil {
		return nameResult{}, err
	}
	res := nameResult{nameItem: nameItem{ch.Name, shownText(ch.Ref), ch.Sheet}, Was: shownText(ch.Was), Notes: ch.Notes}
	res.Done = nameLine(res.nameItem)
	switch {
	case res.Was == res.RefersTo:
		res.Done += " (as it was)"
	case res.Was != "":
		res.Done += " (was " + res.Was + ")"
	}
	return res, nil
}

func nameLine(n nameItem) string {
	s := n.Name + " = " + n.RefersTo
	if n.Sheet != "" {
		s += " (sheet " + n.Sheet + " only)"
	}
	return s
}

func renameName(ed book.Editor, name, sheet, to string) (nameResult, error) {
	ch, err := ed.RenameName(name, sheet, to)
	if err != nil {
		return nameResult{}, err
	}
	res := nameResult{nameItem: nameItem{ch.Name, shownText(ch.Ref), ch.Sheet}, Renamed: ch.From, Notes: ch.Notes}
	res.Formulas, res.Uses = countUses(ch.Uses)
	res.Done = fmt.Sprintf("renamed %s to %s (%s updated)", ch.From, ch.Name, usesText(ch.Uses))
	return res, nil
}

func (a *app) deleteName(ed book.Editor, file, name, sheet string, force bool) (nameResult, error) {
	uses, err := ed.NameUses(name, sheet)
	if err != nil {
		return nameResult{}, err
	}
	n, places := countUses(uses)
	if len(uses) > 0 && !force {
		where := strings.Join(places, ", ")
		if len(uses) > len(places) {
			where += fmt.Sprintf(", … %d more", len(uses)-len(places))
		}
		return nameResult{}, fmt.Errorf("%s is still used in %s: %s; fix those first or pass --force (formulas then show #NAME?)", name, plural(len(uses), "place"), where)
	}
	ch, err := ed.DeleteName(name, sheet)
	if err != nil {
		return nameResult{}, err
	}
	res := nameResult{nameItem: nameItem{Name: ch.Name, Sheet: ch.Sheet}, Was: shownText(ch.Was), Formulas: n, Uses: places, Notes: ch.Notes}
	res.Done = fmt.Sprintf("deleted the name %s (%s)", ch.Name, res.Was)
	if len(uses) > 0 {
		res.Done += ", still used in " + plural(len(uses), "place") + ": " + strings.Join(places, ", ")
		if len(uses) > len(places) {
			res.Done += fmt.Sprintf(", … %d more", len(uses)-len(places))
		}
	}
	if !a.dryRun && !undo.Disabled() {
		res.Done += "; undo with: sheets undo " + shellQuote(file)
	}
	return res, nil
}

// countUses is the number of cell formulas among a name's uses, and the
// first places.
func countUses(uses []book.NameUse) (int, []string) {
	n := 0
	var places []string
	for _, u := range uses {
		if u.Kind == "formula" {
			n++
		}
		if len(places) < 10 {
			places = append(places, u.String())
		}
	}
	return n, places
}

// usesText counts uses by kind: 3 formulas, 1 name and 2 validations.
func usesText(uses []book.NameUse) string {
	kinds := []string{"formula"}
	n := map[string]int{}
	for _, u := range uses {
		if n[u.Kind] == 0 && u.Kind != "formula" {
			kinds = append(kinds, u.Kind)
		}
		n[u.Kind]++
	}
	var parts []string
	for _, k := range kinds {
		if n[k] > 0 || len(kinds) == 1 {
			parts = append(parts, plural(n[k], k))
		}
	}
	if len(parts) > 1 {
		last := len(parts) - 1
		return strings.Join(parts[:last], ", ") + " and " + parts[last]
	}
	return parts[0]
}

func (a *app) listNames(file, sheet string) error {
	if err := xlsxOnly(file, "it holds values only, not names"); err != nil {
		return err
	}
	wb, err := open(file)
	if err != nil {
		return err
	}
	if sheet != "" {
		s := wb.Sheet(sheet)
		if s == nil {
			return fmt.Errorf("sheet %q not found (sheets: %s)", sheet, strings.Join(wb.SheetNames(), ", "))
		}
		sheet = s.Name
	}
	items := []nameItem{}
	for _, n := range wb.Names {
		if sheet == "" || strings.EqualFold(n.Scope, sheet) {
			items = append(items, nameItem{n.Name, shownText(strings.TrimPrefix(n.Ref, "=")), n.Scope})
		}
	}
	if a.json {
		return a.printJSON(items)
	}
	if len(items) == 0 {
		a.printf("no names\n")
	}
	for _, n := range items {
		a.printf("%s\n", nameLine(n))
	}
	return nil
}

// followNames brings the old version's features up to the names renamed
// since: a name gone, where the new version has one the old had not, in the
// same scope and for the same cells (as the rows and columns added and
// removed move them), was renamed, not lost, and the rules and charts using
// it follow it.
func followNames(before, after []xlsx.Feature, renamedSheets map[string]string, sheetNow func(xlsx.Feature) (string, bool), shift shiftFunc) []xlsx.Feature {
	key := func(sheet, name string) string { return strings.ToLower(sheet) + "\x00" + strings.ToLower(name) }
	had, has := map[string]bool{}, map[string]bool{}
	for _, f := range before {
		if home, ok := sheetNow(f); ok && f.Kind == xlsx.FeatureName {
			had[key(home, f.Where)] = true
		}
	}
	for _, g := range after {
		if g.Kind == xlsx.FeatureName {
			has[key(g.Sheet, g.Where)] = true
		}
	}
	taken := map[int]bool{}
	out := before
	for i, f := range before {
		home, ok := sheetNow(f)
		if f.Kind != xlsx.FeatureName || !ok || has[key(home, f.Where)] {
			continue
		}
		// What it may refer to now: as it was, or as the lines and sheets
		// since moved it.
		then := map[string]bool{}
		for _, t := range []string{out[i].What, shift(home, out[i].What)} {
			if t != "" && !strings.Contains(t, "#REF!") {
				then[refKey(t)] = true
				for was, now := range renamedSheets {
					if now != "" {
						t = formula.RenameSheet(t, was, now)
					}
				}
				then[refKey(t)] = true
			}
		}
		for j, g := range after {
			if taken[j] || g.Kind != xlsx.FeatureName || !strings.EqualFold(g.Sheet, home) || had[key(g.Sheet, g.Where)] || !then[refKey(g.What)] {
				continue
			}
			taken[j] = true
			out = renameFeatures(out, xlsx.NameOp{Sheet: f.Sheet, From: f.Where, To: g.Where})
			break
		}
	}
	return out
}

// renameFeatures is a version's features with one of its names renamed, and
// the rules, charts and names using it following.
func renameFeatures(fs []xlsx.Feature, op xlsx.NameOp) []xlsx.Feature {
	own := map[string]bool{} // sheets with a name of their own called that
	for _, f := range fs {
		if f.Kind == xlsx.FeatureName && f.Sheet != "" && strings.EqualFold(f.Where, op.From) {
			own[strings.ToLower(f.Sheet)] = true
		}
	}
	mine := func(sheet string) bool {
		if op.Sheet != "" {
			return strings.EqualFold(sheet, op.Sheet)
		}
		return !own[strings.ToLower(sheet)]
	}
	rename := func(f, home string) string { return formula.RenameName(f, home, op.From, op.To, mine) }
	out := append([]xlsx.Feature{}, fs...)
	for i, f := range out {
		switch f.Kind {
		case xlsx.FeatureTable:
			continue
		case xlsx.FeatureName:
			if strings.EqualFold(f.Sheet, op.Sheet) && strings.EqualFold(f.Where, op.From) {
				out[i].Where = op.To
			}
			out[i].What = rename(f.What, f.Sheet)
		}
		out[i].Rule = rename(f.Rule, f.Sheet)
		if len(f.Series) > 0 {
			out[i].Series = make([]string, len(f.Series))
			for k, s := range f.Series {
				out[i].Series[k] = rename(s, "")
			}
			out[i].Labels = make([]string, len(f.Labels))
			for k, s := range f.Labels {
				out[i].Labels[k] = rename(s, "")
			}
		}
	}
	return out
}

// nameRenamed notes a name renamed in a part of the session, by the sheet it
// was on in the file before (its own name then).
func (s *session) nameRenamed(op xlsx.NameOp) {
	for was, now := range s.renamed() {
		if op.Sheet != "" && strings.EqualFold(now, op.Sheet) {
			op.Sheet = was
		}
	}
	s.names = append(s.names, op)
}

// ---- Script API: names ----

// scriptRef is what a name is to refer to, from a script: a Range, or a
// formula as text ("=Rates!$B$2", "=0.25"). home is the sheet of references
// that name none.
func (s *scriptSession) scriptRef(what string, v goja.Value, home string) string {
	if v == nil || goja.IsUndefined(v) || goja.IsNull(v) {
		s.fail(`%s: give a Range, or a formula like "=Rates!$B$2"`, what)
	}
	if r, ok := v.Export().(*jsRange); ok {
		return formula.Reference(s.sheetName(r.sheet), r.r)
	}
	text := strings.TrimSpace(v.String())
	ref, isFormula := strings.CutPrefix(text, "=")
	if to, err := nameTarget(s.state(), ref, home); err == nil {
		return to
	}
	if !isFormula {
		s.fail(`%s: %q is no range; a formula begins with =`, what, text)
	}
	return ref
}

func (s *scriptSession) addName(name string, reference goja.Value, comment, sheet string) *jsNamedItem {
	what := fmt.Sprintf("addNamedItem(%q)", name)
	home := sheet
	if home == "" {
		home = s.state().FirstVisible().Name
	}
	ref := s.scriptRef(what, reference, home)
	for _, n := range s.state().Names {
		if strings.EqualFold(n.Name, name) && strings.EqualFold(n.Scope, sheet) {
			s.fail("%s: the name exists already (=%s); setFormula changes what it refers to", what, strings.TrimPrefix(n.Ref, "="))
		}
	}
	ch, err := s.editor().SetName(name, sheet, ref, comment)
	s.must(err)
	s.named(ch, "name "+ch.Name+" added")
	return &jsNamedItem{s, grid.DefinedName{Name: ch.Name, Ref: ch.Ref, Scope: ch.Sheet}}
}

func (s *scriptSession) named(ch book.NameChange, done string) {
	s.done = append(s.done, done)
	s.warnings = append(s.warnings, ch.Notes...)
}

func commentOf(v goja.Value) string {
	if v == nil || goja.IsUndefined(v) || goja.IsNull(v) {
		return ""
	}
	return v.String()
}

func (w *jsWorkbook) AddNamedItem(name string, reference, comment goja.Value) *jsNamedItem {
	return w.s.addName(name, reference, commentOf(comment), "")
}

func (w *jsWorksheet) AddNamedItem(name string, reference, comment goja.Value) *jsNamedItem {
	return w.s.addName(name, reference, commentOf(comment), w.s.sheetName(w.ref))
}

// GetNamedItem finds a name of the sheet's own.
func (w *jsWorksheet) GetNamedItem(name string) goja.Value {
	sheet := w.s.sheetName(w.ref)
	for _, n := range w.s.state().Names {
		if strings.EqualFold(n.Name, name) && strings.EqualFold(n.Scope, sheet) {
			return w.s.vm.ToValue(&jsNamedItem{w.s, n})
		}
	}
	return goja.Undefined()
}

func (n *jsNamedItem) GetScope() string {
	if n.n.Scope != "" {
		return "Worksheet"
	}
	return "Workbook"
}

// Delete deletes the name, used or not, as Office Scripts does; the change
// report tells of the formulas it leaves at #NAME?.
func (n *jsNamedItem) Delete() {
	ch, err := n.s.editor().DeleteName(n.n.Name, n.n.Scope)
	n.s.must(err)
	n.s.named(ch, "name "+ch.Name+" deleted")
}

func (n *jsNamedItem) SetFormula(f string) {
	home := n.n.Scope
	if home == "" {
		home = n.s.state().FirstVisible().Name
	}
	ref := n.s.scriptRef("setFormula", n.s.vm.ToValue(f), home)
	for _, now := range n.s.state().Names {
		if strings.EqualFold(now.Name, n.n.Name) && strings.EqualFold(now.Scope, n.n.Scope) {
			ch, err := n.s.editor().SetName(n.n.Name, n.n.Scope, ref, "")
			n.s.must(err)
			n.n.Ref = ch.Ref
			n.s.named(ch, "name "+ch.Name+" = "+ch.Ref)
			return
		}
	}
	n.s.fail("the name %s no longer exists", n.n.Name)
}

// shownText is a stored formula as a person types it.
func shownText(stored string) string { return formula.ShowAt(formula.FromFile(stored)) }
