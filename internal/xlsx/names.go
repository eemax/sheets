package xlsx

import (
	"archive/zip"
	"bytes"
	"errors"
	"fmt"
	"html"
	"regexp"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// Names of cells and ranges (Excel's defined names): made, moved, renamed
// and deleted. A name belongs to the workbook, or to one sheet, where it
// hides the workbook's of the same name. excelize keeps an element's
// attributes (a comment, hidden) only while it is left alone, so names are
// changed in place, not deleted and set again.

// NameChange is what a change of a name did.
type NameChange struct {
	Name  string // as the workbook spells it now
	From  string // renamed: what it was called
	Sheet string // the sheet whose own it is; "" for the workbook's
	Ref   string // what it refers to now; "" once deleted
	Was   string // what it referred to before; "" for a new name
	Uses  []NameUse
	Notes []string
}

// NameUse is a place that uses a name.
type NameUse struct {
	Kind  string // formula, name, conditional format, validation, chart, ...
	Where string
}

func (u NameUse) String() string {
	if u.Kind == "formula" {
		return u.Where
	}
	return u.Kind + " " + u.Where
}

// reservedNames are what Excel and sheets keep names of their own under.
var reservedNames = []string{"_xlnm.", "_xlfn.", "_xlws.", "_xlpm.", "_xlop.", "_xludf.", "_xlchart."}

func reservedName(name string) error {
	low := strings.ToLower(name)
	if strings.HasPrefix(low, recordPrefix) {
		return fmt.Errorf("%q: names beginning %s are sheets' own record of styling (sheets style --list)", name, recordPrefix)
	}
	for _, p := range reservedNames {
		if strings.HasPrefix(low, p) {
			return fmt.Errorf("%q: Excel keeps names beginning %s for itself", name, p)
		}
	}
	if low == "print_area" || low == "print_titles" {
		return fmt.Errorf("%q: Excel keeps this name for what a sheet prints", name)
	}
	return nil
}

// checkName refuses a name Excel does not take, or that an Excel table has.
func (e *Editor) checkName(name string) error {
	if err := reservedName(name); err != nil {
		return err
	}
	if err := formula.CheckName(name); err != nil {
		return err
	}
	// Of characters outside ASCII, excelize holds the list Excel takes.
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetDefinedName(&excelize.DefinedName{Name: name, RefersTo: "Sheet1!$A$1"}); err != nil {
		return fmt.Errorf("%q cannot be a name in Excel: it holds a character names may not", name)
	}
	for _, t := range e.patches.tables {
		if strings.EqualFold(t.name, name) {
			return fmt.Errorf("%q is the name of an Excel table (on %s), and Excel has one of a name: choose another", t.name, grid.QuoteSheet(t.sheet))
		}
	}
	return nil
}

// nameNow is a defined name as it stands; at is its place in the workbook's
// list.
type nameNow struct {
	at                int
	name, sheet, text string
}

// namesList lists the names as they stand, but for sheets' own records.
func (e *Editor) namesList() []nameNow {
	e.f.GetDefinedName() // reads the workbook part, if nothing has yet
	var out []nameNow
	if e.f.beside().WorkBook == nil || e.f.beside().WorkBook.DefinedNames == nil {
		return nil
	}
	for i, d := range e.f.beside().WorkBook.DefinedNames.DefinedName {
		n := nameNow{at: i, name: d.Name, text: strings.TrimPrefix(strings.TrimSpace(d.Data), "=")}
		if strings.HasPrefix(n.name, recordPrefix) {
			continue
		}
		if d.LocalSheetID != nil {
			if n.sheet = e.f.GetSheetName(*d.LocalSheetID); n.sheet == "" {
				continue // of a sheet that is not there
			}
		}
		out = append(out, n)
	}
	return out
}

// findName finds a name of the workbook (sheet ""), or a sheet's own.
func findName(list []nameNow, name, sheet string) *nameNow {
	for i := range list {
		if strings.EqualFold(list[i].name, name) && strings.EqualFold(list[i].sheet, sheet) {
			return &list[i]
		}
	}
	return nil
}

// needName is findName, saying what there is when there is none.
func needName(list []nameNow, name, sheet string) (*nameNow, error) {
	if err := reservedName(name); err != nil {
		return nil, err
	}
	if n := findName(list, name, sheet); n != nil {
		return n, nil
	}
	var all []string
	for _, n := range list {
		if strings.EqualFold(n.name, name) {
			if n.sheet == "" {
				return nil, fmt.Errorf("%s is a name of the workbook, not of sheet %s: leave out --sheet", n.name, grid.QuoteSheet(sheet))
			}
			return nil, fmt.Errorf("%s is a name of sheet %s's own: add --sheet %s", n.name, grid.QuoteSheet(n.sheet), grid.QuoteSheet(n.sheet))
		}
		if reservedName(n.name) == nil {
			all = append(all, n.name)
		}
	}
	if len(all) == 0 {
		return nil, fmt.Errorf("no name %q: the workbook has no names", name)
	}
	if len(all) > 10 {
		all = append(all[:10:10], fmt.Sprintf("and %d more", len(all)-10))
	}
	return nil, fmt.Errorf("no name %q (names: %s)", name, strings.Join(all, ", "))
}

// meansName tells on which sheets a word means the name: a sheet's own on that
// sheet, the workbook's where no sheet has its own.
func meansName(list []nameNow, name, sheet string) formula.NameIn {
	if sheet != "" {
		return func(on string) bool { return strings.EqualFold(on, sheet) }
	}
	own := map[string]bool{}
	for _, n := range list {
		if n.sheet != "" && strings.EqualFold(n.name, name) {
			own[strings.ToLower(n.sheet)] = true
		}
	}
	return func(on string) bool { return !own[strings.ToLower(on)] }
}

// namesAcross finds the names that would change meaning in a paste. A
// local name on either sheet is enough: it can hide a workbook name or
// turn a missing name into a value. Look only at formulas going along,
// once for the whole paste even when the block is repeated.
func (e *Editor) namesAcross(b *block, to string, contents bool, dvs []*excelize.DataValidation, conds *condSection, tables []tableNow) (names []string, dynamic bool) {
	if strings.EqualFold(b.sheet, to) || !contents && len(dvs) == 0 && conds == nil {
		return nil, false
	}
	local := map[string]string{}
	for _, n := range e.namesList() {
		if strings.EqualFold(n.sheet, b.sheet) || strings.EqualFold(n.sheet, to) {
			key := strings.ToUpper(n.name)
			if !strings.HasPrefix(key, "_XLNM.") { // not Excel's filter and print settings
				local[key] = n.name
			}
		}
	}
	if len(local) == 0 {
		return nil, false
	}
	check := func(f string) string {
		if f != "" && len(local) != 0 {
			used, formed := formula.UnqualifiedNames(f, local)
			dynamic = dynamic || formed
			for _, name := range used {
				names = append(names, name)
				delete(local, strings.ToUpper(name))
			}
		}
		return f
	}
	if contents {
		for _, h := range b.cells.all() {
			check(h.formula)
		}
		for _, t := range tables {
			for _, g := range tableFormula.FindAllSubmatch(t.xml, -1) {
				check(html.UnescapeString(string(g[2])))
			}
		}
	}
	for _, dv := range dvs {
		check(unescapeXML(dv.Formula1))
		check(unescapeXML(dv.Formula2))
	}
	if conds != nil {
		for _, list := range [][][]byte{conds.blocks, conds.ext} {
			for _, el := range list {
				if overlaps(sqrefRanges(condSqref(el)), []grid.Range{b.r}) {
					ruleFormulas(el, check)
				}
			}
		}
	}
	sort.Strings(names)
	return names, dynamic
}

// recomputeUsers has the formulas that read a name, themselves or through
// other names, computed again when saving, and those that may by its text
// (INDIRECT). It tells whether the name comes to read itself.
func (e *Editor) recomputeUsers(list []nameNow, name, sheet string) (cycle bool, err error) {
	type target struct {
		name string
		mine formula.NameIn
	}
	// A name of the workbook is read on the sheet that uses it: what it
	// says of a sheet's own name may mean that one.
	loose := func(mine formula.NameIn) formula.NameIn {
		return func(on string) bool { return on == "" || mine(on) }
	}
	targets := []target{{name, loose(meansName(list, name, sheet))}}
	taken := map[int]bool{}
	for i := 0; i < len(targets); i++ {
		for _, n := range list {
			if taken[n.at] || !formula.UsesName(n.text, n.sheet, targets[i].name, targets[i].mine) {
				continue
			}
			if strings.EqualFold(n.name, name) && strings.EqualFold(n.sheet, sheet) {
				return true, nil
			}
			taken[n.at] = true
			targets = append(targets, target{n.name, loose(meansName(list, n.name, n.sheet))})
		}
	}
	// So do names using INDIRECT, and names using those.
	for _, n := range list {
		if !taken[n.at] && hasFn(n.text, "INDIRECT") {
			taken[n.at] = true
			targets = append(targets, target{n.name, loose(meansName(list, n.name, n.sheet))})
		}
	}
	for i := 1; i < len(targets); i++ {
		for _, n := range list {
			if !taken[n.at] && formula.UsesName(n.text, n.sheet, targets[i].name, targets[i].mine) {
				taken[n.at] = true
				targets = append(targets, target{n.name, loose(meansName(list, n.name, n.sheet))})
			}
		}
	}
	now, err := e.formulasNow()
	if err != nil {
		return false, err
	}
	for _, f := range now {
		if hasFn(f.text, "INDIRECT") {
			e.mustRecompute(f.sheet, f.row, f.col)
			continue
		}
		for _, t := range targets {
			if formula.UsesName(f.text, f.sheet, t.name, t.mine) {
				e.mustRecompute(f.sheet, f.row, f.col)
				break
			}
		}
	}
	return false, nil
}

// namesChanged brings the names the session looks at up to those the file
// now has.
func (e *Editor) namesChanged() {
	e.wb.Names = nil
	for _, n := range e.namesList() {
		if !strings.HasPrefix(n.name, "_xlnm.") {
			e.wb.Names = append(e.wb.Names, grid.DefinedName{Name: n.name, Ref: n.text, Scope: n.sheet})
		}
	}
	e.edits++
}

// SetName makes a name of the workbook, or of a sheet when given, for what
// ref says (Rates!$B$2, or a formula), or points the one there at it. A
// comment is kept with it, when given.
func (e *Editor) SetName(name, sheet, ref, comment string) (NameChange, error) {
	if sheet != "" {
		var err error
		if sheet, err = e.sheetName(sheet); err != nil {
			return NameChange{}, err
		}
	}
	list := e.namesList()
	old := findName(list, name, sheet)
	var err error
	if old == nil {
		err = e.checkName(name)
	} else {
		err = reservedName(name) // the file has it already, whatever it is
	}
	if err != nil {
		return NameChange{}, err
	}
	ref = strings.TrimPrefix(strings.TrimSpace(ref), "=")
	if err := e.checkNameRef(name, ref); err != nil {
		return NameChange{}, err
	}
	ch := NameChange{Name: name, Sheet: sheet, Ref: ref}
	if old != nil {
		ch.Name, ch.Was = old.name, old.text
	} else {
		if sheet != "" && findName(list, name, "") != nil {
			// The workbook's name, hidden on this sheet from now on.
			now, err := e.formulasNow()
			if err != nil {
				return NameChange{}, err
			}
			n := 0
			for _, f := range now {
				if formula.UsesName(f.text, f.sheet, name, meansName(list, name, sheet)) {
					n++
				}
			}
			var rules []string
			e.eachOther(func(kind, where, home, text string) {
				if at := "the " + kind + " " + where; formula.UsesName(text, home, name, meansName(list, name, sheet)) && !slices.Contains(rules, at) {
					rules = append(rules, at)
				}
			})
			if len(rules) > 0 {
				ch.Notes = append(ch.Notes, fmt.Sprintf("what else uses %s on %s now means this one, not the workbook's: %s", name, grid.QuoteSheet(sheet), firstFew(rules)))
			}
			if n > 0 {
				ch.Notes = append(ch.Notes, fmt.Sprintf("%s on %s using %s now %s this one, not the workbook's", countOf(n, "formula"), grid.QuoteSheet(sheet), name, map[bool]string{true: "reads", false: "read"}[n == 1]))
			}
		}
		list = append(list, nameNow{at: -1, name: name, sheet: sheet})
	}
	findName(list, name, sheet).text = formula.FromFile(formula.ToFile(ref))
	cycle, err := e.recomputeUsers(list, name, sheet)
	if err != nil {
		return NameChange{}, err
	}
	if cycle {
		return NameChange{}, fmt.Errorf("%s = %s refers to itself", name, ref)
	}
	stored := formula.ToFile(ref)
	if old == nil {
		if err := e.f.beside().SetDefinedName(&excelize.DefinedName{Name: name, RefersTo: stored, Comment: comment, Scope: sheet}); err != nil {
			return NameChange{}, fmt.Errorf("naming %s: %w", name, err)
		}
	} else {
		d := &e.f.beside().WorkBook.DefinedNames.DefinedName[old.at]
		d.Data = stored
		if comment != "" {
			d.Comment = comment
		}
	}
	e.namesChanged()
	return ch, nil
}

// checkNameRef refuses what a name cannot refer to.
func (e *Editor) checkNameRef(name, ref string) error {
	if err := formula.Check(ref); err != nil {
		return fmt.Errorf("%s: =%s is not a valid formula: %v", name, ref, err)
	}
	if err := formula.Enterable(ref); err != nil {
		return fmt.Errorf("%s: %w", name, formula.Explain(ref, err))
	}
	held := formula.FromFile(formula.ToFile(ref)) // A2:.A9 as sheets holds it
	if loose := formula.Unfixed(held); len(loose) > 0 {
		return fmt.Errorf("%s: =%s has %s, which would shift with the cell the name is used in: write references with their sheet and $, like Sheet1!$A$1", name, ref, loose[0])
	}
	for _, u := range formula.RefUses(held) {
		if _, err := e.sheetName(u.Sheet); err != nil {
			return fmt.Errorf("%s: =%s: %w", name, ref, err)
		}
	}
	return nil
}

// DeleteName deletes a name. What uses it then shows #NAME?, as in Excel;
// callers look at NameUses first.
func (e *Editor) DeleteName(name, sheet string) (NameChange, error) {
	list := e.namesList()
	n, err := needName(list, name, sheet)
	if err != nil {
		return NameChange{}, err
	}
	if _, err := e.recomputeUsers(list, name, sheet); err != nil {
		return NameChange{}, err
	}
	var notes []string
	if text := e.namedAsText(n.name, false); len(text) > 0 {
		notes = append(notes, fmt.Sprintf("INDIRECT still names %s as text, and gives #REF! without it: %s", n.name, firstFew(text)))
	}
	ds := &e.f.beside().WorkBook.DefinedNames.DefinedName
	*ds = append((*ds)[:n.at], (*ds)[n.at+1:]...)
	e.namesChanged()
	ch := NameChange{Name: n.name, Sheet: n.sheet, Was: n.text, Notes: notes}
	if sheet != "" && findName(list, name, "") != nil {
		ch.Notes = append(ch.Notes, fmt.Sprintf("the workbook has a name %s too, which %s sees now", n.name, grid.QuoteSheet(n.sheet)))
	}
	return ch, nil
}

// RenameName renames a name and every use of it, in the workbook as opened:
// formulas on all sheets (each as it is stored: plain, shared, array),
// conditional formats, validations, charts, other names and table formulas.
func (e *Editor) RenameName(name, sheet, to string) (NameChange, error) {
	if e.changed.Len() > 0 || e.lines != nil || e.patches.renameName != nil || e.sheetsChanged {
		return NameChange{}, errors.New("internal error: a name is renamed in the workbook as saved")
	}
	list := e.namesList()
	n, err := needName(list, name, sheet)
	if err != nil {
		return NameChange{}, err
	}
	name, sheet = n.name, n.sheet
	if err := e.checkName(to); err != nil {
		return NameChange{}, err
	}
	if other := findName(list, to, sheet); other != nil && other.at != n.at {
		return NameChange{}, fmt.Errorf("the name %s exists already (%s): delete it first, or choose another", other.name, other.text)
	}
	mine := meansName(list, name, sheet)
	if err := e.checkRename(list, name, sheet, to, mine); err != nil {
		return NameChange{}, err
	}
	uses, err := e.usesOf(list, n)
	if err != nil {
		return NameChange{}, err
	}
	ch := NameChange{Name: to, From: name, Sheet: sheet, Ref: n.text, Was: n.text, Uses: uses}
	ch.Notes = e.unfollowed(name, sheet)

	// A formula using the name reads the same cells as before, so its result
	// stands; one that used the new name when nothing had it reads them now.
	if !strings.EqualFold(name, to) {
		if _, err := e.recomputeUsers(append(list[:len(list):len(list)], nameNow{at: -1, name: to, sheet: sheet}), to, sheet); err != nil {
			return NameChange{}, err
		}
	}

	rewrite := func(f, home string) string { return formula.RenameName(f, home, name, to, mine) }
	ds := e.f.beside().WorkBook.DefinedNames.DefinedName
	for _, d := range list {
		// Another name's text, a print area's too.
		if text := rewrite(ds[d.at].Data, d.sheet); text != ds[d.at].Data {
			ds[d.at].Data = text
		}
	}
	ds[n.at].Name = to
	e.nameOps = append(e.nameOps, NameOp{sheet, name, to})
	if err := e.rewriteCondRecords(func(f string, rec Record) string { return rewrite(f, rec.Sheet) }); err != nil {
		return NameChange{}, err
	}
	for i, t := range e.patches.tables {
		e.patches.tables[i].xml = tableFormula.ReplaceAllFunc(t.xml, func(m []byte) []byte {
			return rewriteGroup(tableFormula, m, func(f string) string { return rewrite(f, t.sheet) })
		})
	}
	e.patches.renameName = rewrite
	for _, s := range e.wb.Sheets {
		e.asRewritten(s, func(f string, _, _ int) string { return rewrite(f, s.Name) })
	}
	e.namesChanged()
	return ch, nil
}

// checkRename refuses a new name that would change what formulas mean:
// where the sheet of a formula has a name of its own called that, or the
// formula a parameter.
func (e *Editor) checkRename(list []nameNow, name, sheet, to string, mine formula.NameIn) error {
	now, err := e.formulasNow()
	if err != nil {
		return err
	}
	hides := findName(list, to, "") != nil && sheet != "" // the new name would hide the workbook's
	check := func(text, home, where string) error {
		if why := formula.RenameClash(text, home, name, to, mine); why != "" {
			return fmt.Errorf("%s cannot be renamed %s: %s uses it, and %s; choose another name", name, to, where, why)
		}
		if other := findName(list, to, home); sheet == "" && home != "" && other != nil && formula.UsesName(text, home, name, mine) {
			return fmt.Errorf("%s cannot be renamed %s: sheet %s has its own %s (%s), which %s would read instead; choose another name", name, to, grid.QuoteSheet(home), other.name, other.text, where)
		}
		if hides && formula.UsesName(text, home, to, func(on string) bool { return strings.EqualFold(on, sheet) }) {
			return fmt.Errorf("%s cannot be renamed %s: %s uses the workbook's name %s, and would read this one instead; choose another name", name, to, where, to)
		}
		return nil
	}
	var cells []*formulaAt
	for _, f := range now {
		cells = append(cells, f)
	}
	sortFormulas(cells, e.sheetIndex)
	for _, f := range cells {
		if err := check(f.text, f.sheet, grid.FormatRef(f.sheet, grid.Range{R1: f.row, C1: f.col, R2: f.row, C2: f.col})); err != nil {
			return err
		}
	}
	for _, n := range list {
		if err := check(n.text, n.sheet, "the name "+n.name); err != nil {
			return err
		}
	}
	var clash error
	e.eachOther(func(kind, where, home, text string) {
		if clash == nil {
			clash = check(text, home, "the "+kind+" "+where)
		}
	})
	return clash
}

func sortFormulas(fs []*formulaAt, order func(string) int) {
	sort.Slice(fs, func(i, j int) bool {
		a, b := fs[i], fs[j]
		if a.sheet != b.sheet {
			return order(a.sheet) < order(b.sheet)
		}
		if a.row != b.row {
			return a.row < b.row
		}
		return a.col < b.col
	})
}

// unfollowed notes what Excel leaves as it was when a name is renamed: the
// name inside text (INDIRECT("Rate")), and links to it.
func (e *Editor) unfollowed(name, sheet string) []string {
	var links, out []string
	for _, u := range e.linksTo(name, sheet) {
		links = append(links, u.Where)
	}
	if text := e.namedAsText(name, false); len(text) > 0 {
		out = append(out, fmt.Sprintf("INDIRECT still names %s as text, which no rename follows: %s", name, firstFew(text)))
	}
	if len(links) > 0 {
		out = append(out, fmt.Sprintf("hyperlinks still point to %s, as Excel leaves them: %s (sheets link sets them)", name, firstFew(links)))
	}
	return out
}

// namedAsText lists where INDIRECT has a name in quotes: in cells, rules,
// charts and other names. A table can also begin a structured reference
// inside the quotes: INDIRECT("Sales[Units]").
func (e *Editor) namedAsText(name string, table bool) []string {
	var text []string
	start := `"` + strings.ToLower(name)
	reads := func(f string) bool {
		lower := strings.ToLower(f)
		return (strings.Contains(lower, start+`"`) || table && strings.Contains(lower, start+"[")) && hasFn(f, "INDIRECT")
	}
	for _, s := range e.wb.Sheets {
		s.Each(s.Used(), func(r, c int, cell *grid.Cell) {
			if cell.Formula != "" && reads(cell.Formula) {
				text = append(text, grid.FormatRef(s.Name, grid.Range{R1: r, C1: c, R2: r, C2: c}))
			}
		})
	}
	e.eachOther(func(kind, where, _, f string) {
		at := "the " + kind + " " + where
		if kind != "table" && reads(f) && !slices.Contains(text, at) {
			text = append(text, at)
		}
	})
	for _, n := range e.namesList() {
		if reads(n.text) {
			text = append(text, "the name "+n.name)
		}
	}
	return text
}

func firstFew(at []string) string {
	if len(at) > 5 {
		at = append(at[:5:5], fmt.Sprintf("and %d more", len(at)-5))
	}
	return strings.Join(at, ", ")
}

// linksTo lists the hyperlinks pointing to a name.
func (e *Editor) linksTo(name, sheet string) []NameUse {
	var out []NameUse
	for _, s := range e.wb.Sheets {
		for _, l := range s.Links {
			if strings.EqualFold(l.Location, name) && (sheet == "" || strings.EqualFold(sheet, s.Name)) {
				out = append(out, NameUse{"link", "on " + grid.FormatRef(s.Name, grid.Range{R1: l.Row, C1: l.Col, R2: l.Row, C2: l.Col})})
			}
		}
	}
	return out
}

// NameUses lists what uses a name: formulas first, then the rest.
func (e *Editor) NameUses(name, sheet string) ([]NameUse, error) {
	list := e.namesList()
	n, err := needName(list, name, sheet)
	if err != nil {
		return nil, err
	}
	uses, err := e.usesOf(list, n)
	if err != nil {
		return nil, err
	}
	return append(uses, e.linksTo(n.name, n.sheet)...), nil
}

func (e *Editor) usesOf(list []nameNow, n *nameNow) ([]NameUse, error) {
	mine := meansName(list, n.name, n.sheet)
	now, err := e.formulasNow()
	if err != nil {
		return nil, err
	}
	var cells []*formulaAt
	for _, f := range now {
		if formula.UsesName(f.text, f.sheet, n.name, mine) {
			cells = append(cells, f)
		}
	}
	sortFormulas(cells, e.sheetIndex)
	var out []NameUse
	for _, f := range cells {
		out = append(out, NameUse{"formula", grid.FormatRef(f.sheet, grid.Range{R1: f.row, C1: f.col, R2: f.row, C2: f.col})})
	}
	for _, o := range list {
		if formula.UsesName(o.text, o.sheet, n.name, mine) {
			switch {
			case strings.HasPrefix(o.name, "_xlnm."):
				out = append(out, NameUse{"print setting", "of " + grid.QuoteSheet(o.sheet)})
			default:
				out = append(out, NameUse{"name", o.name})
			}
		}
	}
	seen := map[NameUse]bool{}
	e.eachOther(func(kind, where, home, text string) {
		if u := (NameUse{kind, where}); !seen[u] && formula.UsesName(text, home, n.name, mine) {
			seen[u] = true
			out = append(out, u)
		}
	})
	return out, nil
}

// Formulas outside cells, by where they stand in a package.
var (
	sparklineEl  = regexp.MustCompile(`(?s)<x14:sparkline>.*?</x14:sparkline>`)
	chartFormula = regexp.MustCompile(`(<(?:[A-Za-z0-9]+:)?(?:f|sqref)\b[^>]*>)([^<]*)(</)`)
	shapeText    = regexp.MustCompile(`(\stextlink=")([^"]*)(")`)
	controlAttr  = regexp.MustCompile(`(\sfmla(?:Link|Range|Group|Txbx|Pict)=")([^"]*)(")`)
	controlVML   = regexp.MustCompile(`(<x:Fmla(?:Link|Range|Group|Txbx|Pict|Macro)>)([^<]*)(</)`)
	pivotSource  = regexp.MustCompile(`<(?:\w+:)?(?:worksheetSource|rangeSet)\b[^>]*>`)
	controlCells = regexp.MustCompile(`(\s(?:linkedCell|listFillRange|cf)=")([^"]*)(")`)
	consolidated = regexp.MustCompile(`<(?:\w+:)?dataRef\b[^>]*>`)
	sheetAttr    = regexp.MustCompile(`\ssheet="([^"]*)"`)
)

// elsewhere is what of a part outside the sheets holds formulas: charts,
// shapes showing a cell, form controls; nil for others. (Pivot sources name
// theirs outright: see renameNameElsewhere.)
func elsewhere(part string) (kind string, re *regexp.Regexp) {
	low := strings.ToLower(part)
	switch {
	case strings.HasPrefix(low, "xl/charts/chart") && strings.HasSuffix(low, ".xml"):
		return "chart", chartFormula
	case strings.HasPrefix(low, "xl/drawings/") && strings.HasSuffix(low, ".xml"):
		return "shape", shapeText
	case strings.HasPrefix(low, "xl/drawings/") && strings.HasSuffix(low, ".vml"):
		return "form control", controlVML
	case strings.HasPrefix(low, "xl/ctrlprops/"):
		return "form control", controlAttr
	case strings.HasPrefix(low, "xl/pivotcache/") && strings.Contains(low, "definition") && strings.HasSuffix(low, ".xml"):
		return "pivot table", pivotSource
	case low == "xl/connections.xml":
		return "query parameter", paramCell
	}
	return "", nil
}

// eachControl gives fn what the controls of a sheet (ActiveX) are linked to
// and list, and the name a consolidation reads, and writes what it makes of
// them; tail is what follows the sheet's rows.
func eachControl(tail []byte, fn func(kind, f string) string) []byte {
	tail = controlTag.ReplaceAllFunc(tail, func(tag []byte) []byte {
		return controlCells.ReplaceAllFunc(tag, func(m []byte) []byte {
			return rewriteGroup(controlCells, m, func(f string) string { return fn("control", f) })
		})
	})
	return consolidated.ReplaceAllFunc(tail, func(tag []byte) []byte {
		if bytes.Contains(tag, []byte(" r:id=")) {
			return tag // in another workbook
		}
		return nameAttr.ReplaceAllFunc(tag, func(m []byte) []byte {
			return rewriteGroup(nameAttr, m, func(f string) string { return fn("consolidation", f) })
		})
	})
}

// eachOther calls fn with every formula outside cells and names, as the
// file holds it: of conditional formats, validations and sparklines (home
// is their sheet), tables, charts and the like (home "").
func (e *Editor) eachOther(fn func(kind, where, home, text string)) {
	for _, t := range e.patches.tables {
		for _, g := range tableFormula.FindAllSubmatch(t.xml, -1) {
			fn("table", t.name, t.sheet, html.UnescapeString(string(g[2])))
		}
	}
	for _, s := range e.wb.Sheets {
		for _, c := range s.Charts {
			for _, sr := range c.Series {
				for _, f := range []string{sr.Name, sr.Categories, sr.Values} {
					if f != "" {
						fn("chart", "at "+grid.QuoteSheet(s.Name)+"!"+c.Anchor, "", f)
					}
				}
			}
		}
	}
	if e.data == nil {
		return
	}
	zr, err := zip.NewReader(bytes.NewReader(e.data), int64(len(e.data)))
	if err != nil {
		return
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, zf := range zr.File {
		p.files[strings.ToLower(zf.Name)] = zf
	}
	_, _, parts, err := p.workbookParts()
	if err != nil {
		return
	}
	for _, name := range e.f.GetSheetList() {
		b, err := p.read(parts[name])
		if err != nil {
			continue
		}
		if i := bytes.LastIndex(b, []byte("</sheetData>")); i >= 0 {
			b = b[i:]
		}
		for _, k := range []struct {
			kind string
			re   *regexp.Regexp
		}{{"", ruleEl}, {"validation", x14DvEl}, {"sparkline", sparklineEl}} {
			for _, el := range k.re.FindAll(b, -1) {
				kind := k.kind
				if kind == "" {
					kind = "conditional format"
					if bytes.HasPrefix(el, []byte("<dataValidation")) {
						kind = "validation"
					}
				}
				where := ""
				withSqref(el, func(sq string) string { where = grid.QuoteSheet(name) + "!" + sq; return sq })
				ruleFormulas(el, func(f string) string { fn(kind, where, name, f); return f })
			}
		}
		eachControl(b, func(kind, f string) string { fn(kind, "on "+grid.QuoteSheet(name), name, f); return f })
	}
	for _, zf := range zr.File {
		kind, re := elsewhere(zf.Name)
		if re == nil {
			continue
		}
		b, err := p.read(zf.Name)
		if err != nil {
			continue
		}
		if re == pivotSource {
			eachPivotSource(b, func(name, sheet string) string { fn(kind, "source", sheet, name); return name })
			continue
		}
		if kind == "chart" {
			// Its series are told by where it stands (above); what else it
			// draws from names (a title, error bars) by its part.
			for _, g := range re.FindAllSubmatch(b, -1) {
				if f := html.UnescapeString(string(g[2])); !e.seriesHas(f) {
					fn(kind, "("+zf.Name+")", "", f)
				}
			}
			continue
		}
		for _, g := range re.FindAllSubmatch(b, -1) {
			fn(kind, "("+zf.Name+")", "", html.UnescapeString(string(g[2])))
		}
		if re == shapeText {
			for _, g := range cameraRange.FindAllSubmatch(b, -1) {
				fn("linked picture", "("+zf.Name+")", "", html.UnescapeString(string(g[2])))
			}
		}
	}
}

func (e *Editor) seriesHas(f string) bool {
	for _, s := range e.wb.Sheets {
		for _, c := range s.Charts {
			for _, sr := range c.Series {
				if f == sr.Name || f == sr.Categories || f == sr.Values {
					return true
				}
			}
		}
	}
	return false
}

// eachPivotSource gives fn the name a pivot table's source has (a name's or
// a table's), with the sheet it is looked up on, and writes what it makes
// of it.
func eachPivotSource(b []byte, fn func(name, sheet string) string) []byte {
	return pivotSource.ReplaceAllFunc(b, func(tag []byte) []byte {
		if bytes.Contains(tag, []byte(" r:id=")) {
			return tag // in another workbook
		}
		sheet := ""
		if m := sheetAttr.FindSubmatch(tag); m != nil {
			sheet = html.UnescapeString(string(m[1]))
		}
		return nameAttr.ReplaceAllFunc(tag, func(m []byte) []byte {
			return rewriteGroup(nameAttr, m, func(f string) string { return fn(f, sheet) })
		})
	})
}

// rewriteGroup rewrites the text, a match's second group of three, with fn.
func rewriteGroup(re *regexp.Regexp, m []byte, fn func(string) string) []byte {
	g := re.FindSubmatch(m)
	text := html.UnescapeString(string(g[2]))
	out := fn(text)
	if out == text {
		return m
	}
	return append(append(append([]byte{}, g[1]...), xmlEscape(out)...), g[3]...)
}

// renameNameElsewhere follows a renamed name in a part that is no sheet:
// charts, shapes, form controls and pivot sources.
func (p *patches) renameNameElsewhere(part string, b []byte) []byte {
	if p.renameName == nil {
		return b
	}
	_, re := elsewhere(part)
	switch re {
	case nil:
		return b
	case pivotSource:
		return eachPivotSource(b, p.renameName)
	}
	b = re.ReplaceAllFunc(b, func(m []byte) []byte {
		return rewriteGroup(re, m, func(f string) string { return p.renameName(f, "") })
	})
	if re == shapeText {
		b = cameraRange.ReplaceAllFunc(b, func(m []byte) []byte {
			return rewriteGroup(cameraRange, m, func(f string) string { return p.renameName(f, "") })
		})
	}
	return b
}

// keepNames returns what sets a name again that was taken off, as it was:
// with the attributes excelize would drop (hidden, function), and whatever
// it is called.
func keepNames(f *excelize.File) func(*excelize.DefinedName) error {
	f.GetDefinedName()
	if f.WorkBook == nil || f.WorkBook.DefinedNames == nil {
		return f.SetDefinedName
	}
	had := append(f.WorkBook.DefinedNames.DefinedName[:0:0], f.WorkBook.DefinedNames.DefinedName...)
	return func(n *excelize.DefinedName) error {
		tmp := *n
		tmp.Name = "_put_back"
		if tmp.RefersTo == "" {
			tmp.RefersTo = "#REF!"
		}
		if err := f.SetDefinedName(&tmp); err != nil {
			return err
		}
		ds := f.WorkBook.DefinedNames.DefinedName
		d := &ds[len(ds)-1]
		for _, h := range had {
			if h.Name == n.Name && (h.LocalSheetID == nil) == (d.LocalSheetID == nil) && (h.LocalSheetID == nil || *h.LocalSheetID == *d.LocalSheetID) {
				h.Data, h.Comment = d.Data, d.Comment
				*d = h
				break
			}
		}
		d.Name = n.Name
		return nil
	}
}

// moveSheet moves a sheet before another. excelize's own MoveSheet reads
// every sheet for its selection, which a chart sheet has none of (it
// panics), and leaves the names of sheets' own as they were: they say whose
// they are by the sheet's position, and would become another sheet's, print
// areas too.
func moveSheet(f *excelize.File, name, before string) error {
	was := f.GetSheetList()
	from, to := indexOf(was, name), indexOf(was, before)
	switch {
	case from < 0:
		return excelize.ErrSheetNotExist{SheetName: name}
	case to < 0:
		return excelize.ErrSheetNotExist{SheetName: before}
	case from == to:
		return nil
	}
	sheets := f.WorkBook.Sheets.Sheet
	moved := sheets[from]
	sheets = slices.Delete(sheets, from, from+1)
	if to > from {
		to--
	}
	f.WorkBook.Sheets.Sheet = slices.Insert(sheets, to, moved)
	now := f.GetSheetList()
	at := func(i int) int {
		if i < 0 || i >= len(was) {
			return i
		}
		return indexOf(now, was[i])
	}
	if v := f.WorkBook.BookViews; v != nil {
		for i := range v.WorkBookView {
			v.WorkBookView[i].ActiveTab = at(v.WorkBookView[i].ActiveTab)
		}
	}
	if f.WorkBook.DefinedNames != nil {
		ds := f.WorkBook.DefinedNames.DefinedName
		for i := range ds {
			if id := ds[i].LocalSheetID; id != nil {
				to := at(*id)
				ds[i].LocalSheetID = &to
			}
		}
	}
	return nil
}
