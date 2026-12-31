// Package lint finds problems in a workbook: errors, broken references,
// formulas that break their column's pattern, totals that miss rows,
// numbers stored as text. It works on the format-neutral grid.
package lint

import (
	"fmt"
	"maps"
	"math"
	"regexp"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// Severity orders findings.
type Severity int

const (
	Note Severity = iota
	Warning
	Error
)

func (s Severity) String() string { return [...]string{"note", "warning", "error"}[s] }

// MarshalText makes severities read as words in JSON.
func (s Severity) MarshalText() ([]byte, error) { return []byte(s.String()), nil }

// ParseSeverity reads "note", "warning" or "error".
func ParseSeverity(s string) (Severity, bool) {
	for i, n := range []string{"note", "warning", "error"} {
		if strings.EqualFold(s, n) {
			return Severity(i), true
		}
	}
	return 0, false
}

// Finding is one problem, possibly covering several cells.
type Finding struct {
	Rule     string   `json:"rule"`
	Severity Severity `json:"severity"`
	Sheet    string   `json:"sheet,omitempty"`
	Cells    []string `json:"cells,omitempty"` // A1 refs on Sheet
	Message  string   `json:"message"`
	row, col int      // position for sorting
}

// Rules describes each rule, for documentation and --help.
var Rules = []struct{ Name, Severity, What string }{
	{"error-value", "error", "a cell shows an error value (#DIV/0!, #N/A, #VALUE!, ...)"},
	{"broken-reference", "error", "a formula or name refers to deleted cells (#REF!)"},
	{"missing-sheet", "error", "a formula, a name, a conditional format or a validation refers to a sheet the workbook does not have (#REF! in Excel)"},
	{"unknown-function", "error", "a formula calls a function Excel does not have (#NAME?)"},
	{"inconsistent-formula", "warning", "a cell breaks the formula pattern of its column, or holds a typed-in value where the column computes"},
	{"missing-formula", "warning", "a row of a formula column has data but no formula (rows added without it)"},
	{"total-range", "warning", "a total row formula leaves out rows of its table"},
	{"double-count", "warning", "a SUM adds a total together with the rows that total adds"},
	{"label-mismatch", "warning", "a formula reads another line (or column) than its label names, where the line its label names exists"},
	{"unprefixed-function", "error", "a formula calls a function added after Excel 2007 stored without the _xlfn. prefix Excel needs, as openpyxl writes it (#NAME? in Excel)"},
	{"unknown-table", "error", "a structured reference names an Excel table the workbook does not have"},
	{"implicit-intersection", "warning", "a formula computes over a range where one value goes but is stored for older Excel, which reads one cell of the range (Excel 365 shows it with @)"},
	{"number-as-text", "warning", "numbers or dates stored as text in a number or date column, or between numbers (SUM ignores them)"},
	{"duplicate-header", "warning", "two columns of a table share a header"},
	{"merged-in-table", "warning", "merged cells inside a table's data (sorting and filtering break)"},
	{"stale-filter", "warning", "rows shown or hidden otherwise than the filter over them would have it, since values changed (sheets filter --reapply)"},
	{"mixed-types", "note", "a number column also holds text"},
	{"stray-whitespace", "note", "text with leading or trailing spaces (lookups and grouping miss it)"},
	{"repeated-constant", "note", "the same number typed into many formulas; a cell would make it visible and editable"},
	{"external-link", "note", "a formula refers to another workbook"},
	{"volatile-function", "note", "a formula uses a function that recalculates on every change (NOW, TODAY, RAND, OFFSET, INDIRECT)"},
}

// Options narrow the check.
type Options struct {
	Sheets []string // only these sheets; empty means all
	// Rules are the formulas of conditional formats and validations, where they are to be
	// looked at too.
	Rules []grid.RuleFormula
}

// Check lints a workbook.
func Check(wb *grid.Workbook, opts Options) []Finding {
	var out []Finding
	isName := names(wb)
	only := func(s *grid.Sheet) bool { return len(opts.Sheets) == 0 || nameIn(s.Name, opts.Sheets) }
	regionsOf := map[*grid.Sheet][]analyze.Region{}
	regions := func(s *grid.Sheet) []analyze.Region {
		if r, ok := regionsOf[s]; ok {
			return r
		}
		regionsOf[s] = analyze.Regions(wb, s)
		return regionsOf[s]
	}
	for _, s := range wb.Sheets {
		if !only(s) {
			continue
		}
		out = append(out, cells(wb, s, isName)...)
		for _, reg := range regions(s) {
			if reg.IsTable() || reg.Continues > 0 && !reg.Body.Empty() {
				out = append(out, table(wb, s, reg.Headed())...)
			}
		}
		out = append(out, textNumbers(wb, s, regions(s))...)
		out = append(out, constants(s)...)
		out = append(out, staleFilters(wb, s)...)
	}
	formulas := allFormulas(wb)
	out = append(out, doubleCounts(wb, formulas, only)...)
	out = append(out, labelMismatches(wb, formulas, regions, only)...)
	out = append(out, unknownTables(wb, formulas, only)...)
	out = append(out, legacyArrays(formulas, only)...)
	out = append(out, unprefixedFunctions(formulas, only)...)
	for _, n := range wb.Names {
		if strings.Contains(n.Ref, "#REF!") {
			out = append(out, Finding{Rule: "broken-reference", Severity: Error, Message: fmt.Sprintf("name %s refers to deleted cells: %s", n.Name, n.Ref), row: math.MaxInt})
		}
	}
	for _, n := range wb.Names {
		for _, gone := range missingSheets(wb, n.Ref) {
			out = append(out, Finding{Rule: "missing-sheet", Severity: Error, Message: fmt.Sprintf("name %s refers %s", n.Name, notThere(wb, gone)), row: math.MaxInt})
		}
	}
	out = append(out, ruleSheets(wb, opts.Rules, only)...)
	order := map[string]int{}
	for i, s := range wb.Sheets {
		order[s.Name] = i
	}
	sort.SliceStable(out, func(i, j int) bool {
		a, b := out[i], out[j]
		if a.Severity != b.Severity {
			return a.Severity > b.Severity
		}
		if order[a.Sheet] != order[b.Sheet] {
			return order[a.Sheet] < order[b.Sheet]
		}
		if a.row != b.row {
			return a.row < b.row
		}
		return a.col < b.col
	})
	return out
}

func nameIn(name string, list []string) bool {
	for _, n := range list {
		if strings.EqualFold(n, name) {
			return true
		}
	}
	return false
}

func names(wb *grid.Workbook) func(string) bool {
	set := map[string]bool{}
	for _, n := range wb.Names {
		set[strings.ToUpper(n.Name)] = true
	}
	return func(s string) bool { return set[strings.ToUpper(s)] }
}

func ref(row, col int) string { return grid.CellName(row, col) }

// uncertain groups #VALUE! results of the sheets calculator, which rejects
// number-like text that Excel converts.
const uncertain = "#VALUE?"

var volatile = map[string]bool{"NOW": true, "TODAY": true, "RAND": true, "RANDBETWEEN": true, "RANDARRAY": true, "OFFSET": true, "INDIRECT": true}

// cells checks each cell on its own: error values and formula problems.
func cells(wb *grid.Workbook, s *grid.Sheet, isName func(string) bool) []Finding {
	type group struct {
		cells    []string
		row, col int
	}
	errs := map[string]*group{}    // error code → cells
	unknown := map[string]*group{} // function → cells
	noSheet := map[string]*group{} // sheet named and not there → cells
	var refErr, external, vol group
	volFns := map[string]bool{}
	add := func(g *group, r, c int) {
		if len(g.cells) == 0 {
			g.row, g.col = r, c
		}
		g.cells = append(g.cells, ref(r, c))
	}
	s.Each(s.Used(), func(r, c int, raw *grid.Cell) {
		if raw.Formula != "" {
			f := raw.Formula
			if strings.Contains(f, "#REF!") {
				add(&refErr, r, c)
				return // its error value says nothing more
			}
			if gone := missingSheets(wb, f); len(gone) > 0 {
				for _, n := range gone {
					for said := range noSheet {
						if strings.EqualFold(said, n) {
							n = said
						}
					}
					if noSheet[n] == nil {
						noSheet[n] = &group{}
					}
					add(noSheet[n], r, c)
				}
				return
			}
			for _, fn := range formula.UnknownFunctions(f, isName) {
				if unknown[fn] == nil {
					unknown[fn] = &group{}
				}
				add(unknown[fn], r, c)
			}
			if externalRef.MatchString(f) {
				add(&external, r, c)
			}
			for _, fn := range formula.Calls(f) {
				if volatile[fn] {
					add(&vol, r, c)
					volFns[fn] = true
					break
				}
			}
		}
		v := wb.Value(s, r, c)
		if v != nil && v.Kind == grid.Error && !v.Pending {
			if raw.Formula != "" && len(formula.UnknownFunctions(raw.Formula, isName)) > 0 {
				return // reported as unknown-function
			}
			key := v.Text
			if v.Computed && v.Text == "#VALUE!" {
				key = uncertain // Excel converts number-like text that the calculator rejects
			}
			if errs[key] == nil {
				errs[key] = &group{}
			}
			add(errs[key], r, c)
		}
	})
	var out []Finding
	for _, code := range slices.Sorted(maps.Keys(errs)) {
		g := errs[code]
		verb := map[bool]string{true: "shows", false: "show"}[len(g.cells) == 1]
		if code == uncertain {
			out = append(out, Finding{Rule: "error-value", Severity: Warning, Sheet: s.Name, Cells: g.cells, row: g.row, col: g.col,
				Message: fmt.Sprintf("%s %s #VALUE! as computed by sheets; Excel may accept the inputs, but check for text where a number belongs", countOf(len(g.cells), "cell"), verb)})
			continue
		}
		out = append(out, Finding{Rule: "error-value", Severity: Error, Sheet: s.Name, Cells: g.cells, row: g.row, col: g.col,
			Message: fmt.Sprintf("%s %s %s", countOf(len(g.cells), "cell"), verb, code)})
	}
	if len(refErr.cells) > 0 {
		out = append(out, Finding{Rule: "broken-reference", Severity: Error, Sheet: s.Name, Cells: refErr.cells, row: refErr.row, col: refErr.col,
			Message: fmt.Sprintf("%s refer to deleted cells (#REF!)", countOf(len(refErr.cells), "formula"))})
	}
	for _, n := range slices.Sorted(maps.Keys(noSheet)) {
		g := noSheet[n]
		out = append(out, Finding{Rule: "missing-sheet", Severity: Error, Sheet: s.Name, Cells: g.cells, row: g.row, col: g.col,
			Message: fmt.Sprintf("%s %s", countOf(len(g.cells), "formula")+map[bool]string{true: " refers", false: " refer"}[len(g.cells) == 1], notThere(wb, n))})
	}
	for _, fn := range slices.Sorted(maps.Keys(unknown)) {
		g := unknown[fn]
		out = append(out, Finding{Rule: "unknown-function", Severity: Error, Sheet: s.Name, Cells: g.cells, row: g.row, col: g.col,
			Message: fmt.Sprintf("%s is not an Excel function (#NAME? in Excel)", fn)})
	}
	if len(external.cells) > 0 {
		out = append(out, Finding{Rule: "external-link", Severity: Note, Sheet: s.Name, Cells: external.cells, row: external.row, col: external.col,
			Message: fmt.Sprintf("%s refer to other workbooks; their values only update when those files are available", countOf(len(external.cells), "formula"))})
	}
	if len(vol.cells) > 0 {
		var fns []string
		for fn := range volFns {
			fns = append(fns, fn)
		}
		sort.Strings(fns)
		out = append(out, Finding{Rule: "volatile-function", Severity: Note, Sheet: s.Name, Cells: vol.cells, row: vol.row, col: vol.col,
			Message: fmt.Sprintf("%s use %s, which recalculate on every change", countOf(len(vol.cells), "formula"), strings.Join(fns, ", "))})
	}
	return out
}

// externalRef matches a reference into another workbook: [1]Sheet!A1 or
// '[book.xlsx]Sheet'!A1, but not a structured reference (Table1[Col]).
var externalRef = regexp.MustCompile(`\[[^\]]*\][^!+\-*/,()&=<>^\s"\[\]]*!`)

// table checks a table's columns.
func table(wb *grid.Workbook, s *grid.Sheet, reg analyze.Region) []Finding {
	var out []Finding
	cols := analyze.Profile(wb, s, reg)

	// Duplicate headers, once: not again for the sections continuing the
	// table.
	seen := map[string][]string{}
	var order []string
	for _, c := range cols {
		if reg.Continues > 0 {
			break
		}
		key := strings.ToLower(strings.TrimSpace(c.Header))
		if key == "" {
			continue
		}
		if seen[key] == nil {
			order = append(order, key)
		}
		seen[key] = append(seen[key], ref(reg.HeaderRow, c.Col))
	}
	for _, key := range order {
		if refs := seen[key]; len(refs) > 1 {
			r, c, _ := grid.ParseCell(refs[0])
			out = append(out, Finding{Rule: "duplicate-header", Severity: Warning, Sheet: s.Name, Cells: refs, row: r, col: c,
				Message: fmt.Sprintf("header %q appears %d times; lookups and queries cannot tell the columns apart", analyze.Label(wb, s, r, c), len(refs))})
		}
	}

	// Merged cells in the data.
	for _, m := range s.Merges {
		if !m.Intersect(reg.Body).Empty() {
			out = append(out, Finding{Rule: "merged-in-table", Severity: Warning, Sheet: s.Name, Cells: []string{m.String()}, row: m.R1, col: m.C1,
				Message: "merged cells inside the table's data; sorting and filtering will fail or scramble rows"})
		}
	}

	for _, c := range cols {
		out = append(out, columnFormulas(wb, s, reg, c)...)
		out = append(out, columnValues(wb, s, reg, c)...)
	}
	out = append(out, totals(s, reg)...)
	return out
}

// columnFormulas finds cells that break the dominant formula of a column.
func columnFormulas(wb *grid.Workbook, s *grid.Sheet, reg analyze.Region, c analyze.Column) []Finding {
	type pat struct {
		display string
		n       int
		text    string // one formula of the pattern, and its row
		row     int
	}
	pats := map[string]*pat{}
	formulas := 0
	for r := reg.Body.R1; r <= reg.Body.R2; r++ {
		cell := s.At(r, c.Col)
		if cell == nil || cell.Formula == "" {
			continue
		}
		formulas++
		key, disp := formula.Pattern(cell.Formula, r, c.Col)
		if pats[key] == nil {
			_, disp = formula.Pattern(engine.Shown(wb, s, r, c.Col), r, c.Col)
			pats[key] = &pat{display: disp, text: cell.Formula, row: r}
		}
		pats[key].n++
	}
	if formulas < 3 {
		return nil
	}
	var domKey string
	var dom *pat
	for k, p := range pats {
		if dom == nil || p.n > dom.n || p.n == dom.n && k < domKey {
			domKey, dom = k, p
		}
	}
	filled := 0
	for r := reg.Body.R1; r <= reg.Body.R2; r++ {
		if cell := s.At(r, c.Col); cell != nil && !cell.IsEmpty() {
			filled++
		}
	}
	// A pattern is established when most of the column follows it.
	if dom.n*2 <= filled || dom.n < 3 {
		return nil
	}
	var out []Finding
	var missing []string
	for r := reg.Body.R1; r <= reg.Body.R2; r++ {
		cell := s.At(r, c.Col)
		if cell == nil || cell.IsEmpty() {
			// Inside an Excel table a single value is data, not a section heading.
			inTable := s.TableAt(grid.Range{R1: r, C1: c.Col, R2: r, C2: c.Col}) != nil
			if (inTable || valuesIn(s, reg.Range, r) > 1) && readsData(s, formula.Shift(dom.text, r-dom.row, 0), r, c.Col) {
				missing = append(missing, ref(r, c.Col))
			}
			continue
		}
		if cell.Formula == "" {
			if r == reg.Body.R1 && strings.Contains(dom.display, "{r-1}") {
				continue // the opening value of a running total
			}
			v := grid.Display(cell, grid.Format{}, false)
			out = append(out, Finding{Rule: "inconsistent-formula", Severity: Warning, Sheet: s.Name, Cells: []string{ref(r, c.Col)}, row: r, col: c.Col,
				Message: fmt.Sprintf("typed-in %s where the column computes =%s", quoteValue(v), dom.display)})
			continue
		}
		if key, _ := formula.Pattern(cell.Formula, r, c.Col); key != domKey {
			out = append(out, Finding{Rule: "inconsistent-formula", Severity: Warning, Sheet: s.Name, Cells: []string{ref(r, c.Col)}, row: r, col: c.Col,
				Message: fmt.Sprintf("=%s breaks the column pattern =%s", engine.Shown(wb, s, r, c.Col), dom.display)})
		}
	}
	// Formulas missing from a few rows; a column computing for some rows
	// only (a top ten beside the data) is left be.
	if len(missing) > 0 && len(missing) < dom.n {
		r, _, _ := grid.ParseCell(missing[0])
		out = append(out, Finding{Rule: "missing-formula", Severity: Warning, Sheet: s.Name, Cells: missing, row: r, col: c.Col,
			Message: fmt.Sprintf("%s empty in rows that have data, where the column computes =%s", countOf(len(missing), "cell"), dom.display) + "; fill them with sheets set"})
	}
	return out
}

// valuesIn counts the values in row r of a block; a label alone heads a
// section.
func valuesIn(s *grid.Sheet, block grid.Range, r int) int {
	n := 0
	s.Each(grid.Range{R1: r, C1: block.C1, R2: r, C2: block.C2}, func(_, _ int, c *grid.Cell) {
		if !c.IsEmpty() {
			n++
		}
	})
	return n
}

// readsData tells whether a formula written in row r would read values of
// that row: what it would compute from is there.
func readsData(s *grid.Sheet, f string, r, col int) bool {
	cols := formula.SameRowColumns(f, r)
	for _, c := range append(cols, formula.SameRowTableColumns(f, s, r, col)...) {
		if cell := s.At(r, c); c != col && cell != nil && !cell.IsEmpty() {
			return true
		}
	}
	return false
}

// indent reports whether the spaces of a label are indentation: leading
// spaces in the first column of a report laid out in sections, which
// indents the lines under each heading.
func indent(text string, sections, first bool) bool {
	return sections && first && strings.TrimRight(text, " ") == text
}

func quoteValue(v string) string {
	if _, err := fmt.Sscanf(v, "%g", new(float64)); err == nil {
		return v
	}
	return fmt.Sprintf("%q", grid.Truncate(v, 30))
}

// asNumbers is how numbers stored as text become numbers: in cells formatted
// as text, what is written stays one.
func asNumbers(wb *grid.Workbook, s *grid.Sheet, row, col int) string {
	if c := s.Get(row, col); wb.FormatOf(&c).Kind == grid.TextFmt {
		return "their cells are formatted as text: give them a number format with sheets style, then rewrite them with sheets set"
	}
	return "rewrite them with sheets set"
}

// columnValues checks the values of a column: numbers stored as text,
// text among numbers, stray spaces.
func columnValues(wb *grid.Workbook, s *grid.Sheet, reg analyze.Region, c analyze.Column) []Finding {
	sections := reg.Heading > 0 || reg.Continues > 0
	var asText, otherText, spaced []string
	var firstText, firstOther, firstSpace int
	numbers := 0
	for r := reg.Body.R1; r <= reg.Body.R2; r++ {
		cell := wb.Value(s, r, c.Col)
		if cell == nil || cell.Pending {
			continue
		}
		switch cell.Kind {
		case grid.Number:
			numbers++
		case grid.Text:
			if cell.Text != strings.TrimSpace(cell.Text) && strings.TrimSpace(cell.Text) != "" && !indent(cell.Text, sections, c.Col == reg.Range.C1) {
				if len(spaced) == 0 {
					firstSpace = r
				}
				spaced = append(spaced, ref(r, c.Col))
			}
			if cell.Formula != "" {
				continue
			}
			if v := input.Parse(strings.TrimSpace(cell.Text), false); v.Kind == grid.Number && !(wb.Date1904 && v.Before1904()) {
				if len(asText) == 0 {
					firstText = r
				}
				asText = append(asText, ref(r, c.Col))
			} else if strings.TrimSpace(cell.Text) != "" {
				if len(otherText) == 0 {
					firstOther = r
				}
				otherText = append(otherText, ref(r, c.Col))
			}
		}
	}
	var out []Finding
	label := c.Header
	if label == "" {
		label = grid.ColName(c.Col)
	}
	// Numbers stored as text matter in a column that is otherwise numbers.
	if len(asText) > 0 && numbers >= len(asText) {
		out = append(out, Finding{Rule: "number-as-text", Severity: Warning, Sheet: s.Name, Cells: asText, row: firstText, col: c.Col,
			Message: fmt.Sprintf("%s in %s %s stored as text; SUM and sorting ignore them (%s)", countOf(len(asText), "value"), label, map[bool]string{true: "is a number", false: "are numbers"}[len(asText) == 1], asNumbers(wb, s, firstText, c.Col))})
	}
	if len(otherText) > 0 && numbers > 0 && numbers >= 4*len(otherText) {
		v := s.Get(firstOther, c.Col).Text
		out = append(out, Finding{Rule: "mixed-types", Severity: Note, Sheet: s.Name, Cells: otherText, row: firstOther, col: c.Col,
			Message: fmt.Sprintf("%s holds text in %s (like %q) among numbers; calculations skip them", label, countOf(len(otherText), "cell"), grid.Truncate(v, 20))})
	}
	if len(spaced) > 0 {
		out = append(out, Finding{Rule: "stray-whitespace", Severity: Note, Sheet: s.Name, Cells: spaced, row: firstSpace, col: c.Col,
			Message: fmt.Sprintf("%s in %s %s leading or trailing spaces; lookups and grouping treat them as different values", countOf(len(spaced), "value"), label, map[bool]string{true: "has", false: "have"}[len(spaced) == 1])})
	}
	return out
}

// totals checks that total row formulas cover the whole table.
func totals(s *grid.Sheet, reg analyze.Region) []Finding {
	if reg.TotalRow == 0 {
		return nil
	}
	var out []Finding
	for col := reg.Range.C1; col <= reg.Range.C2; col++ {
		cell := s.At(reg.TotalRow, col)
		if cell == nil || cell.Formula == "" {
			continue
		}
		for _, r := range formula.Refs(cell.Formula) {
			if r.Sheet != "" && !strings.EqualFold(r.Sheet, s.Name) {
				continue
			}
			rg := r.Range
			if rg.C1 != col || rg.C2 != col || rg.Rows() < 2 || rg.R2 == grid.MaxRows {
				continue // not a run down this column
			}
			if rg.R1 > reg.Body.R2 || rg.R2 < reg.Body.R1 {
				continue
			}
			var missing []string
			if rg.R1 > reg.Body.R1 {
				missing = append(missing, rowSpan(reg.Body.R1, rg.R1-1))
			}
			if rg.R2 < reg.Body.R2 {
				missing = append(missing, rowSpan(rg.R2+1, reg.Body.R2))
			}
			if len(missing) == 0 {
				continue
			}
			body := grid.Range{R1: reg.Body.R1, C1: col, R2: reg.Body.R2, C2: col}
			out = append(out, Finding{Rule: "total-range", Severity: Warning, Sheet: s.Name, Cells: []string{ref(reg.TotalRow, col)}, row: reg.TotalRow, col: col,
				Message: fmt.Sprintf("total =%s covers %s but the column's data runs %s: %s left out", formula.ShowAt(cell.Formula), rg, body, strings.Join(missing, " and "))})
		}
	}
	return out
}

func rowSpan(a, b int) string {
	if a == b {
		return fmt.Sprintf("row %d", a)
	}
	return fmt.Sprintf("rows %d-%d", a, b)
}

// constants finds the same number typed into many formulas.
func constants(s *grid.Sheet) []Finding {
	skip := map[float64]bool{0: true, 1: true, 2: true, 3: true, 4: true, 10: true, 12: true, 24: true, 60: true, 100: true, 365: true, 1000: true, 0.5: true}
	type use struct {
		cells    []string
		row, col int
	}
	uses := map[float64]*use{}
	var order []float64 // as the sheet reads: one cell may type several
	s.Each(s.Used(), func(r, c int, cell *grid.Cell) {
		if cell.Formula == "" {
			return
		}
		seen := map[float64]bool{}
		for _, n := range formula.Numbers(cell.Formula) {
			if skip[math.Abs(n)] || seen[n] {
				continue
			}
			seen[n] = true
			if uses[n] == nil {
				uses[n] = &use{row: r, col: c}
				order = append(order, n)
			}
			uses[n].cells = append(uses[n].cells, ref(r, c))
		}
	})
	var out []Finding
	for _, n := range order {
		u := uses[n]
		// A filled-down column repeats its constant by design; count the
		// columns it appears in.
		cols := map[string]bool{}
		for _, a := range u.cells {
			_, c, _ := grid.ParseCell(a)
			cols[grid.ColName(c)] = true
		}
		if len(cols) < 2 && len(u.cells) < 10 {
			continue
		}
		if len(u.cells) < 3 {
			continue
		}
		out = append(out, Finding{Rule: "repeated-constant", Severity: Note, Sheet: s.Name, Cells: u.cells, row: u.row, col: u.col,
			Message: fmt.Sprintf("%s is typed into %d formulas; put it in a cell and refer to that, so it is visible and changes in one place", grid.FormatNumber(n), len(u.cells))})
	}
	return out
}

func countOf(n int, word string) string {
	if n == 1 {
		return "1 " + word
	}
	return fmt.Sprintf("%d %ss", n, word)
}

// missingSheets are the sheets a formula names that the workbook does not have.
func missingSheets(wb *grid.Workbook, f string) []string {
	return slices.DeleteFunc(formula.SheetsNamed(f), func(n string) bool { return wb.Sheet(n) != nil })
}

// ruleSheets finds the conditional formats and validations that name a sheet there is none of:
// one finding for each kind and name on a sheet.
func ruleSheets(wb *grid.Workbook, rules []grid.RuleFormula, only func(*grid.Sheet) bool) []Finding {
	var out []Finding
	at := map[[3]string]int{}
	for _, r := range rules {
		if s := wb.Sheet(r.Sheet); s == nil || !only(s) {
			continue
		}
		for _, gone := range missingSheets(wb, r.Formula) {
			k := [3]string{r.Sheet, r.Kind, strings.ToLower(gone)}
			i, ok := at[k]
			if !ok {
				i = len(out)
				at[k] = i
				out = append(out, Finding{Rule: "missing-sheet", Severity: Error, Sheet: r.Sheet, row: math.MaxInt,
					Message: fmt.Sprintf("a %s refers %s", r.Kind, notThere(wb, gone))})
			}
			for _, c := range strings.Fields(r.Where) {
				if !slices.Contains(out[i].Cells, c) {
					out[i].Cells = append(out[i].Cells, c)
				}
			}
		}
	}
	return out
}

// notThere says of a sheet that the workbook does not have it, and which it has of nearly
// that name.
func notThere(wb *grid.Workbook, name string) string {
	out := "to sheet " + grid.QuoteSheet(name) + ", which the workbook does not have (#REF! in Excel)"
	if near := grid.Nearest(name, wb.SheetNames()); near != "" {
		out += ": did you mean " + grid.QuoteSheet(near) + "?"
	}
	return out
}
