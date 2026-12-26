package cli

import (
	"fmt"
	"maps"
	"path/filepath"
	"reflect"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// The table of docs/what-follows.md is the rule: what becomes of each place
// that names a cell. Here it is held to the file format's schema, and to what
// the editors do.

var placeName = regexp.MustCompile("`([^`]+)`")

// placeRow is a row of the table.
type placeRow struct {
	becomes string
	keeps   bool     // left as it was when its cells are deleted
	held    []string // the tests its note says hold it
}

func placeTable(t *testing.T) map[string]placeRow {
	t.Helper()
	out := map[string]placeRow{}
	for _, l := range strings.Split(string(mustRead(t, filepath.Join("..", "..", "docs", "what-follows.md"))), "\n") {
		if !strings.HasPrefix(l, "| `") {
			continue
		}
		c := strings.Split(l, " | ")
		if len(c) != 4 {
			t.Fatalf("a row of four columns: %s", l)
		}
		row := placeRow{becomes: strings.TrimSpace(c[2]), keeps: regexp.MustCompile(`(?i)left as (it|they) w|keeps the`).MatchString(c[3])}
		for _, m := range regexp.MustCompile("`(Test\\w+)`").FindAllStringSubmatch(c[3], -1) {
			row.held = append(row.held, m[1])
		}
		switch row.becomes {
		case "reference", "with cells", "object", "by name", "remade":
		case "stays":
			if len(strings.Trim(c[3], " |")) == 0 {
				t.Errorf("%s stays: say why", c[0])
			}
		default:
			t.Errorf("%s becomes %q?", c[0], row.becomes)
		}
		for _, m := range placeName.FindAllStringSubmatch(c[0], -1) {
			if _, twice := out[m[1]]; twice {
				t.Errorf("%s is listed twice", m[1])
			}
			out[m[1]] = row
		}
	}
	return out
}

// Every place the format has is in the table.
func TestFollowTableWhole(t *testing.T) {
	table := placeTable(t)
	n := 0
	for _, l := range strings.Split(string(mustRead(t, filepath.Join("..", "xlsx", "testdata", "follow", "schema.txt"))), "\n") {
		if l == "" || strings.HasPrefix(l, "#") {
			continue
		}
		n++
		if _, ok := table[l]; !ok {
			t.Errorf("%s names a cell, and docs/what-follows.md does not say what becomes of it", l)
		}
	}
	if n < 90 {
		t.Errorf("only %d places read", n)
	}

	// And each is tried, or its row names the test that holds it.
	tried := map[string]bool{}
	for _, p := range placesOf(t, placesBook(t), placesSheets) {
		tried[p.key], tried[p.readsKey] = true, true
	}
	for _, p := range slices.Concat(rarePlaces, otherPlaces) {
		tried[p.key] = true
	}
	tests := testNames(t)
	for k, row := range table {
		if !tried[k] && len(row.held) == 0 {
			t.Errorf("%s: nothing tries it: add it to the places of follow_rare_test.go, or name in its row the test that holds it", k)
		}
		for _, h := range row.held {
			if !tests[h] {
				t.Errorf("%s: there is no %s", k, h)
			}
		}
	}
}

// testNames are the tests of sheets' packages.
func testNames(t *testing.T) map[string]bool {
	t.Helper()
	tests := map[string]bool{}
	files, _ := filepath.Glob(filepath.Join("..", "*", "*_test.go"))
	for _, f := range files {
		for _, m := range regexp.MustCompile(`(?m)^func (Test\w+)\(`).FindAllSubmatch(mustRead(t, f), -1) {
			tests[string(m[1])] = true
		}
	}
	return tests
}

var placesSheets = []string{"Data", "Other", "Fil", "P", "Led", "Tab"}

// placesBook is a workbook with every place Excel for Mac takes, as Excel
// saved it (scripts/oracle/follow.go).
func placesBook(t *testing.T) []byte {
	t.Helper()
	return mustRead(t, filepath.Join("..", "xlsx", "testdata", "follow", "more.xlsx"))
}

var whatIfTable = regexp.MustCompile(`<f t="dataTable"[^>]*/>`)

// streamed is a workbook as the streaming editor takes it: a what-if data
// table hands every edit of rows to the full one.
func streamed(t *testing.T, data []byte) []byte {
	t.Helper()
	parts, order := partsOf(t, data)
	parts["xl/worksheets/sheet1.xml"] = whatIfTable.ReplaceAllString(parts["xl/worksheets/sheet1.xml"], "")
	return zipOf(t, parts, order)
}

// didStream fails when the full editor made a file that is to test the
// streaming one: excelize writes true where Excel writes 1.
func didStream(t *testing.T, e followEdit, data []byte) {
	t.Helper()
	if parts, _ := partsOf(t, data); e.lines && !e.cols && strings.Contains(parts["xl/worksheets/sheet1.xml"], `="true"`) {
		t.Error("the streaming editor handed this edit over")
	}
}

var (
	cornersText = regexp.MustCompile(`^c(\d+),r(\d+)(?:,c(\d+),r(\d+))?$`)
	anchorLine  = regexp.MustCompile(`^anchor (\w+) ?(\w*) ("[^"]*") (.*)$`)
)

// cellPlace is something of a workbook that names a cell.
type cellPlace struct {
	home, key, value string
	// of is what of it is no place (a shape's name), and reads what a rule, a
	// link or a sparkline over the cells of value reads, by readsKey.
	of, readsKey, reads string
}

func (p cellPlace) String() string {
	s := strings.TrimSpace(p.home + ": " + p.key + " " + p.of + " = " + p.value)
	if p.readsKey != "" {
		s += " reads " + p.reads
	}
	return s
}

// placesOf reads the places of a workbook. The XML is read apart from sheets'
// own reading of it (scripts/oracle/excel).
func placesOf(t *testing.T, data []byte, homes []string) []cellPlace {
	t.Helper()
	lines, err := excel.Places(data)
	if err != nil {
		t.Fatal(err)
	}
	homes = append([]string{"(workbook)"}, homes...)
	slices.SortFunc(homes, func(a, b string) int { return len(b) - len(a) })
	var out []cellPlace
	reads, readsKey := "", "" // of the rule whose cells come next
	for _, l := range lines {
		i := slices.IndexFunc(homes, func(h string) bool { return strings.HasPrefix(l, h+" ") })
		if i < 0 {
			t.Fatalf("whose is %q?", l)
		}
		p := cellPlace{home: homes[i]}
		rest := l[len(p.home)+1:]
		if m := anchorLine.FindStringSubmatch(rest); m != nil {
			p.key, p.of, p.value = m[1], m[2]+" "+m[3], m[4]
			out = append(out, p)
			continue
		}
		w := strings.SplitN(rest, " ", 3)
		if w[0] == "name" {
			if !strings.HasPrefix(w[1], "_") { // less what is Excel's own and sheets'
				out = append(out, cellPlace{home: p.home, key: "definedName", of: w[1], value: w[2]})
			}
			continue
		}
		what := w[0] + " " + w[1]
		switch what {
		case "cfRule formula", "dataValidation formula1", "hyperlink location": // after its cells
			if w[2] != "" {
				last := &out[len(out)-1]
				last.readsKey, last.reads = strings.TrimSuffix(w[1], "1"), w[2]
				if w[1] == "location" {
					last.readsKey = "hyperlink@location"
				} else if w[1] == "formula1" {
					last.readsKey = "formula1"
				}
			}
			continue
		case "cfRule f", "formula1 f", "sparkline f": // before them
			readsKey, reads = map[string]string{"cfRule": "formula", "formula1": "formula1", "sparkline": "f"}[w[0]], w[2]
			continue
		case "conditionalFormatting sqref", "dataValidation sqref", "sparkline sqref":
			p.readsKey, p.reads = readsKey, reads
			readsKey, reads = "", ""
		}
		switch {
		case w[0] == "sparkline":
			p.key, p.of = "sqref", "sparkline"
		case w[1] == "f" || strings.HasPrefix(w[1], "Fmla") || strings.HasSuffix(w[1], "Formula"):
			p.key = w[1]
		default:
			p.key = w[0] + "@" + w[1]
		}
		p.value = w[2]
		if r, err := grid.ParseRange(p.value); err == nil && !strings.Contains(p.value, "$") {
			p.value = r.String() // B7:B7 is B7
		}
		out = append(out, p)
	}
	return out
}

// followEdit is one edit, and what it does to a reference and to cells.
type followEdit struct {
	name string
	cmd  []string // BOOK is the workbook
	// text gives a formula of a sheet as Excel leaves a cell's (home is the
	// sheet's name before); cells the same for the place something is on, and
	// is text when nil.
	text  func(f, home string) string
	cells func(ref, home string) string
	sheet string              // the sheet it is on
	cols  bool                // whole columns; lines: whole rows
	lines bool                // what is drawn moves
	names func(string) string // sheets' names
	gone  string              // a sheet deleted
	table string              // its table's range, given another
}

func followEdits() []followEdit {
	lines := func(cols bool, insert bool, from, to int) func(f, home string) string {
		return func(f, home string) string {
			if insert {
				return formula.InsertLines(f, home, "Data", cols, from, to)
			}
			return formula.DeleteLines(f, home, "Data", cols, from, to)
		}
	}
	block := func(from, to string, src grid.Range, dr, dc int) func(f, home string) string {
		return func(f, home string) string {
			return formula.MoveRefs(f, home, home, formula.Move{From: from, Src: src, To: to, DR: dr, DC: dc})
		}
	}
	rename := func(s string) string {
		if s == "Data" {
			return "Q1 '26"
		}
		return s
	}
	return []followEdit{
		{name: "rows insert", cmd: []string{"rows", "insert", "BOOK", "Data!3", "-n", "2"}, sheet: "Data", lines: true, text: lines(false, true, 3, 2)},
		{name: "rows insert among", cmd: []string{"rows", "insert", "BOOK", "Data!8"}, sheet: "Data", lines: true, text: lines(false, true, 8, 1)},
		{name: "rows delete", cmd: []string{"rows", "delete", "BOOK", "Data!7"}, sheet: "Data", lines: true, text: lines(false, false, 7, 7)},
		{name: "rows delete places", cmd: []string{"rows", "delete", "BOOK", "Data!5:6"}, sheet: "Data", lines: true, text: lines(false, false, 5, 6)},
		{name: "cols insert", cmd: []string{"cols", "insert", "BOOK", "Data!C"}, sheet: "Data", lines: true, cols: true, text: lines(true, true, 3, 1)},
		{name: "cols delete", cmd: []string{"cols", "delete", "BOOK", "Data!C"}, sheet: "Data", lines: true, cols: true, text: lines(true, false, 3, 3)},
		{name: "cols delete first", cmd: []string{"cols", "delete", "BOOK", "Data!A"}, sheet: "Data", lines: true, cols: true, text: lines(true, false, 1, 1)},
		{name: "table column insert", cmd: []string{"cols", "insert", "BOOK", "Tb[New]", "--before", "X"}, sheet: "Tab",
			text: func(f, home string) string { return formula.InsertCells(f, home, "Tab", 1, 10, 4, 1) }},
		{name: "table column delete", cmd: []string{"cols", "delete", "BOOK", "Tb[X]"}, sheet: "Tab",
			text: func(f, home string) string { return formula.DeleteCells(f, home, "Tab", 1, 10, 4, 4) }},
		{name: "table total", cmd: []string{"table", "total", "BOOK", "Tb"}, sheet: "Tab", table: "A1:D11",
			text: func(f, home string) string { return formula.InsertCellsDown(f, home, "Tab", 1, 4, 11, 1) }},
		{name: "table rows delete", cmd: []string{"script", "BOOK", "-e", "workbook.getTable('Tb').deleteRowsAt(5, 2)"}, sheet: "Tab",
			text: func(f, home string) string { return formula.DeleteCellsUp(f, home, "Tab", 1, 4, 7, 8) }},
		{name: "move", cmd: []string{"move", "BOOK", "Data!A6:D9", "Data!A30"}, sheet: "Data", text: block("Data", "Data", grid.Range{R1: 6, C1: 1, R2: 9, C2: 4}, 24, 0)},
		{name: "move one", cmd: []string{"move", "BOOK", "Data!C5", "Data!P5"}, sheet: "Data", text: block("Data", "Data", grid.Range{R1: 5, C1: 3, R2: 5, C2: 3}, 0, 13)},
		{name: "move to a sheet", cmd: []string{"move", "BOOK", "Data!C5", "Other!P5"}, sheet: "Data", text: block("Data", "Other", grid.Range{R1: 5, C1: 3, R2: 5, C2: 3}, 0, 13),
			cells: func(ref, _ string) string { return ref }}, // what is on the cell stays (see MoveRange)
		{name: "sheet rename", cmd: []string{"sheet", "rename", "BOOK", "Data", rename("Data")}, names: rename,
			text: func(f, _ string) string { return formula.RenameSheet(f, "Data", rename("Data")) }},
		{name: "sheet delete", cmd: []string{"sheet", "delete", "BOOK", "Data", "--force"}, gone: "Data",
			text: func(f, _ string) string { return formula.DropSheet(f, "Data") }},
		{name: "sheet move", cmd: []string{"sheet", "move", "BOOK", "Data", "--last"}},
		{name: "sheet hide", cmd: []string{"sheet", "hide", "BOOK", "Data"}},
		{name: "sheet add", cmd: []string{"sheet", "add", "BOOK", "New"}},
		{name: "sort", cmd: []string{"sort", "BOOK", "Data!A1:D4", "W:desc"}},
		{name: "set", cmd: []string{"set", "BOOK", "Data!C4", "7"}},
		{name: "view", cmd: []string{"view", "BOOK", "Data", "--freeze", "B2"}},
	}
}

// editKinds says, for each thing an editor can do, which of followEdits tries
// it, or why nothing has to follow it.
var editKinds = map[string]string{
	"InsertRows": "rows insert", "DeleteRows": "rows delete", "InsertCols": "cols insert", "DeleteCols": "cols delete",
	"AddTableColumn": "table column insert", "DeleteTableColumn": "table column delete",
	"InsertTableRows": "- TestExcelEdits", "DeleteTableRows": "table rows delete",
	"SetTotals": "table total", "ResizeTable": "- TestExcelEdits", "AddTable": "- TestFollowNothingMoved", "RemoveTable": "- TestFollowNothingMoved",
	"RenameTable": "- TestFollowNothingMoved", "SetTableStyle": "- TestFollowNothingMoved",
	"Group": "- TestFollowNothingMoved", "Ungroup": "- TestFollowNothingMoved", "Fold": "- TestFollowNothingMoved",
	"MoveRange": "move", "RenameSheet": "sheet rename", "DeleteSheet": "sheet delete", "MoveSheet": "sheet move", "SetVisible": "sheet hide", "AddSheet": "sheet add",
	"SortRange": "sort", "Set": "set", "View": "view", "Filter": "- TestFollowNothingMoved", "Fill": "- TestFollowNothingMoved",
	"CopySheet":   "- TestFollowCopiedSheet",
	"BringSheet":  "- TestBringEverySheet",
	"ExtendTable": "- TestFollowGrownTable",
	"RenameName":  "- TestFollowNameRenamed",
	"SetName":     "- TestFollowNothingMoved", "DeleteName": "- TestFollowNothingMoved",
	"SetLike": "- as Set", "EnsureSheet": "- as AddSheet",
	"Clear": "- TestFollowNothingMoved", "ClearRange": "- TestFollowNothingMoved", "CopyRange": "- TestFollowNothingMoved", "Replace": "- TestFollowNothingMoved",
	"SetNote": "- TestFollowNothingMoved", "SetLink": "- TestFollowNothingMoved", "Style": "- TestFollowNothingMoved",
	"Cond": "- TestFollowNothingMoved", "ClearCond": "- TestFollowNothingMoved", "Validate": "- TestFollowNothingMoved", "ClearValidation": "- TestFollowNothingMoved",
	"AddChart": "- TestFollowNothingMoved",
	"Unrecord": "- forgets the style sheets gave",
	"Workbook": "- reads", "Created": "- reads", "Evaluate": "- reads", "References": "- reads", "SheetList": "- reads", "Records": "- reads", "CondFormats": "- reads",
	"Validations": "- reads", "ViewOf": "- reads", "Spans": "- reads", "Looks": "- reads", "NameUses": "- reads", "Warnings": "- reads", "ReadsBeside": "- reads",
	"Save": "- writes the edits", "Close": "- ends the session",
}

// A new thing an editor can do is tried here, or shown to move nothing.
func TestFollowEveryEdit(t *testing.T) {
	names := map[string]bool{}
	for _, e := range followEdits() {
		names[e.name] = true
	}
	tests := testNames(t)
	reasons := []string{"- reads", "- as Set", "- as AddSheet", "- writes the edits", "- ends the session", "- forgets the style sheets gave"}
	ed := reflect.TypeFor[book.Editor]()
	for i := range ed.NumMethod() {
		m := ed.Method(i).Name
		how, ok := editKinds[m]
		switch {
		case !ok:
			t.Errorf("the editors can %s: add it to followEdits with what it does to a reference, or say in editKinds why no cell moves", m)
		case !strings.HasPrefix(how, "- ") && !names[how]:
			t.Errorf("%s: no edit called %q", m, how)
		case strings.HasPrefix(how, "- Test") && !tests[how[2:]]:
			t.Errorf("%s: there is no %s", m, how[2:])
		case strings.HasPrefix(how, "- ") && !strings.HasPrefix(how, "- Test") && !slices.Contains(reasons, how):
			t.Errorf("%s: %q is no reason: try it, in followEdits or in a test named here", m, how)
		}
	}
}

// An edit that moves no cell leaves every place there was as it was.
func TestFollowNothingMoved(t *testing.T) {
	src := streamed(t, placesBook(t))
	was := placesOf(t, src, placesSheets)
	for _, cmds := range [][][]string{
		{{"set", "BOOK", "Data!Z50", "abc"}, {"copy", "BOOK", "Data!Z50", "Data!Z52"}, {"replace", "BOOK", "abc", "abd", "Data!Z50:Z52"},
			{"clear", "BOOK", "Data!Z50"}, {"clear", "BOOK", "Data!Z52", "--all"}},
		{{"name", "BOOK", "Data!Z50", "Far"}, {"name", "BOOK", "Far", "--delete"}},
		{{"note", "BOOK", "Data!Z50", "a note"}, {"link", "BOOK", "Data!Z51", "https://example.com"}, {"style", "BOOK", "Data!Z50", "bold"}},
		{{"cond", "BOOK", "Data!Z50:Z52", "> 5", "bold"}, {"cond", "BOOK", "Data!Z50:Z52", "--clear"}},
		{{"validate", "BOOK", "Data!Z50:Z52", "list", "a,b"}, {"validate", "BOOK", "Data!Z50:Z52", "--clear"}},
		{{"set", "BOOK", "Data!Z50", "N", "Data!Z51", "1", "Data!Z52", "2"}, {"fill", "BOOK", "Data!Z51:Z52", "--count", "6"},
			{"table", "add", "BOOK", "Data!Z50:Z56", "Late"}, {"filter", "BOOK", "Late", "N > 2"}, {"filter", "BOOK", "Late", "--clear"},
			{"table", "remove", "BOOK", "Late"}, {"clear", "BOOK", "Data!Z50:Z56", "--all"}},
		{{"chart", "add", "BOOK", "Data!A1:D4", "--at", "Data!Z50"}, {"chart", "delete", "BOOK", "Data!Z50"}},
		{{"table", "add", "BOOK", "Data!Z50:AA52", "Late"}, {"table", "rename", "BOOK", "Late", "Later"}, {"table", "style", "BOOK", "Later", "none"},
			{"table", "remove", "BOOK", "Later"}, {"clear", "BOOK", "Data!Z50:AA52", "--all"}},
		{{"rows", "group", "BOOK", "Data!50:52", "--fold"}, {"rows", "unfold", "BOOK", "Data!50:52"}, {"rows", "ungroup", "BOOK", "Data!50:52"}},
	} {
		for _, mode := range []string{"always", "never"} {
			t.Run(cmds[0][0]+"/"+mode, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", mode)
				t.Setenv("SHEETS_UNDO", "off")
				file := filepath.Join(t.TempDir(), "b.xlsx")
				writeText(t, file, string(src))
				for _, c := range cmds {
					c = slices.Clone(c)
					c[slices.Index(c, "BOOK")] = file
					if said, code := runCLI("", c...); code != 0 {
						t.Fatalf("%s: %s", c, said)
					}
					left := map[string]int{}
					for _, p := range placesOf(t, mustRead(t, file), placesSheets) {
						left[p.String()]++
					}
					for _, p := range was {
						if left[p.String()]--; left[p.String()] < 0 {
							t.Errorf("%s: lost or changed: %s", c[0], p)
						}
					}
				}
			})
		}
	}
}

// want is what a place says after an edit; false when it is gone.
func (e followEdit) want(table map[string]placeRow, p cellPlace) (cellPlace, bool) {
	if e.text == nil {
		return p, true
	}
	if e.gone != "" && p.home == e.gone {
		return p, false
	}
	if e.table != "" && p.home == e.sheet && p.key == "table@ref" {
		p.value = e.table
		return p, true
	}
	row, was, cells := table[p.key], p.home, e.cells
	if e.names != nil {
		p.home = e.names(p.home)
	}
	if cells == nil {
		cells = e.text
	}
	switch row.becomes {
	case "reference":
		if row.keeps { // no way to write #REF!
			if now := cells(p.value, "Data"); !strings.Contains(now, "#REF!") {
				p.value = now
			}
		} else {
			p.value = e.reference(p.value, was)
		}
		return p, true
	case "by name":
		if e.names != nil && strings.HasSuffix(p.key, "@sheet") {
			p.value = e.names(p.value)
		}
		if i, j := strings.Index(p.value, "]"), strings.LastIndex(p.value, "!"); e.names != nil && p.key == "pivotSource" {
			p.value = p.value[:i+1] + e.names(p.value[i+1:j]) + p.value[j:]
		}
		return p, true
	case "object":
		return e.object(p, was)
	case "stays", "remade":
		return p, true
	}
	home := was
	switch p.key {
	case "worksheetSource@ref", "rangeSet@ref":
		home = "Data"
	case "brk@id":
		return e.pageBreak(p, home)
	case "columnFilter@colId", "sortRule@colId":
		return e.columnOf(p, grid.Range{R1: 5, C1: 1, R2: 9, C2: 4})
	case "filterColumn@colId":
		return p, true // that sheet is not edited here (see TestFollowAsExcel)
	}
	var now []string
	first := grid.Range{}
	for _, r := range strings.Fields(p.value) {
		if to := cells(r, home); !strings.Contains(to, "#REF!") {
			now = append(now, to)
			if first.R1 == 0 {
				first = e.firstLeft(r, home, cells)
			}
		}
	}
	if len(now) == 0 {
		return p, row.keeps
	}
	of, err := grid.ParseRange(strings.Fields(p.value)[0])
	p.value = strings.Join(now, " ")
	if r, err := grid.ParseRange(p.value); err == nil {
		p.value = r.String()
	}
	if p.readsKey == "" || table[p.readsKey].becomes != "reference" && p.readsKey != "f" {
		return p, true
	}
	// What a rule reads is told from its first cell.
	if err == nil {
		p.reads = formula.Shift(p.reads, first.R1-of.R1, first.C1-of.C1)
	}
	p.reads = e.reference(p.reads, was)
	if p.readsKey == "f" && strings.Contains(p.reads, "#REF!") {
		p.readsKey, p.reads = "", "" // a sparkline of cells deleted keeps its place and draws nothing
	}
	return p, true
}

// columnOf is where a column of a range on Data goes, counted from the range's
// first; false when it is gone.
func (e followEdit) columnOf(p cellPlace, in grid.Range) (cellPlace, bool) {
	if !e.lines || !e.cols {
		return p, true
	}
	n, _ := strconv.Atoi(p.value)
	at, err := grid.ParseRange(e.text(grid.CellName(in.R1, in.C1+n), "Data"))
	if err != nil {
		return p, false
	}
	now, err := grid.ParseRange(e.text(in.String(), "Data"))
	if err != nil {
		return p, false
	}
	p.value = strconv.Itoa(at.C1 - now.C1)
	return p, true
}

// firstLeft is the first cell of a range that an edit leaves, as it was.
func (e followEdit) firstLeft(ref, home string, cells func(ref, home string) string) grid.Range {
	r, _ := grid.ParseRange(ref)
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			if !strings.Contains(cells(grid.CellName(row, col), home), "#REF!") {
				return grid.Range{R1: row, C1: col, R2: row, C2: col}
			}
		}
	}
	return r
}

// pageBreak is where a page break goes: with the line after it.
func (e followEdit) pageBreak(p cellPlace, home string) (cellPlace, bool) {
	n, _ := strconv.Atoi(p.value)
	// Data's are after row 5 and after column B.
	if home != e.sheet || !e.lines || e.cols != (n == 2) {
		return p, true
	}
	cell := grid.CellName(n+1, 1)
	if e.cols {
		cell = grid.CellName(1, n+1)
	}
	now, err := grid.ParseRange(e.text(cell, home))
	if err != nil {
		return p, false
	}
	if e.cols {
		p.value = strconv.Itoa(now.C1 - 1)
	} else {
		p.value = strconv.Itoa(now.R1 - 1)
	}
	return p, true
}

func (e followEdit) reference(f, home string) string {
	lead := ""
	if strings.HasPrefix(f, "=") {
		lead, f = "=", f[1:]
	}
	return lead + e.text(f, home)
}

// object is where something drawn stands: each corner where its cell went.
func (e followEdit) object(p cellPlace, home string) (cellPlace, bool) {
	m := cornersText.FindStringSubmatch(p.value)
	if m == nil || home != e.sheet || !e.lines || strings.HasPrefix(p.of, "absolute") {
		return p, true
	}
	n := make([]int, 4)
	for i := range n {
		n[i], _ = strconv.Atoi(m[i+1])
	}
	line := func(cell int) (int, bool) { // 0-based, along the edit
		ref := fmt.Sprintf("A%d", cell+1)
		if e.cols {
			ref = grid.CellName(1, cell+1)
		}
		now := e.text(ref, home)
		if strings.Contains(now, "#REF!") {
			return 0, false
		}
		r, err := grid.ParseRange(now)
		if err != nil {
			return 0, false
		}
		if e.cols {
			return r.C1 - 1, true
		}
		return r.R1 - 1, true
	}
	// first is the line that took a deleted one's place.
	first := func(cell int) (int, bool) {
		if now, ok := line(cell); ok {
			return now, true
		}
		for c := cell + 1; c < cell+100; c++ {
			if now, ok := line(c); ok {
				return now, false
			}
		}
		return cell, false
	}
	at := 1
	if e.cols {
		at = 0
	}
	from, in := first(n[at])
	if p.key == "oneCellAnchor" {
		n[at] = from
		p.value = fmt.Sprintf("c%d,r%d", n[0], n[1])
		return p, true
	}
	to, out := first(n[at+2])
	if !in && !out && from == to {
		return p, false
	}
	n[at], n[at+2] = from, to
	p.value = fmt.Sprintf("c%d,r%d,c%d,r%d", n[0], n[1], n[2], n[3])
	return p, true
}

// Every place does what its row of the table says, after every kind of edit,
// in both editors.
func TestFollowPlaces(t *testing.T) {
	followPlaces(t, placesBook(t))
}

// So do those of a file that spells its namespaces otherwise: openpyxl's
// drawings and charts have no prefix, and a file may use any.
func TestFollowPlacesRespelled(t *testing.T) {
	followPlaces(t, respelled(t, placesBook(t)))
}

// Nor does it matter that a quoted value holds a bare >, which XML allows, or
// that a comment holds a tag.
func TestFollowPlacesBareTags(t *testing.T) {
	parts, order := partsOf(t, respelled(t, placesBook(t)))
	tag, cells := regexp.MustCompile(`<([A-Za-z][\w:]*) `), regexp.MustCompile(`</sheetData>|<sheetData/>`)
	n := 0
	for name, s := range parts {
		if !strings.HasPrefix(name, "xl/") || !strings.HasSuffix(name, ".xml") || name == "xl/styles.xml" || name == "xl/sharedStrings.xml" {
			continue
		}
		at := strings.Index(s, "?>") + 2 // outside the cells
		if end := cells.FindStringIndex(s); end != nil {
			at = end[1]
			s = s[:at] + "<!-- <old> \"note -->" + s[at:]
			at += len("<!-- <old> \"note -->")
		}
		parts[name] = s[:at] + tag.ReplaceAllString(s[at:], `<$1 z="a > b" `)
		n++
	}
	if n < 10 {
		t.Fatalf("%d parts", n)
	}
	followPlaces(t, zipOf(t, parts, order))
}

func respelled(t *testing.T, data []byte) []byte {
	t.Helper()
	parts, order := partsOf(t, data)
	spell := func(part, was, now string) {
		s := parts[part]
		if !strings.Contains(s, "<"+was+":") {
			return
		}
		if now != "" {
			now += ":"
		}
		s = strings.ReplaceAll(strings.ReplaceAll(s, "<"+was+":", "<"+now), "</"+was+":", "</"+now)
		parts[part] = strings.ReplaceAll(s, "xmlns:"+was+"=", strings.TrimSuffix("xmlns:"+now, ":")+"=")
	}
	for name := range parts {
		switch {
		case strings.HasPrefix(name, "xl/drawings/drawing"):
			spell(name, "xdr", "")
			spell(name, "mc", "compat")
		case strings.HasPrefix(name, "xl/charts/chart"):
			spell(name, "c", "")
			spell(name, "c15", "late")
		case strings.HasPrefix(name, "xl/worksheets/sheet"):
			spell(name, "x14", "late")
			spell(name, "xm", "macro")
		}
	}
	if !strings.Contains(parts["xl/worksheets/sheet1.xml"], "<late:sparkline>") || !strings.Contains(parts["xl/drawings/drawing1.xml"], "<twoCellAnchor") {
		t.Fatal("nothing respelled")
	}
	return zipOf(t, parts, order)
}

func followPlaces(t *testing.T, data []byte) {
	table := placeTable(t)
	sheets := placesSheets
	books := map[string][]byte{"never": data, "always": streamed(t, data)}
	was := placesOf(t, data, sheets)
	places := map[string][]cellPlace{"never": was, "always": placesOf(t, books["always"], sheets)}
	for _, p := range was {
		for _, k := range []string{p.key, p.readsKey} {
			if _, ok := table[k]; !ok && k != "" {
				t.Fatalf("%s: %s is in no row of docs/what-follows.md", p, k)
			}
		}
	}
	t.Setenv("SHEETS_UNDO", "off")
	for _, e := range followEdits() {
		for _, ed := range []string{"always", "never"} {
			t.Run(e.name+"/"+ed, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", ed)
				p := filepath.Join(t.TempDir(), "book.xlsx")
				writeText(t, p, string(books[ed]))
				cmd := slices.Clone(e.cmd)
				cmd[slices.Index(cmd, "BOOK")] = p
				said, code := runCLI("", cmd...)
				if code != 0 {
					t.Fatal(said)
				}
				if ed == "always" {
					didStream(t, e, mustRead(t, p))
				}
				var want []cellPlace
				for _, w := range places[ed] {
					now, ok := e.want(table, w)
					if ok {
						want = append(want, now)
					}
					// Excel's mark for an input cell that was deleted.
					if n, input := strings.CutPrefix(w.key, "f@r"); input && ok && e.text != nil && strings.Contains(e.text(w.value, w.home), "#REF!") {
						want = append(want, cellPlace{home: now.home, key: "f@del" + n, value: "1"})
					}
				}
				homes := sheets
				if e.names != nil {
					homes = nil
					for _, s := range sheets {
						homes = append(homes, e.names(s))
					}
				}
				same(t, want, placesOf(t, mustRead(t, p), append(slices.Clone(homes), "New")), said)
			})
		}
	}
}

func same(t *testing.T, want, got []cellPlace, said string) {
	t.Helper()
	count := map[string]int{}
	for _, p := range want {
		count[p.String()]++
	}
	for _, p := range got {
		count[p.String()]--
	}
	bad := false
	for _, k := range slices.Sorted(maps.Keys(count)) {
		switch n := count[k]; {
		case n > 0:
			bad = true
			t.Errorf("missing  %s", k)
		case n < 0:
			bad = true
			t.Errorf("there is %s", k)
		}
	}
	if bad {
		t.Logf("said: %s", said)
	}
}
