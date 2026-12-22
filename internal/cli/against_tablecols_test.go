package cli

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// A column added to an Excel table or removed from it moves the cells of the
// table's rows alone; what reaches out of them stays as written, and reads
// other cells (review 1 of the sheets-edits run, M3).

// tableColsBook writes a workbook with the Excel table T in S!B4:E9 (Item,
// Units, Price, Note; its last row a totals row, with total), cells beside it
// (G4:H9), and, with around, above it (D2, H2) and below it (D12, H12). The
// sheet Sum reads them: B1 cells within the table's rows, B2 more rows than
// it, B3 a whole column, B4 a name over more rows, B5 a name within them, B6
// and B7 the table by name, B8 cells beside it, B9 (over B2) what follows.
func tableColsBook(t *testing.T, path string, total, around bool) string {
	t.Helper()
	f := excelize.NewFile()
	must := func(err error) {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
	}
	must(f.SetSheetName("Sheet1", "S"))
	_, err := f.NewSheet("Sum")
	must(err)
	set := func(sheet, cell string, v any) {
		t.Helper()
		if s, ok := v.(string); ok && strings.HasPrefix(s, "=") {
			must(f.SetCellFormula(sheet, cell, s[1:]))
			return
		}
		must(f.SetCellValue(sheet, cell, v))
	}
	for i, row := range [][]any{{"Item", "Units", "Price", "Note", nil, "Rate", "Twice"}, {"a", 1, 10, "n1", nil, 100, "=G5*2"}, {"b", 2, 20, "n2", nil, 200, "=G6*2"},
		{"c", 3, 30, "n3", nil, 300, "=G7*2"}, {"d", 4, 40, "n4", nil, 400, "=G8*2"}, {"e", 5, 50, "n5", nil, 500, "=G9*2"}} {
		for k, v := range row {
			if v != nil {
				cell, _ := excelize.CoordinatesToCellName(k+2, i+4)
				set("S", cell, v)
			}
		}
	}
	if total {
		for cell, v := range map[string]any{"B9": "Total", "C9": 10, "D9": 100, "E9": ""} {
			set("S", cell, v)
		}
	}
	must(f.AddTable("S", &excelize.Table{Range: "B4:E9", Name: "T"}))
	if around {
		for cell, v := range map[string]any{"D2": 7, "H2": 8, "D12": 9000, "H12": "below"} {
			set("S", cell, v)
		}
	}
	must(f.SetDefinedName(&excelize.DefinedName{Name: "Long", RefersTo: "S!$D$3:$D$20"}))
	must(f.SetDefinedName(&excelize.DefinedName{Name: "In", RefersTo: "S!$D$5:$D$8"}))
	for cell, v := range map[string]any{"B1": "=SUM(S!D5:D8)", "B2": "=SUM(S!D3:D20)", "B3": "=SUM(S!D:D)", "B4": "=SUM(Long)", "B5": "=SUM(In)",
		"B6": "=SUM(T[Units])", "B7": "=SUM(T[Price])", "B8": "=SUM(S!G5:G9)", "B9": "=B2+1"} {
		set("Sum", cell, v)
	}
	must(f.SaveAs(path))
	must(f.Close())
	if total {
		rewritePart(t, path, "xl/tables/table1.xml", func(b []byte) []byte {
			return regexp.MustCompile(`<table `).ReplaceAll(b, []byte(`<table totalsRowCount="1" `))
		})
	}
	if out, code := runCLI("", "check", path, "--fix"); code != 0 {
		t.Fatalf("exit %d: %s", code, out)
	}
	return path
}

// rewritePart rewrites a part of a workbook.
func rewritePart(t *testing.T, path, part string, rewrite func([]byte) []byte) {
	t.Helper()
	data := mustRead(t, path)
	z, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var buf bytes.Buffer
	w := zip.NewWriter(&buf)
	found := false
	for _, f := range z.File {
		r, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		b, err := io.ReadAll(r)
		if err != nil {
			t.Fatal(err)
		}
		if f.Name == part {
			b, found = rewrite(b), true
		}
		o, err := w.Create(f.Name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := o.Write(b); err != nil {
			t.Fatal(err)
		}
	}
	if err := w.Close(); err != nil {
		t.Fatal(err)
	}
	if !found {
		t.Fatalf("%s has no %s", path, part)
	}
	if err := os.WriteFile(path, buf.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}
}

func structureOf(r causesResult) string {
	var out []string
	for _, e := range r.Structure {
		out = append(out, e.Change+": "+e.Where)
	}
	return strings.Join(out, "\n")
}

func TestAgainstTableColumns(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	for _, layout := range []struct {
		name          string
		total, around bool
	}{{"alone", false, false}, {"with a totals row", true, false}, {"with cells above and below", false, true}, {"with both", true, true}} {
		before := tableColsBook(t, filepath.Join(dir, "b.xlsx"), layout.total, layout.around)
		for _, c := range []struct {
			name  string
			cmds  [][]string
			want  string // the structure told
			moved string // the cells of Sum that move, each for the edit
		}{
			{"a column added within", [][]string{{"cols", "insert", "T[New]", "--before", "Price"}}, "table column added: T[New] (S!D4:D9)", "B2 B3 B4 B9"},
			{"filled with a formula", [][]string{{"cols", "insert", "T[New]", "=[@Units]*2", "--before", "Price"}}, "table column added: T[New] (S!D4:D9)", "B2 B3 B4 B9"},
			{"the first column added", [][]string{{"cols", "insert", "T[New]", "--before", "Item"}}, "table column added: T[New] (S!B4:B9)", "B2 B3 B4 B9"},
			{"the last column added", [][]string{{"cols", "insert", "T[New]"}}, "table column added: T[New] (S!F4:F9)", ""},
			{"a column removed", [][]string{{"cols", "delete", "T[Units]"}}, "table column removed: T[Units] (S!C4:C9 in " + before + ")", "B2 B3 B4 B6 B9"},
			{"the column read removed", [][]string{{"cols", "delete", "T[Price]"}}, "table column removed: T[Price] (S!D4:D9 in " + before + ")", "B1 B2 B3 B4 B5 B7 B9"},
			{"the first column removed", [][]string{{"cols", "delete", "T[Item]"}}, "table column removed: T[Item] (S!B4:B9 in " + before + ")", "B2 B3 B4 B9"},
			{"the last column removed", [][]string{{"cols", "delete", "T[Note]"}}, "table column removed: T[Note] (S!E4:E9 in " + before + ")", ""},
		} {
			name := layout.name + ": " + c.name
			if c.name == "the last column removed" && !layout.around {
				// No cell above or below the table, and no reference reading past
				// its rows from there on: a whole sheet column removed gives the
				// same file.
				c.want += ", or the whole sheet column: nothing above or below the table tells"
			}
			after := edited(t, before, filepath.Join(dir, "a.xlsx"), c.cmds...)
			r, _ := against(t, after, before) // #REF! in the new version fails the check
			s := r.Summary
			if s.Inputs+s.Formulas+s.Flagged+s.Unexplained+s.FeaturesLost+s.FeaturesChanged+s.Unknown+s.MovedRows != 0 {
				t.Errorf("%s: %+v\nchanged %+v\nunexplained %+v\nunknown %+v", name, s, r.Changed, r.Unexplained, r.Unknown)
			}
			if got := structureOf(r); got != c.want {
				t.Errorf("%s: structure\n%s\nwant\n%s", name, got, c.want)
			}
			label, _, _ := strings.Cut(c.want, ", or the")
			var moved []string
			for _, m := range r.Moved {
				moved = append(moved, strings.TrimPrefix(m.Cell, "Sum!"))
				if m.Cause != label {
					t.Errorf("%s: %s moved for %q, want %q", name, m.Cell, m.Cause, label)
				}
			}
			if got := strings.Join(moved, " "); got != c.moved {
				t.Errorf("%s: moved %q, want %q", name, got, c.moved)
			}
		}
	}
}

// told runs check --against and sums up what it tells: the formulas flagged
// with what Excel writes (the cells unknown, the names not right), the values
// moved, and the structure.
func toldOf(t *testing.T, after, before string) (causesResult, string) {
	t.Helper()
	r, _ := against(t, after, before)
	var out []string
	for _, c := range r.Changed {
		_, want, _ := strings.Cut(c.Flag, "Excel writes ")
		out = append(out, strings.TrimSpace(c.Kind+" "+c.Cell+" "+want))
	}
	for _, u := range r.Unknown {
		out = append(out, "unknown "+u.Cell)
	}
	for _, m := range r.Unexplained {
		out = append(out, "unexplained "+m.Cell)
	}
	for _, f := range r.FeaturesLost {
		out = append(out, "lost "+f.Kind+" "+f.Where)
	}
	for _, e := range r.Structure {
		w, _, _ := strings.Cut(e.Where, " (")
		w, _, _ = strings.Cut(w, " in /")
		w, _, _ = strings.Cut(w, ":")
		w, _, _ = strings.Cut(w, " is right")
		if strings.Contains(e.Where, "nothing above or below the table tells") {
			w += "?"
		}
		out = append(out, e.Change+" "+w)
	}
	return r, strings.Join(out, "; ")
}

// Beside the edit: a reference that did not follow and should have, and one
// that followed and should not have, are mistakes still; a whole sheet column
// through the table is one; what the files do not tell is unknown.
func TestAgainstTableColumnsBeside(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	insert := []string{"cols", "insert", "T[New]", "--before", "Price"}
	for _, c := range []struct {
		name   string
		around bool
		cmds   [][]string
		want   string
	}{
		{"a formula and a name left as they were", true, [][]string{insert, {"set", "Sum!B1", "=SUM(S!D5:D8)", "Sum!B8", "=SUM(S!G5:G9)"}, {"name", "S!D5:D8", "In"}},
			"formula Sum!B1 =SUM(S!E5:E8); formula Sum!B8 =SUM(S!H5:H9); table column added T[New]; name not rewritten In = S!$D$5"},
		{"the same, with nothing around", false, [][]string{insert, {"set", "Sum!B1", "=SUM(S!D5:D8)"}}, "formula Sum!B1 =SUM(S!E5:E8); table column added T[New]"},
		{"left as it was, a column removed", true, [][]string{{"cols", "delete", "T[Units]"}, {"set", "Sum!B1", "=SUM(S!D5:D8)"}}, "formula Sum!B1 =SUM(S!C5:C8); table column removed T[Units]"},
		{"left as it was, its column removed", true, [][]string{{"cols", "delete", "T[Price]"}, {"set", "Sum!B1", "=SUM(S!D5:D8)"}}, "formula Sum!B1 =SUM(S!#REF!); table column removed T[Price]"},
		{"followed as if a whole column", true, [][]string{insert, {"set", "Sum!B2", "=SUM(S!E3:E20)"}}, "formula Sum!B2 =SUM(S!D3:D20); table column added T[New]"},

		{"a whole column added", true, [][]string{{"cols", "insert", "S!D"}}, "column added S!D"},
		{"a whole column added, nothing around", false, [][]string{{"cols", "insert", "S!D"}}, "column added S!D"},
		{"a whole column added, one left as it was", true, [][]string{{"cols", "insert", "S!D"}, {"set", "Sum!B2", "=SUM(S!D3:D20)"}}, "formula Sum!B2 =SUM(S!E3:E20); column added S!D"},

		// Nothing above or below the table, and the references disagree.
		{"references that disagree", false, [][]string{insert, {"set", "Sum!B2", "=SUM(S!E3:E20)"}}, "unknown Sum!B2; unknown Sum!B3; table column added T[New]?; name perhaps not right Long = S!$D$3"},
		{"a whole column, one left as it was", false, [][]string{{"cols", "insert", "S!D"}, {"set", "Sum!B2", "=SUM(S!D3:D20)"}}, "unknown Sum!B2; unknown Sum!B3; table column added T[Column1]?; name perhaps not right Long = S!$E$3"},
		// A script that moved the cells and rewrote nothing.
		{"nothing rewritten", false, [][]string{insert, {"set", "S!I5", "=G5*2", "S!I6", "=G6*2", "S!I7", "=G7*2", "S!I8", "=G8*2", "S!I9", "=G9*2", "Sum!B1", "=SUM(S!D5:D8)", "Sum!B8", "=SUM(S!G5:G9)"}, {"name", "S!D5:D8", "In"}},
			"formula S!I5 =H5*2; formula S!I6 =H6*2; formula S!I7 =H7*2; formula S!I8 =H8*2; formula S!I9 =H9*2; formula Sum!B1 =SUM(S!E5:E8); formula Sum!B8 =SUM(S!H5:H9); " +
				"unknown Sum!B2; unknown Sum!B3; table column added T[New]?; name perhaps not right Long = S!$D$3; name not rewritten In = S!$D$5"},

		// The table takes in a column typed next to it: no cell moves.
		{"typed next to the table", true, [][]string{{"set", "S!F4", "New", "S!F5", "3"}}, "input S!F4; input S!F5"},
		// With other edits.
		{"several columns", true, [][]string{insert, {"cols", "insert", "T[Two]"}, {"cols", "delete", "T[Item]"}}, "table column removed T[Item]; table column added T[New]; table column added T[Two]"},
		{"a row added and an input", true, [][]string{insert, {"rows", "insert", "S!7"}, {"set", "S!C5", "44"}}, "input S!C5; row added S!7; table column added T[New]"},
		{"a row removed", true, [][]string{insert, {"rows", "delete", "S!7"}}, "row removed S!7; table column added T[New]"},
		{"a row above and a column left", true, [][]string{insert, {"rows", "insert", "S!2"}, {"cols", "insert", "S!A"}}, "row added S!2; column added S!B; table column added T[New]"},
		{"a column left, nothing around", false, [][]string{{"cols", "insert", "S!A"}, insert}, "column added S!B; table column added T[New]"},
		{"the sheet renamed", true, [][]string{{"sheet", "rename", "S", "Data"}, insert}, "sheet renamed S → Data; table column added T[New]"},
		{"the sheet renamed, nothing around", false, [][]string{{"sheet", "rename", "S", "Data"}, insert}, "sheet renamed S → Data; table column added T[New]"},
		{"sorted", true, [][]string{{"cols", "insert", "T[New]"}, {"sort", "S!B4:F9", "Units:desc"}}, "table column added T[New]"},
	} {
		before := tableColsBook(t, filepath.Join(dir, "b.xlsx"), false, c.around)
		r, got := toldOf(t, edited(t, before, filepath.Join(dir, "a.xlsx"), c.cmds...), before)
		if got != c.want {
			t.Errorf("%s:\n%s\nwant\n%s", c.name, got, c.want)
		}
		for _, u := range r.Unknown {
			if !strings.Contains(u.Why, "Excel would write =SUM(S!") {
				t.Errorf("%s: %s: %s", c.name, u.Cell, u.Why)
			}
		}
	}
}

// The first repro: totals below the table, longer than it, whole columns and a
// name, on a sheet with a cell beside the table.
func TestAgainstTableColumnTotals(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := edited(t, filepath.Join("..", "xlsx", "testdata", "review.xlsx"), filepath.Join(dir, "b.xlsx"), []string{"set", "Side!H1", "x"})
	after := edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"cols", "insert", "Side_T[New]"})
	r, got := toldOf(t, after, before)
	if got != "table column added Side_T[New]" {
		t.Error(got)
	}
	want := "table column added: Side_T[New] (Side!C1:C5)"
	if m := causes(r); len(m) != 3 || m["Side!B9"] != want || m["Side!B10"] != want || m["Side!B11"] != want {
		t.Errorf("%+v", r.Moved)
	}
	// Removed again: as it was. Read the other way round, a column removed.
	if r, got := toldOf(t, before, after); got != "table column removed Side_T[New]" || len(r.Moved) != 3 {
		t.Errorf("%s, moved %+v", got, r.Moved)
	}
}

// A total stored as it was, by a program that does not calculate, is out of
// date, not unmoved; one stored wrong did not move for the edit.
func TestAgainstTableColumnStored(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := tableColsBook(t, filepath.Join(dir, "b.xlsx"), false, true)
	for _, c := range []struct{ stored, want string }{
		{"9150", "unknown Sum!B2; table column added T[New]"},
		{"123", "unexplained Sum!B2; table column added T[New]"},
	} {
		after := edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"cols", "insert", "T[New]", "--before", "Price"})
		rewritePart(t, after, "xl/worksheets/sheet2.xml", func(b []byte) []byte {
			b = regexp.MustCompile(`(<c r="B2"[^>]*><f>[^<]*</f><v>)9000`).ReplaceAll(b, []byte("${1}"+c.stored))
			if !bytes.Contains(b, []byte("<v>"+c.stored+"</v>")) {
				t.Fatalf("%s", b)
			}
			return b
		})
		// Stored for good: not to be calculated again on opening.
		rewritePart(t, after, "xl/workbook.xml", func(b []byte) []byte {
			return regexp.MustCompile(` fullCalcOnLoad="[^"]*"`).ReplaceAll(b, nil)
		})
		if _, got := toldOf(t, after, before); got != c.want {
			t.Errorf("stored %s: %s, want %s", c.stored, got, c.want)
		}
	}
}

// Rules, charts and formulas that say where they stand follow the cells.
func TestAgainstTableColumnFeatures(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := tableColsBook(t, filepath.Join(dir, "b.xlsx"), false, true)
	f, err := excelize.OpenFile(before)
	if err != nil {
		t.Fatal(err)
	}
	style, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	if err != nil {
		t.Fatal(err)
	}
	dv := excelize.NewDataValidation(true)
	dv.SetSqref("D5:D9")
	if err := dv.SetRange(0, "$H$5", excelize.DataValidationTypeWhole, excelize.DataValidationOperatorBetween); err != nil {
		t.Fatal(err)
	}
	for _, err := range []error{
		f.AddDataValidation("S", dv),
		f.SetConditionalFormat("S", "D5:D9", []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: "D5>$G$5", Format: &style}}),
		f.SetConditionalFormat("S", "E3:E12", []excelize.ConditionalFormatOptions{{Type: "cell", Criteria: ">", Value: "6", Format: &style}}),
		f.AddChart("Sum", "F2", &excelize.Chart{Type: excelize.Col, Series: []excelize.ChartSeries{{Values: "S!$D$5:$D$9"}}}),
		f.SetCellFormula("S", "I5", "COLUMN()"),
		f.Save(), f.Close(),
	} {
		if err != nil {
			t.Fatal(err)
		}
	}
	before = edited(t, before, filepath.Join(dir, "b2.xlsx"), []string{"check", "--fix"})
	for _, c := range []struct {
		cmd  []string
		want string
	}{
		{[]string{"cols", "insert", "T[New]", "--before", "Price"}, "table column added T[New]"},
		{[]string{"cols", "delete", "T[Units]"}, "table column removed T[Units]"},
		// The rules on the column went with it, as with a sheet column removed.
		// The chart that drew it draws nothing.
		{[]string{"cols", "delete", "T[Price]"}, "lost validation S!D5:D9; lost conditional_format S!D5:D9; lost chart Sum!F2; table column removed T[Price]"},
	} {
		r, got := toldOf(t, edited(t, before, filepath.Join(dir, "a.xlsx"), c.cmd), before)
		if got != c.want || r.Summary.FeaturesChanged != 0 {
			t.Errorf("%v: %s, want %s (%+v)", c.cmd, got, c.want, r.FeaturesChanged)
		}
	}
}
