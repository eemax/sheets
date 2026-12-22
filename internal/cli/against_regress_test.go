package cli

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// What report-causes' last audit found (f5.1 to f5.3): a row edited in place is
// no row removed, a structure change that moved a value is named beside the
// input nearest it, and a total weighted by position moves with a sort.

// regressBook writes a table into Data of a new workbook from tab-separated
// lines, then runs sheets commands on it (as edited does).
func regressBook(t *testing.T, dir, name, tsv string, cmds ...[]string) string {
	t.Helper()
	path := filepath.Join(dir, name)
	if out, code := runCLI(tsv, "write", path, "Data!A1"); code != 0 {
		t.Fatalf("write: exit %d: %s", code, out)
	}
	return edited(t, path, path, cmds...)
}

// regressTable is a table that ends its sheet, with no formula column.
const regressTable = "Region\tUnits\tPrice\nNorth\t5\t30\nSouth\t7\t20\nEast\t3\t50\nWest\t9\t10\nMid\t4\t25\n"

// changedOf maps each cell changed to its value before and now.
func changedOf(r causesResult) map[string][2]string {
	out := map[string][2]string{}
	for _, c := range r.Changed {
		out[c.Cell] = [2]string{c.Before, c.After}
	}
	return out
}

// The last row of a table edited in place, two of its cells cleared and the
// third set, with no row deleted, is its three cells changed, the two cleared
// named, no structure change and nothing flagged (f5.1): the formulas reading
// it, as they were, show that no row was removed. The same in a CSV file, where
// nothing reads the row: values changed, as their values tell.
func TestAgainstRegressLastRowEdited(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := regressBook(t, dir, "b.xlsx", regressTable,
		[]string{"set", "Summary!A1", "=SUM(Data!B2:B6)", "Summary!A2", "=COUNTA(Data!A2:A6)", "Summary!A3", "=Data!A6"})
	after := edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"clear", "Data!A6:C6"}, []string{"set", "Data!B6", "99"})
	r, code := against(t, after, before)
	want := map[string][2]string{"Data!A6": {`"Mid"`, ""}, "Data!B6": {"4", "99"}, "Data!C6": {"25", ""}}
	if s := r.Summary; s.Inputs != 3 || s.Formulas != 0 || s.Flagged != 0 || len(r.Structure) != 0 || code != 0 {
		t.Errorf("xlsx: exit %d, %+v, structure %+v, changed %+v", code, s, r.Structure, r.Changed)
	}
	if got := changedOf(r); len(got) != 3 || got["Data!A6"] != want["Data!A6"] || got["Data!B6"] != want["Data!B6"] || got["Data!C6"] != want["Data!C6"] {
		t.Errorf("xlsx: changed %+v", r.Changed)
	}
	if m := causes(r); m["Summary!A1"] != "input Data!B6" || m["Summary!A3"] != "input Data!A6" {
		t.Errorf("xlsx: causes %q", m)
	}
	// A CSV file whose last row Mid,4,25 became ,99,.
	b := filepath.Join(dir, "b.csv")
	a := filepath.Join(dir, "a.csv")
	writeText(t, b, "Region,Units,Price\nNorth,5,30\nSouth,7,20\nEast,3,50\nWest,9,10\nMid,4,25\n")
	writeText(t, a, "Region,Units,Price\nNorth,5,30\nSouth,7,20\nEast,3,50\nWest,9,10\n,99,\n")
	r, code = against(t, a, b)
	if s := r.Summary; s.Inputs != 3 || len(r.Structure) != 0 || code != 0 {
		t.Errorf("csv: exit %d, %+v, structure %+v, changed %+v", code, s, r.Structure, r.Changed)
	}
	if got := changedOf(r); len(got) != 3 || got["a!A6"] != want["Data!A6"] || got["a!B6"] != want["Data!B6"] || got["a!C6"] != want["Data!C6"] {
		t.Errorf("csv: changed %+v", r.Changed)
	}
	// The fuzz pool's openpyxl file, whose last row a defined name, an Excel
	// table and a total read, as they were: the row cleared, its formulas too,
	// and a cell set. Each of its nine cells changed (a formula of a column
	// cleared is flagged as such), no row removed, no name not rewritten.
	pool := filepath.Join(dir, "pool.xlsx")
	if err := os.WriteFile(pool, mustRead(t, filepath.Join("..", "fuzz", "testdata", "pool", "openpyxl-02.xlsx")), 0o644); err != nil {
		t.Fatal(err)
	}
	after = edited(t, pool, filepath.Join(dir, "a.xlsx"), []string{"clear", "Data!A7:P7"}, []string{"set", "Data!B7", "77"})
	r, _ = against(t, after, pool) // the exit code counts the file's own errors too
	if s := r.Summary; s.Inputs != 6 || s.Formulas != 3 || len(r.Structure) != 0 || changedOf(r)["Data!B7"] != [2]string{"40", "77"} {
		t.Errorf("pool file: %+v, structure %+v, changed %+v", s, r.Structure, r.Changed)
	}
}

// writeText writes a file for a test.
func writeText(t *testing.T, path, text string) {
	t.Helper()
	if err := os.WriteFile(path, []byte(text), 0o644); err != nil {
		t.Fatal(err)
	}
}

// The last row (or two) of a table deleted and a cell set in the row now at that
// index is still one row removed (two) and the cell typed in from empty, nothing
// flagged (report-causes f3.1), when what reads the rows was rewritten for the
// removal: a total over them, a defined name, an Excel table (the fuzz pool's
// openpyxl file has all three). Where nothing reads them, the rows deleted and
// the cells set are the same file as the row's cells cleared and typed over, and
// the values changed are what it tells: in a sheet nothing reads, in a CSV file,
// and after openpyxl's delete_rows, which rewrites no formula.
func TestAgainstRegressDeleteSetLast(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	plain := regressBook(t, dir, "plain.xlsx", regressTable)
	read := edited(t, plain, filepath.Join(dir, "b.xlsx"), []string{"set", "Summary!A1", "=SUM(Data!B2:B6)"})
	pool := filepath.Join(dir, "pool.xlsx")
	if err := os.WriteFile(pool, mustRead(t, filepath.Join("..", "fuzz", "testdata", "pool", "openpyxl-02.xlsx")), 0o644); err != nil {
		t.Fatal(err)
	}
	for _, c := range []struct {
		name, before, rows, cell, how string
		removed                       string // the structure told: "" for none
		inputs                        int
	}{
		{"a total reads it", read, "6", "Data!B6", "set", "row removed Data!6", 1},
		{"a total reads them", read, "5:6", "Data!B5", "set", "rows removed Data!5:6", 1},
		{"a name, a table and totals read it", pool, "7", "Data!C7", "set", "row removed Data!7", 1},
		{"a name, a table and totals read it, another program", pool, "7", "Data!C7", "program", "row removed Data!7", 1},
		{"nothing reads it", plain, "6", "Data!B6", "set", "", 3},
	} {
		after := edited(t, c.before, filepath.Join(dir, "a.xlsx"), []string{"rows", "delete", "Data!" + c.rows}, []string{c.how, c.cell, "77"})
		r, _ := against(t, after, c.before) // the exit code counts the pool file's own errors too
		var lines []string
		for _, e := range r.Structure {
			lines = append(lines, e.Change+" "+strings.SplitN(e.Where, " in ", 2)[0])
		}
		if s := r.Summary; s.Inputs != c.inputs || s.Formulas != 0 || s.Flagged != 0 || s.Unexplained != 0 || s.FeaturesLost != 0 ||
			c.removed == "" && len(lines) != 0 || c.removed != "" && (len(lines) != 1 || lines[0] != c.removed) {
			t.Errorf("%s: %+v, structure %q, changed %+v", c.name, s, lines, r.Changed)
		}
		if got := changedOf(r)[c.cell]; got[1] != "77" || c.inputs == 1 && got[0] != "" {
			t.Errorf("%s: %s %q", c.name, c.cell, got)
		}
	}
	// A CSV file whose last row was deleted and a value typed in its place.
	b, a := filepath.Join(dir, "b.csv"), filepath.Join(dir, "a.csv")
	writeText(t, b, "Region,Units,Price\nNorth,5,30\nSouth,7,20\nEast,3,50\nWest,9,10\nMid,4,25\n")
	writeText(t, a, "Region,Units,Price\nNorth,5,30\nSouth,7,20\nEast,3,50\nWest,9,10\n,77,\n")
	if r, code := against(t, a, b); r.Summary.Inputs != 3 || len(r.Structure) != 0 || code != 0 {
		t.Errorf("csv: exit %d, %+v, structure %+v", code, r.Summary, r.Structure)
	}
}

// A structure change that moved a value is named with the changed input
// nearest it, first (f5.2): a row inserted and typed in, and an input in the
// same column changed, are both the cause of the totals over the column and of
// a MAX only the row's value can make; a row holding less than the MAX is no
// cause of it. Rows removed and an input that reach a value at the same
// distance, and a column added and typed in, are named alike.
func TestAgainstRegressAddedWithInput(t *testing.T) {
	dir, before := causesFixture(t)
	both := "rows added: Data!4, input Data!B2"
	for _, c := range []struct {
		name  string
		value string // typed in the row added
		b2    string // Data!B2 set to (5 before)
		want  map[string]string
	}{
		{"a row holding the new MAX", "10", "6", map[string]string{"Summary!B6": both, "Summary!B2": both, "Data!B8": both,
			"Summary!B7": "input Data!B2", "Data!D2": "input Data!B2", "Summary!B3": "input Data!B2"}},
		{"a row holding less than the MAX", "1", "10", map[string]string{"Summary!B6": "input Data!B2", "Summary!B2": both, "Data!B8": both}},
	} {
		after := edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"rows", "insert", "Data!4"},
			[]string{"set", "Data!A4", "Zed", "Data!B4", c.value}, []string{"set", "Data!B2", c.b2})
		r, _ := against(t, after, before) // the exit code counts the file's own warnings too
		m := causes(r)
		for cell, want := range c.want {
			if m[cell] != want {
				t.Errorf("%s: %s: cause %q, want %q", c.name, cell, m[cell], want)
			}
		}
		if len(r.Unexplained) != 0 || r.Summary.Inputs != 1 || r.Summary.Flagged != 0 {
			t.Errorf("%s: %+v, unexplained %+v", c.name, r.Summary, r.Unexplained)
		}
	}
	// A row deleted and the tax rate changed: the tax and the net name both.
	after := edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"rows", "delete", "Data!3"}, []string{"set", "Summary!B1", "0.3"})
	r, code := against(t, after, before)
	m := causes(r)
	for _, cell := range []string{"Summary!B4", "Summary!B5"} {
		if !strings.HasPrefix(m[cell], "rows removed: Data!3 in ") || !strings.HasSuffix(m[cell], ", input Summary!B1") {
			t.Errorf("a row removed and the rate set: %s: cause %q", cell, m[cell])
		}
	}
	if code != 0 || len(r.Unexplained) != 0 {
		t.Errorf("a row removed and the rate set: exit %d, unexplained %+v", code, r.Unexplained)
	}
	// A column inserted inside what a total reads, a value typed in it, and an
	// input in the total's row changed.
	wide := edited(t, before, filepath.Join(dir, "w.xlsx"), []string{"set", "Summary!C1", "=SUM(Data!B2:D2)"}, []string{"check", "--fix"})
	after = edited(t, wide, filepath.Join(dir, "a.xlsx"), []string{"cols", "insert", "Data!C"}, []string{"set", "Data!C2", "100"}, []string{"set", "Data!B2", "6"})
	r, code = against(t, after, wide)
	if m := causes(r); m["Summary!C1"] != "columns added: Data!C, input Data!B2" || m["Summary!B2"] != "input Data!B2" {
		t.Errorf("a column added and an input set: Summary!C1 %q, Summary!B2 %q", m["Summary!C1"], m["Summary!B2"])
	}
	if code != 0 || len(r.Unexplained) != 0 {
		t.Errorf("a column added and an input set: exit %d, unexplained %+v", code, r.Unexplained)
	}
}

// A total that weighs the rows by position, with an array constant or a call
// beside the range in SUMPRODUCT, moves with a sort: the rows moved are its
// cause, not unexplained (f5.3). One over the range alone, or the range twice,
// did not move.
func TestAgainstRegressSortWeighted(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := regressBook(t, dir, "b.xlsx", "Region\tUnits\nNorth\t5\nSouth\t7\nEast\t3\nWest\t9\nMid\t4\n",
		[]string{"set", "Summary!A1", "=SUMPRODUCT(Data!B2:B6,{1;2;3;4;5})", "Summary!A2", "=SUMPRODUCT({1;2;3;4;5},Data!B2:B6)",
			"Summary!A3", "=SUMPRODUCT(Data!B2:B6,ROW(Data!B2:B6))", "Summary!A4", "=SUMPRODUCT(Data!B2:B6,Data!B2:B6)",
			"Summary!A5", "=SUM(Data!B2:B6)"},
		[]string{"check", "--fix"})
	after := edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"sort", "Data!A1:B6", "Units:desc"})
	r, code := against(t, after, before)
	m := causes(r)
	for _, c := range []string{"Summary!A1", "Summary!A2", "Summary!A3"} {
		if !strings.HasPrefix(m[c], "rows moved: Data!") {
			t.Errorf("%s: cause %q, want rows moved", c, m[c])
		}
	}
	for _, c := range []string{"Summary!A4", "Summary!A5"} {
		if cause, ok := m[c]; ok {
			t.Errorf("%s (a total over the rows as a set) moved: %q", c, cause)
		}
	}
	if code != 0 || len(r.Unexplained) != 0 {
		t.Errorf("exit %d, unexplained %+v", code, r.Unexplained)
	}
}

// A structure change is named beside the changed input whichever way the input
// moved the value by more, and beside a structure change of the other kind: the
// report's sum adds up (f0.1 of the last audit). Rows removed that took 7 off a
// total that an input raised by 45 are named with it, as with an input raised
// by 1; rows inserted and typed in that added 3 to a total an input lowered by
// 5, likewise; a row deleted and another inserted and typed in name both for the
// total they both moved, each the ones it alone moved. A MAX is named for the
// rows only when they held what it is (or was).
func TestAgainstRegressStructureAndInput(t *testing.T) {
	dir, before := causesFixture(t)
	for _, b2 := range []string{"6", "50"} {
		after := edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"rows", "delete", "Data!3"}, []string{"set", "Data!B2", b2})
		r, code := against(t, after, before)
		m := causes(r)
		want := "rows removed: Data!3 in " + before + ", input Data!B2"
		for _, cell := range []string{"Summary!B2", "Data!B6"} {
			if m[cell] != want {
				t.Errorf("a row removed, B2 set to %s: %s: cause %q, want %q", b2, cell, m[cell], want)
			}
		}
		if m["Summary!B6"] != "input Data!B2" && b2 == "50" {
			t.Errorf("a row removed, B2 set to 50: MAX: cause %q", m["Summary!B6"])
		}
		if code != 0 || len(r.Unexplained) != 0 {
			t.Errorf("a row removed, B2 set to %s: exit %d, unexplained %+v", b2, code, r.Unexplained)
		}
	}
	// The row that held the MAX deleted and an input below it set: the MAX fell
	// for the row, and the input is among what reaches it; with the input raised
	// above the MAX, the row made no difference to it.
	after := edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"rows", "delete", "Data!5"}, []string{"set", "Data!B2", "6"})
	r, _ := against(t, after, before)
	if m, want := causes(r)["Summary!B6"], "rows removed: Data!5 in "+before+", input Data!B2"; m != want {
		t.Errorf("the MAX's row removed, B2 set to 6: cause %q, want %q", m, want)
	}
	after = edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"rows", "delete", "Data!5"}, []string{"set", "Data!B2", "20"})
	r, _ = against(t, after, before)
	if m := causes(r)["Summary!B6"]; m != "input Data!B2" {
		t.Errorf("the MAX's row removed, B2 set to 20: cause %q, want input Data!B2", m)
	}
	// A row inserted and typed in, an input lowered by more than the row added.
	after = edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"rows", "insert", "Data!4"},
		[]string{"set", "Data!A4", "Zed", "Data!B4", "3"}, []string{"set", "Data!B2", "0"})
	r, code := against(t, after, before)
	m := causes(r)
	for _, cell := range []string{"Summary!B2", "Data!B8"} {
		if m[cell] != "rows added: Data!4, input Data!B2" {
			t.Errorf("a row added, B2 set to 0: %s: cause %q", cell, m[cell])
		}
	}
	if _, moved := m["Summary!B6"]; moved || code != 0 || len(r.Unexplained) != 0 {
		t.Errorf("a row added, B2 set to 0: the MAX (9 still) moved, cause %q, exit %d, unexplained %+v", m["Summary!B6"], code, r.Unexplained)
	}
	// A row deleted, another inserted and typed in, no input changed.
	after = edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"rows", "delete", "Data!3"}, []string{"rows", "insert", "Data!5"},
		[]string{"set", "Data!A5", "Zed", "Data!B5", "10", "Data!C5", "1"})
	r, code = against(t, after, before)
	m = causes(r)
	both := "rows removed: Data!3 in " + before + ", rows added: Data!5"
	for _, cell := range []string{"Summary!B2", "Data!B7"} {
		if m[cell] != both {
			t.Errorf("a row removed and one added: %s: cause %q, want %q", cell, m[cell], both)
		}
	}
	if want := "rows removed: Data!3 in " + before; m["Summary!B3"] != want || m["Data!D7"] != want {
		t.Errorf("a row removed and one added: revenue: causes %q, %q, want %q", m["Summary!B3"], m["Data!D7"], want)
	}
	if m["Summary!B6"] != "rows added: Data!5" || code != 0 || len(r.Unexplained) != 0 {
		t.Errorf("a row removed and one added: MAX cause %q, exit %d, unexplained %+v", m["Summary!B6"], code, r.Unexplained)
	}
}

// The last row (or two) of a table cleared with nothing typed in its place and
// no row deleted is its cells changed, the values cleared named, and no row
// removed (f0.2 of the last audit): the formulas reading it, as they were,
// show that no row was removed, and what they read moved for the cells cleared.
// A row deleted, for the formulas Excel rewrote, is still one row removed; a
// row nothing reads, the same file whichever it was, stays one removed.
func TestAgainstRegressLastRowCleared(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := regressBook(t, dir, "b.xlsx", regressTable,
		[]string{"set", "Summary!A1", "=SUM(Data!B2:B6)", "Summary!A2", "=COUNTA(Data!A2:A6)"})
	after := edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"clear", "Data!A6:C6"})
	r, code := against(t, after, before)
	want := map[string][2]string{"Data!A6": {`"Mid"`, ""}, "Data!B6": {"4", ""}, "Data!C6": {"25", ""}}
	if s := r.Summary; s.Inputs != 3 || s.Formulas != 0 || s.Flagged != 0 || len(r.Structure) != 0 || len(r.Unexplained) != 0 || code != 0 {
		t.Errorf("cleared: exit %d, %+v, structure %+v, unexplained %+v", code, s, r.Structure, r.Unexplained)
	}
	if got := changedOf(r); len(got) != 3 || got["Data!A6"] != want["Data!A6"] || got["Data!B6"] != want["Data!B6"] || got["Data!C6"] != want["Data!C6"] {
		t.Errorf("cleared: changed %+v", r.Changed)
	}
	if m := causes(r); m["Summary!A1"] != "input Data!B6" || m["Summary!A2"] != "input Data!A6" {
		t.Errorf("cleared: causes %q", m)
	}
	// The last two rows cleared and a cell of the first set.
	after = edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"clear", "Data!A5:C6"}, []string{"set", "Data!B2", "50"})
	r, code = against(t, after, before)
	if s := r.Summary; s.Inputs != 7 || s.Flagged != 0 || len(r.Structure) != 0 || len(r.Unexplained) != 0 || code != 0 {
		t.Errorf("two rows cleared and a cell set: exit %d, %+v, structure %+v, unexplained %+v", code, s, r.Structure, r.Unexplained)
	}
	if m := causes(r); m["Summary!A1"] != "input Data!B2, input Data!B5, input Data!B6" {
		t.Errorf("two rows cleared and a cell set: causes %q", m)
	}
	// The row deleted, which Excel rewrote the totals for: one row removed.
	after = edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"rows", "delete", "Data!6"})
	r, code = against(t, after, before)
	if s := r.Summary; s.Inputs != 0 || s.Flagged != 0 || len(r.Structure) != 1 || r.Structure[0].Change != "row removed" || len(r.Unexplained) != 0 || code != 0 {
		t.Errorf("deleted: exit %d, %+v, structure %+v", code, s, r.Structure)
	}
	if m := causes(r); !strings.HasPrefix(m["Summary!A1"], "rows removed: Data!6") {
		t.Errorf("deleted: causes %q", m)
	}
	// A sheet nothing reads: cleared or deleted cannot be told.
	bare := regressBook(t, dir, "bare.xlsx", regressTable)
	after = edited(t, bare, filepath.Join(dir, "a.xlsx"), []string{"clear", "Data!A6:C6"})
	r, code = against(t, after, bare)
	if s := r.Summary; s.Inputs != 0 || len(r.Structure) != 1 || r.Structure[0].Change != "row removed" || code != 0 {
		t.Errorf("nothing reads it: exit %d, %+v, structure %+v", code, s, r.Structure)
	}
	// The fuzz pool's openpyxl file, whose last row a defined name, an Excel
	// table and a total read, as they were: the row cleared, and no more.
	pool := filepath.Join(dir, "pool.xlsx")
	if err := os.WriteFile(pool, mustRead(t, filepath.Join("..", "fuzz", "testdata", "pool", "openpyxl-02.xlsx")), 0o644); err != nil {
		t.Fatal(err)
	}
	after = edited(t, pool, filepath.Join(dir, "a.xlsx"), []string{"clear", "Data!A7:P7"})
	r, _ = against(t, after, pool) // the exit code counts the file's own errors too
	if s := r.Summary; s.Inputs != 6 || s.Formulas != 3 || len(r.Structure) != 0 || changedOf(r)["Data!B7"] != [2]string{"40", ""} {
		t.Errorf("pool file: %+v, structure %+v, changed %+v", s, r.Structure, r.Changed)
	}
}

// A total over formulas that read a row inserted and typed in (a grand total
// over SUMIFs per region, a SUM of it, a MAX of two of them) moved with the
// row, through them: it names the row, not unexplained (f1.1 of the last
// audit, a regression against 2050463); with an input changed too, both. An
// empty row inserted, and a total over a column of formulas an input moved
// that do not read the row, still name only the input.
func TestAgainstRegressTotalOverReaders(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := regressBook(t, dir, "b.xlsx", "Region\tUnits\nNorth\t5\nSouth\t7\nEast\t3\nWest\t9\nNorth\t4\n",
		[]string{"set", "Summary!A1", "Region", "Summary!A2", "North", "Summary!A3", "South", "Summary!A4", "East", "Summary!A5", "West", "Summary!A6", "Total"},
		[]string{"set", "Summary!B2", "=SUMIF(Data!$A$2:$A$6,A2,Data!$B$2:$B$6)", "Summary!B3", "=SUMIF(Data!$A$2:$A$6,A3,Data!$B$2:$B$6)",
			"Summary!B4", "=SUMIF(Data!$A$2:$A$6,A4,Data!$B$2:$B$6)", "Summary!B5", "=SUMIF(Data!$A$2:$A$6,A5,Data!$B$2:$B$6)",
			"Summary!B6", "=SUM(B2:B5)", "Summary!D1", "=SUM(Summary!B6)", "Summary!D2", "=MAX(Summary!B3,Summary!B4)"},
		[]string{"check", "--fix"})
	for _, c := range []struct {
		name  string
		edits [][]string
		want  map[string]string
	}{
		{"a row added", [][]string{{"set", "Data!A4", "East", "Data!B4", "10"}},
			map[string]string{"Summary!B4": "rows added: Data!4", "Summary!B6": "rows added: Data!4", "Summary!D1": "rows added: Data!4", "Summary!D2": "rows added: Data!4"}},
		{"a row added and an input set", [][]string{{"set", "Data!A4", "East", "Data!B4", "10"}, {"set", "Data!B2", "6"}},
			map[string]string{"Summary!B4": "rows added: Data!4, input Data!B2", "Summary!B6": "rows added: Data!4, input Data!B2", "Summary!D1": "rows added: Data!4, input Data!B2"}},
	} {
		after := edited(t, before, filepath.Join(dir, "a.xlsx"), append([][]string{{"rows", "insert", "Data!4"}}, c.edits...)...)
		r, code := against(t, after, before)
		m := causes(r)
		for cell, want := range c.want {
			if m[cell] != want {
				t.Errorf("%s: %s: cause %q, want %q", c.name, cell, m[cell], want)
			}
		}
		if code != 0 || len(r.Unexplained) != 0 {
			t.Errorf("%s: exit %d, unexplained %+v", c.name, code, r.Unexplained)
		}
	}
	// A column of formulas an input moved, none reading the empty row inserted,
	// and a total over them: the row held nothing, and moved none of them.
	cols := regressBook(t, dir, "c.xlsx", "Units\tRate\n5\t2\n7\n3\n9\n4\n",
		[]string{"set", "Data!C2", "=A2*$B$2", "Data!C3", "=A3*$B$2", "Data!C4", "=A4*$B$2", "Data!C5", "=A5*$B$2", "Data!C6", "=A6*$B$2",
			"Summary!A1", "=SUM(Data!C2:C6)"},
		[]string{"check", "--fix"})
	after := edited(t, cols, filepath.Join(dir, "a.xlsx"), []string{"rows", "insert", "Data!4"}, []string{"set", "Data!B2", "3"})
	r, code := against(t, after, cols)
	if m := causes(r); m["Summary!A1"] != "input Data!B2" || code != 0 || len(r.Unexplained) != 0 {
		t.Errorf("an empty row and a rate set: cause %q, exit %d, unexplained %+v", m["Summary!A1"], code, r.Unexplained)
	}
}

// A chart's series show whether the last row of a table was removed or cleared,
// as a formula, a name or a table do (f1.2 of the last audit): with only a
// chart reading the rows, the last row cleared is its cells changed, the values
// cleared named, no row removed; the last two cleared, likewise; the last row
// deleted (the chart's series rewritten for it) and a cell set in its place is
// one row removed and the cell typed in.
func TestAgainstRegressChartReads(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := regressBook(t, dir, "b.xlsx", regressTable, []string{"chart", "add", "Data", "--x", "Region", "--y", "Units", "--at", "Data!F2"})
	for _, c := range []struct {
		name    string
		edits   [][]string
		inputs  int
		removed string // the structure told: "" for none
		cell    string
		was     string // the cell's value before
	}{
		{"the last row cleared", [][]string{{"clear", "Data!A6:C6"}}, 3, "", "Data!A6", `"Mid"`},
		{"the last two rows cleared", [][]string{{"clear", "Data!A5:C6"}}, 6, "", "Data!B5", "9"},
		{"the last row deleted and a cell set", [][]string{{"rows", "delete", "Data!6"}, {"set", "Data!B6", "77"}}, 1, "row removed", "Data!B6", ""},
	} {
		after := edited(t, before, filepath.Join(dir, "a.xlsx"), c.edits...)
		r, code := against(t, after, before)
		var got []string
		for _, e := range r.Structure {
			got = append(got, e.Change)
		}
		if s := r.Summary; s.Inputs != c.inputs || s.Flagged != 0 || s.FeaturesLost != 0 || code != 0 ||
			c.removed == "" && len(got) != 0 || c.removed != "" && (len(got) != 1 || got[0] != c.removed) {
			t.Errorf("%s: exit %d, %+v, structure %q", c.name, code, s, got)
		}
		if v, ok := changedOf(r)[c.cell]; !ok || v[0] != c.was {
			t.Errorf("%s: %s changed %q", c.name, c.cell, v)
		}
	}
}

// An empty row inserted in the ranges of a SUMIF, a SUMIFS or a SUMPRODUCT
// moves none of them (it adds 0), so it is no cause of them or of the totals
// over them, with an input changed too (f2.3 of the last audit); one holding a
// value is named beside the input.
func TestAgainstRegressEmptyRowConditional(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	table := "Region\tUnits\tPrice\nNorth\t5\t30\nSouth\t7\t20\nEast\t3\t50\nWest\t9\t10\nNorth\t4\t25\n"
	before := regressBook(t, dir, "b.xlsx", table,
		[]string{"set", "Summary!A1", "North", "Summary!B1", "=SUMIF(Data!$A$2:$A$6,A1,Data!$B$2:$B$6)",
			"Summary!B2", `=SUMIF(Data!$A$2:$A$6,"North",Data!$B$2:$B$6)`,
			"Summary!B3", `=SUMIFS(Data!$B$2:$B$6,Data!$A$2:$A$6,"North",Data!$C$2:$C$6,">20")`,
			"Summary!B4", "=SUMPRODUCT(Data!$B$2:$B$6,Data!$C$2:$C$6)",
			"Summary!B5", "=SUM(B1:B4)"},
		[]string{"check", "--fix"})
	cases := []struct {
		name string
		row  []string // set in the row inserted (none: empty)
		want map[string]string
	}{
		{"an empty row", nil, map[string]string{"Summary!B1": "input Data!B2", "Summary!B2": "input Data!B2",
			"Summary!B3": "input Data!B2", "Summary!B4": "input Data!B2", "Summary!B5": "input Data!B2"}},
		{"a row with a value", []string{"set", "Data!A4", "North", "Data!B4", "8", "Data!C4", "40"}, map[string]string{
			"Summary!B1": "rows added: Data!4, input Data!B2", "Summary!B2": "rows added: Data!4, input Data!B2",
			"Summary!B3": "rows added: Data!4, input Data!B2", "Summary!B4": "rows added: Data!4, input Data!B2",
			"Summary!B5": "rows added: Data!4, input Data!B2"}},
	}
	for _, c := range cases {
		cmds := [][]string{{"rows", "insert", "Data!4"}}
		if c.row != nil {
			cmds = append(cmds, c.row)
		}
		cmds = append(cmds, []string{"set", "Data!B2", "6"})
		after := edited(t, before, filepath.Join(dir, "a.xlsx"), cmds...)
		r, code := against(t, after, before)
		m := causes(r)
		for cell, want := range c.want {
			if m[cell] != want {
				t.Errorf("%s: %s: cause %q, want %q", c.name, cell, m[cell], want)
			}
		}
		if code != 0 || len(r.Unexplained) != 0 {
			t.Errorf("%s: exit %d, %+v, unexplained %+v", c.name, code, r.Summary, r.Unexplained)
		}
	}
	// An empty row deleted from the ranges, likewise.
	gap := regressBook(t, dir, "g.xlsx", "Region\tUnits\tPrice\nNorth\t5\t30\nSouth\t7\t20\n\t\t\nEast\t3\t50\nWest\t9\t10\nNorth\t4\t25\n",
		[]string{"set", "Summary!A1", "North", "Summary!B1", "=SUMIF(Data!$A$2:$A$7,A1,Data!$B$2:$B$7)",
			"Summary!B2", "=SUMPRODUCT(Data!$B$2:$B$7,Data!$C$2:$C$7)", "Summary!B3", "=SUM(B1:B2)"},
		[]string{"check", "--fix"})
	after := edited(t, gap, filepath.Join(dir, "a.xlsx"), []string{"rows", "delete", "Data!4"}, []string{"set", "Data!B2", "6"})
	r, code := against(t, after, gap)
	for _, cell := range []string{"Summary!B1", "Summary!B2", "Summary!B3"} {
		if got := causes(r)[cell]; got != "input Data!B2" {
			t.Errorf("an empty row deleted: %s: cause %q", cell, got)
		}
	}
	if code != 0 || len(r.Unexplained) != 0 {
		t.Errorf("an empty row deleted: exit %d, %+v, unexplained %+v", code, r.Summary, r.Unexplained)
	}
}

// The last row of a table of two columns (or with two of three cells set)
// deleted and a cell set in its place is one row removed and the cell typed in
// when what reads the rows shows they were removed, as with three: the formulas
// Excel rewrote are no change, and the name and the Excel table of an openpyxl
// file are no mistake (f2.1 of the last audit). Edited in place, with one cell
// cleared and the others set, no row deleted, it is each cell changed, with the
// formulas as they were, and in a CSV file.
func TestAgainstRegressTwoColumnLast(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	reads := []string{"set", "Summary!A1", "=SUM(Data!B2:B6)", "Summary!A2", "=COUNTA(Data!A2:A6)"}
	two := regressBook(t, dir, "two.xlsx", "Region\tUnits\nNorth\t5\nSouth\t7\nEast\t3\nWest\t9\nMid\t4\n", reads, []string{"check", "--fix"})
	three := regressBook(t, dir, "three.xlsx", regressTable, reads, []string{"check", "--fix"})
	totals := filepath.Join(dir, "totals.xlsx")
	if err := os.WriteFile(totals, mustRead(t, filepath.Join("..", "xlsx", "testdata", "against_totals.xlsx")), 0o644); err != nil {
		t.Fatal(err)
	}
	for _, c := range []struct {
		name, before string
		cmds         [][]string
		removed      bool // one row removed (Data!6) and the cells typed in
		inputs       int
	}{
		{"two columns, deleted and set", two, [][]string{{"rows", "delete", "Data!6"}, {"set", "Data!B6", "77"}}, true, 1},
		{"two columns, edited in place", two, [][]string{{"clear", "Data!A6"}, {"set", "Data!B6", "77"}}, false, 2},
		{"three columns, two cells set", three, [][]string{{"rows", "delete", "Data!6"}, {"set", "Data!A6", "Zed", "Data!B6", "77"}}, true, 2},
		{"three columns, one cell cleared", three, [][]string{{"clear", "Data!C6"}, {"set", "Data!A6", "Zed", "Data!B6", "77"}}, false, 3},
		{"an openpyxl file with a name and a table, deleted and set", totals, [][]string{{"rows", "delete", "Data!6"}, {"set", "Data!B6", "77"}}, true, 1},
		{"the same, set by another program", totals, [][]string{{"rows", "delete", "Data!6"}, {"program", "Data!B6", "77"}}, true, 1},
		{"an openpyxl file, edited in place", totals, [][]string{{"clear", "Data!A6"}, {"set", "Data!B6", "77"}}, false, 2},
	} {
		after := edited(t, c.before, filepath.Join(dir, "a.xlsx"), c.cmds...)
		r, code := against(t, after, c.before)
		var lines []string
		for _, e := range r.Structure {
			lines = append(lines, e.Change+" "+strings.SplitN(e.Where, " in ", 2)[0])
		}
		if s := r.Summary; s.Inputs != c.inputs || s.Formulas != 0 || s.Flagged != 0 || s.Unexplained != 0 || s.FeaturesLost != 0 || s.FeaturesChanged != 0 ||
			code != 0 || c.removed && (len(lines) != 1 || lines[0] != "row removed Data!6") || !c.removed && len(lines) != 0 {
			t.Errorf("%s: exit %d, %+v, structure %q, changed %+v", c.name, code, s, lines, r.Changed)
		}
	}
	// A CSV file, where nothing reads the row: each cell changed, the cleared one named.
	b, a := filepath.Join(dir, "b.csv"), filepath.Join(dir, "a.csv")
	writeText(t, b, "Region,Units\nNorth,5\nSouth,7\nEast,3\nWest,9\nMid,4\n")
	writeText(t, a, "Region,Units\nNorth,5\nSouth,7\nEast,3\nWest,9\n,77\n")
	r, code := against(t, a, b)
	if got := changedOf(r); r.Summary.Inputs != 2 || len(r.Structure) != 0 || code != 0 || got["a!A6"] != [2]string{`"Mid"`, ""} || got["a!B6"] != [2]string{"4", "77"} {
		t.Errorf("csv: exit %d, %+v, structure %+v, changed %+v", code, r.Summary, r.Structure, r.Changed)
	}
}

// The last rows of a table cleared with `sheets clear` (no row deleted) are the
// cells cleared where they are, the values named and no row removed, when what
// reads them reads them as it did, though the sheet also had a column added or
// removed or a sort (f2.2 of the last audit): a column inserted and typed in,
// or the table sorted, and its last record cleared. The row deleted, which
// Excel rewrote the totals for, is still one row removed, and so is a row
// deleted and a cell set in its place beside a column, or a sort.
func TestAgainstRegressClearedBeside(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := regressBook(t, dir, "b.xlsx", regressTable,
		[]string{"set", "Summary!A1", "=SUM(Data!B2:B6)", "Summary!A2", "=COUNTA(Data!A2:A6)"}, []string{"check", "--fix"})
	totals := filepath.Join(dir, "totals.xlsx")
	if err := os.WriteFile(totals, mustRead(t, filepath.Join("..", "xlsx", "testdata", "against_totals.xlsx")), 0o644); err != nil {
		t.Fatal(err)
	}
	two := regressBook(t, dir, "two.xlsx", "Region\tUnits\nNorth\t5\nSouth\t7\nEast\t3\nWest\t9\nMid\t4\n",
		[]string{"set", "Summary!A1", "=SUM(Data!B2:B6)", "Summary!A2", "=COUNTA(Data!A2:A6)"}, []string{"check", "--fix"})
	// A total row below the table: the record cleared is among the rows kept.
	totalled := regressBook(t, dir, "totalled.xlsx", regressTable+"Total\t\t\n",
		[]string{"set", "Data!B7", "=SUM(Data!B2:B6)", "Summary!A1", "=SUM(Data!B2:B6)", "Summary!A2", "=COUNTA(Data!A2:A6)"}, []string{"check", "--fix"})
	// A formula column (Revenue = Units × Price) in the rows: a sort writes the
	// formulas of the rows it moves again for their new place, and what they hold
	// then shows nothing of a row deleted before it.
	revenue := regressBook(t, dir, "revenue.xlsx", "Region\tUnits\tPrice\tRevenue\nNorth\t5\t30\t\nSouth\t7\t20\t\nEast\t3\t50\t\nWest\t9\t10\t\nMid\t4\t25\t\n",
		[]string{"set", "Data!D2", "=B2*C2", "Data!D3", "=B3*C3", "Data!D4", "=B4*C4", "Data!D5", "=B5*C5", "Data!D6", "=B6*C6",
			"Summary!A1", "=SUM(Data!B2:B6)", "Summary!A2", "=COUNTA(Data!A2:A6)"}, []string{"check", "--fix"})
	// The same with a total row inside the formulas' range: a record cleared
	// among the others, a row deleted and one inserted, read the same.
	short := regressBook(t, dir, "short.xlsx", "Region\tUnits\nMid\t53\nWest\t50\nSouth\t63\nHub\t60\nTotal\t\n",
		[]string{"set", "Data!B6", "=SUM(Data!B2:B5)", "Summary!A1", "=SUM(Data!B2:B5)", "Summary!A2", "=COUNTA(Data!A2:A5)"}, []string{"check", "--fix"})
	insert := [][]string{{"cols", "insert", "Data!B"}, {"set", "Data!B1", "Code", "Data!B2", "X1", "Data!B3", "X2", "Data!B4", "X3", "Data!B5", "X4", "Data!B6", "X5"}}
	with := func(cmds ...[]string) [][]string { return append(append([][]string{}, insert...), cmds...) }
	for _, c := range []struct {
		name, before string
		cmds         [][]string
		structure    []string // the structure told, "" none
		inputs       int
		cleared      map[string][2]string // cells changed that name what was cleared
		formulas     int
	}{
		{"a column inserted, the last row cleared", before, with([]string{"clear", "Data!A6:D6"}),
			[]string{"column added Data!B"}, 3, map[string][2]string{"Data!A6": {`"Mid"`, ""}, "Data!C6": {"4", ""}, "Data!D6": {"25", ""}}, 0},
		{"a column removed, the last row cleared", before, [][]string{{"cols", "delete", "Data!C"}, {"clear", "Data!A6:B6"}},
			[]string{"column removed Data!C"}, 2, map[string][2]string{"Data!A6": {`"Mid"`, ""}, "Data!B6": {"4", ""}}, 0},
		{"a column inserted, the last row deleted", before, with([]string{"rows", "delete", "Data!6"}),
			[]string{"row removed Data!6", "column added Data!B"}, 0, nil, 0},
		{"a column inserted, the last row deleted and a cell set", before, with([]string{"rows", "delete", "Data!6"}, []string{"set", "Data!C6", "77"}),
			[]string{"row removed Data!6", "column added Data!B"}, 1, map[string][2]string{"Data!C6": {"", "77"}}, 0},
		{"a sort, the last record cleared", before, [][]string{{"sort", "Data", "Units:desc"}, {"clear", "Data!A6:C6"}},
			nil, 3, map[string][2]string{"Data!A6": {`"East"`, ""}, "Data!B6": {"3", ""}, "Data!C6": {"50", ""}}, 0},
		{"a sort, the first record cleared", before, [][]string{{"sort", "Data", "Units"}, {"clear", "Data!A2:C2"}},
			nil, 3, map[string][2]string{"Data!A2": {`"East"`, ""}, "Data!B2": {"3", ""}, "Data!C2": {"50", ""}}, 0},
		{"a sort, the last record cleared and a cell set", before, [][]string{{"sort", "Data", "Units:desc"}, {"clear", "Data!A6:C6"}, {"set", "Data!B6", "77"}},
			nil, 3, map[string][2]string{"Data!A6": {`"East"`, ""}, "Data!B6": {"3", "77"}, "Data!C6": {"50", ""}}, 0},
		{"a sort, a record cleared above a total row", totalled, [][]string{{"sort", "Data!A1:C6", "Units:desc"}, {"clear", "Data!A6:C6"}},
			nil, 3, map[string][2]string{"Data!A6": {`"East"`, ""}, "Data!B6": {"3", ""}, "Data!C6": {"50", ""}}, 0},
		{"a sort, a record deleted and a blank row inserted above a total row", totalled, [][]string{{"sort", "Data!A1:C6", "Units:desc"}, {"rows", "delete", "Data!6"}, {"rows", "insert", "Data!6"}},
			[]string{"row added Data!6", "row removed Data!4"}, 0, nil, 0},
		{"a sort, a record cleared among the others, a total row below", totalled, [][]string{{"sort", "Data!A1:C6", "Units"}, {"clear", "Data!A4:C4"}},
			nil, 3, map[string][2]string{"Data!A4": {`"North"`, ""}, "Data!B4": {"5", ""}, "Data!C4": {"30", ""}}, 0},
		{"a row deleted and a cell set, then the table sorted, a formula column in it", revenue, [][]string{{"rows", "delete", "Data!4"}, {"set", "Data!B4", "77"}, {"sort", "Data!A1:D5", "Units"}},
			[]string{"row removed Data!4"}, 1, nil, 0},
		{"a sort, a record cleared where the rows kept read the same as a row deleted and a blank one inserted", short,
			[][]string{{"sort", "Data!A1:B5", "Units"}, {"clear", "Data!A4:B4"}}, nil, 2, map[string][2]string{"Data!A4": {`"Hub"`, ""}, "Data!B4": {"60", ""}}, 0},
		{"the last row cleared and a cell set, another row deleted, a blank row inserted", two, [][]string{{"clear", "Data!A6:B6"}, {"set", "Data!B6", "77"}, {"rows", "delete", "Data!5"}, {"rows", "insert", "Data!3"}},
			[]string{"row added Data!3", "row removed Data!6"}, 2, map[string][2]string{"Data!A6": {`"West"`, ""}, "Data!B6": {"9", "77"}}, 0},
		{"a sort, the last record deleted", before, [][]string{{"sort", "Data", "Units:desc"}, {"rows", "delete", "Data!6"}},
			[]string{"row removed Data!4"}, 0, nil, 0},
		{"a sort, the last record deleted and a cell set", before, [][]string{{"sort", "Data", "Units:desc"}, {"rows", "delete", "Data!6"}, {"set", "Data!B6", "77"}},
			[]string{"row removed Data!4"}, 1, map[string][2]string{"Data!B6": {"", "77"}}, 0},
		{"an openpyxl file with a name and a table, sorted, the last record cleared", totals, [][]string{{"sort", "Data", "Units:desc"}, {"clear", "Data!A6:B6"}},
			nil, 2, map[string][2]string{"Data!A6": {`"East"`, ""}, "Data!B6": {"3", ""}}, 0},
	} {
		after := edited(t, c.before, filepath.Join(dir, "a.xlsx"), c.cmds...)
		r, code := against(t, after, c.before)
		var lines []string
		for _, e := range r.Structure {
			lines = append(lines, e.Change+" "+strings.SplitN(e.Where, " in ", 2)[0])
		}
		if s := r.Summary; s.Inputs != c.inputs || s.Formulas != c.formulas || s.Flagged != 0 || s.Unexplained != 0 || s.FeaturesLost != 0 || s.FeaturesChanged != 0 ||
			code != 0 || strings.Join(lines, "; ") != strings.Join(c.structure, "; ") {
			t.Errorf("%s: exit %d, %+v, structure %q, changed %+v", c.name, code, s, lines, r.Changed)
		}
		got := changedOf(r)
		for cell, want := range c.cleared {
			if got[cell] != want {
				t.Errorf("%s: %s %q, want %q", c.name, cell, got[cell], want)
			}
		}
	}
}

// The last row of an Excel table deleted, and a value typed right below it
// with sheets set: the table takes the row in, and what read all of its
// column reads it again, as in Excel. The formula whose text is as it was is
// no mistake.
func TestAgainstTableGrownBack(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := filepath.Join(dir, "b.xlsx")
	if err := os.WriteFile(before, mustRead(t, filepath.Join("..", "fuzz", "testdata", "pool", "xlsxwriter-09.xlsx")), 0o644); err != nil {
		t.Fatal(err)
	}
	after := edited(t, before, filepath.Join(dir, "a.xlsx"), []string{"rows", "delete", "Data!6"}, []string{"set", "Data!B6", "77"})
	r, _ := against(t, after, before)
	if s := r.Summary; s.Inputs != 1 || s.Formulas+s.Flagged+s.Unexplained+s.Unknown+s.FeaturesLost+s.FeaturesChanged != 0 {
		t.Errorf("%+v, changed %+v", s, r.Changed)
	}
}

// The same where nothing but the table, and what reads all of its columns,
// reads the row: the table took a row in, so all of them are as they were, and
// the file is the one that clearing the row where it is and typing gives.
// Neither story is told by it, so each cell changed is told: the two cleared
// or typed over, and the formula gone with the record. It is no mistake: the
// rest of the row went with it. A formula cleared alone in the last row, or
// one in another row, still is one.
func TestAgainstTableGrownBackUntold(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("SHEETS_CACHE_DIR", filepath.Join(dir, ".cache"))
	before := filepath.Join(dir, "b.xlsx")
	f := excelize.NewFile()
	for i, row := range [][]any{{"Item", "Units", "Twice"}, {"a", 1, nil}, {"b", 2, nil}, {"c", 3, nil}, {"d", 4, nil}} {
		if err := f.SetSheetRow("Sheet1", fmt.Sprintf("A%d", i+1), &row); err != nil {
			t.Fatal(err)
		}
		if i > 0 {
			if err := f.SetCellFormula("Sheet1", fmt.Sprintf("C%d", i+1), fmt.Sprintf("B%d*2", i+1)); err != nil {
				t.Fatal(err)
			}
		}
	}
	if err := errors.Join(f.AddTable("Sheet1", &excelize.Table{Range: "A1:C5", Name: "T"}), f.SetCellFormula("Sheet1", "F1", "SUM(B2:B5)"), f.SaveAs(before), f.Close()); err != nil {
		t.Fatal(err)
	}
	before = edited(t, before, filepath.Join(dir, "b2.xlsx"), []string{"check", "--fix"})
	for _, c := range []struct {
		name                      string
		cmds                      [][]string
		inputs, formulas, flagged int
	}{
		{"deleted and typed below", [][]string{{"rows", "delete", "Sheet1!5"}, {"set", "Sheet1!B5", "77"}}, 2, 1, 0},
		{"cleared and typed", [][]string{{"clear", "Sheet1!A5:C5"}, {"set", "Sheet1!B5", "77"}}, 2, 1, 0},
		{"the formula cleared", [][]string{{"clear", "Sheet1!C5"}}, 0, 1, 1},
		{"a formula cleared above", [][]string{{"clear", "Sheet1!C4"}}, 0, 1, 1},
	} {
		r, code := against(t, edited(t, before, filepath.Join(dir, "a.xlsx"), c.cmds...), before)
		if s := r.Summary; s.Inputs != c.inputs || s.Formulas != c.formulas || s.Flagged != c.flagged || s.Unexplained+s.Unknown+s.FeaturesLost != 0 || len(r.Structure) != 0 || code != 0 {
			t.Errorf("%s: exit %d, %+v, structure %+v, changed %+v, unexplained %+v", c.name, code, s, r.Structure, r.Changed, r.Unexplained)
		}
	}
}
