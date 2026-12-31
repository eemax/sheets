package cli

import (
	"bytes"
	"encoding/json"
	"fmt"
	"html"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
	"github.com/xuri/excelize/v2"
)

// sightForms are each command there is, over cells some of which are out of sight:
// the lines of a do, after the book. Data has rows 3 and 5 hidden (or columns B and
// C), Deals is an Excel table with row 3 hidden, Away is a hidden
// sheet with a table Bare and one with a total row, Summed. A command
// that says nothing of sight is in sightExempt.
var sightForms = map[string][]string{
	"set":          {"set B Data!C2:C6 7", "set B Data!C3 '=B3*2'", "set B Data!C2 1 Data!E5 y", "set B Deals!B3 9", "set B Away!A1 5"},
	"write":        {"write B Data!B2", "write B Data --append"},
	"clear":        {"clear B Data!B2:C6", "clear B Data!A2:E6 --format", "clear B Data!A3:B5 --notes", "clear B Data!A3:B5 --links", "clear B Data!A2:E6 --all"},
	"copy":         {"copy B Data!A2:C6 Data!H2", "copy B Data!A2:C6 Data!H2 --values", "copy B Data!A2:C6 Data!H2 --look", "copy B Data!A2:C6 Data!H2 --rules", "copy B Data!A2:C6 Data!H2 --format", "copy B Data!A7:C7 Data!A3:C6 --look", "copy B Data!A2:C6 Data!H2 --borders", "copy B Data!A2:C6 Away!H2"},
	"move":         {"move B Data!A2:C6 Data!H2", "move B Data!A2:C6 Data!A12", "move B Data!A2:C6 Data!B4"},
	"fill":         {"fill B Data!E2:E9 1 2", "fill B Data!E2:E9 '=B2*2'", "fill B Data!F2:F9 Jan", "fill B Data!E3 1 --count 4 --right"},
	"style":        {"style B Data!A2:C6 bold", "style B Data!A2:C6 fill=#12AB34", "style B 3:3 italic", "style B Data!B:B format=0.00", "style B Deals[Units] bold", "style B Data!A3:B3 border=all", "style B Away!A1:B2 bold"},
	"cond":         {"cond B Data!B2:C6 '> 3' fill=#12AB34", "cond B Data!B2:B6 bars", "cond B Data!A2:A9 --clear", "cond B Data --clear"},
	"validate":     {"validate B Data!B2:B6 whole between 1 and 900", "validate B Data!D2:D9 --clear", "validate B Data --clear", "validate B Data!D2:D9 --source '=Data!$A$2:$A$4'"},
	"note":         {"note B Data!B3 look", "note B Data!A3 ''", "note B Data!C3 ''"},
	"link":         {"link B Data!B3 https://example.com", "link B Data!A5 ''", "link B Data!C3 ''"},
	"replace":      {"replace B n5 changed", "replace B Open Shut Data", "replace B Name Title Away"},
	"fmt":          {"fmt B", "fmt B --sheet Data"},
	"sort":         {"sort B Data!A2:E9 B:desc"},
	"cols insert":  {"cols insert B Deals[Half] '=[@Units]/2'"},
	"script":       {"script B -e 'workbook.getWorksheet(\"Data\").getRange(\"C2:C6\").setValue(4)'", "script B -e 'workbook.getWorksheet(\"Data\").getRange(\"A2:C6\").getFormat().getFont().setBold(true)'", "script B -e 'workbook.getWorksheet(\"Data\").delete()'"},
	"query":        {"query B 'SELECT Name FROM Data' --into Data!H2", "query B 'SELECT Name FROM Data' --into Away!A1"},
	"do":           {"do B", "do B 'sheet delete Data'"},
	"sheet delete": {"sheet delete B Data", "sheet delete B Away", "sheet delete B Deals"},
	"sheet redate": {"sheet redate B Data --months 1"},
	"rows insert":  {"rows insert B Data!4", "rows insert B Deals!4"},
	"rows delete":  {"rows delete B Data!3:3"},
	"cols delete":  {"cols delete B Data!C:C"},
	"table total":  {"table total B Summed --off", "table total B Bare", "table total B Summed Units=max", "table total B Summed Name=none Units=none"},
}

// sightExempt are the commands that change no cell out of sight, a form of each and
// what it does: nothing at all, or what is said there, which the test then allows it.
// It is run over the hidden cells all the same; what stands before a ; is done first.
var sightExempt = map[string][2]string{
	"sheet add":  {"sheet add B New", ""},
	"sheet copy": {"sheet copy B Data Twin", ""},
	"sheet hide": {"sheet hide B Deals", ""}, "sheet show": {"sheet show B Away", ""},
	"sheet move": {"sheet move B Data --last", ""}, "sheet rename": {"sheet rename B Away Off", "renamed"},
	"rows group": {"rows group B Data!2:6", ""}, "rows ungroup": {"rows ungroup B Data!3:3", ""}, "rows fold": {"rows fold B Data!3:3", ""}, "rows unfold": {"rows unfold B Data!3:3", ""},
	"cols group": {"cols group B Data!B:C", ""}, "cols ungroup": {"cols group B Data!B:C; cols ungroup B Data!B:C", ""}, "cols fold": {"cols group B Data!B:C; cols fold B Data!B:C", ""}, "cols unfold": {"cols group B Data!B:C; cols unfold B Data!B:C", ""},
	"filter": {"filter B Data!A1:E9 State=Open", ""}, "view": {"view B Data --freeze B2", ""}, "name": {"name B Data!C2:C6 Total", ""},
	"table add": {"table add B Away!A1:C6 --name Second", ""}, "table resize": {"table resize B Deals A1:C5", ""},
	"table remove": {"table remove B Deals", "looks"}, // the cells look the same: what the table gave them is their own
	"table rename": {"table rename B Deals Sold", ""}, "table style": {"table style B Deals TableStyleLight9", ""},
	"chart add": {"chart add B Data!A1:C9 --type bar --at H2", ""}, "chart set": {"", "takes a chart: over the cells"}, "chart delete": {"", "takes a chart: over the cells"},
	"check": {"check B", ""}, "convert": {"", "another file"}, "agent-docs": {"", "no file"}, "functions": {"", "no file"}, "render": {"", "another file"},
	"chart list": {"chart list B", ""}, "diff": {"diff B B", ""}, "find": {"find B n5", ""}, "info": {"info B", ""}, "lint": {"lint B", ""},
	"peek": {"peek B", ""}, "read": {"read B Data", ""},
}

var sightInput = map[string]string{"write B Data!B2": "1\n2\n3\n4\n5\n", "write B Data --append": "Name\tState\nn9\tOpen\n",
	"do B": "style Data!A2:B4 bold\nset Data!C3 5\nstyle Data!A2:A3 italic\n"}

// sightBook is the book, its lines hidden as how says.
func sightBook(t *testing.T, how string) []byte {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	f.SetSheetName("Sheet1", "Data")
	do := func(errs ...error) {
		t.Helper()
		for _, err := range errs {
			if err != nil {
				t.Fatal(err)
			}
		}
	}
	for r := 1; r <= 9; r++ {
		row := []any{fmt.Sprint("n", 10-r), []string{"Shut", "Open"}[r%2], r * 10, nil, "x"}
		if r == 1 {
			row = []any{"Name", "State", "Units", "Kind", "Mark"}
		}
		do(f.SetSheetRow("Data", grid.CellName(r, 1), &row))
	}
	for _, s := range []string{"Deals", "Away"} {
		_, err := f.NewSheet(s)
		do(err)
		for r := 1; r <= 6; r++ {
			row := []any{fmt.Sprint("n", r), []string{"Shut", "Open"}[r%2], r * 10}
			if r == 1 {
				row = []any{"Name", "State", "Units"}
			}
			do(f.SetSheetRow(s, grid.CellName(r, 1), &row))
		}
	}
	red, err := f.NewStyle(&excelize.Style{Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"FF9999"}}, Border: []excelize.Border{{Type: "left", Color: "000000", Style: 2}}})
	do(err)
	id, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	do(err)
	dv := excelize.NewDataValidation(true)
	dv.Sqref = "D2:D9"
	do(dv.SetDropList([]string{"a", "b"}), f.AddDataValidation("Data", dv), f.SetCellStyle("Data", "A2", "C6", red),
		f.AddTable("Deals", &excelize.Table{Range: "A1:C6", Name: "Deals"}), f.SetRowVisible("Deals", 3, false),
		f.AddComment("Data", excelize.Comment{Cell: "A3", Author: "x", Text: "was"}), f.SetCellHyperLink("Data", "A5", "https://example.com/a", "External"),
		f.SetConditionalFormat("Data", "A2:A9", []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: "$F2>DATE(2026,3,1)", Format: &id}, {Type: "cell", Criteria: ">", Value: "46082", Format: &id}}),
		f.SetSheetVisible("Away", false))
	switch how {
	case "filter":
		do(f.AutoFilter("Data", "A1:E9", []excelize.AutoFilterOptions{{Column: "B", Expression: "x == Shut"}}), f.SetRowVisible("Data", 3, false), f.SetRowVisible("Data", 5, false), f.SetRowVisible("Data", 7, false), f.SetRowVisible("Data", 9, false))
	case "by hand":
		do(f.SetRowVisible("Data", 3, false), f.SetRowVisible("Data", 5, false))
	case "folded":
		for _, r := range []int{3, 5} {
			do(f.SetRowOutlineLevel("Data", r, 1), f.SetRowVisible("Data", r, false))
		}
	case "columns":
		do(f.SetColVisible("Data", "B:C", false))
	}
	for at, name := range map[string]string{"H": "Bare", "K": "Summed"} {
		to, _ := grid.ColIndex(at)
		for r, row := range [][]any{{"Name", "Units"}, {"a", 1}, {"b", 2}} {
			do(f.SetSheetRow("Away", fmt.Sprint(at, r+1), &row))
		}
		do(f.AddTable("Away", &excelize.Table{Range: at + "1:" + grid.CellName(3, to+1), Name: name}))
	}
	path := filepath.Join(t.TempDir(), "book.xlsx")
	do(f.SaveAs(path))
	var out bytes.Buffer
	if Main([]string{"table", "total", path, "Summed"}, strings.NewReader(""), &out, &out) != 0 {
		t.Fatal(out.String())
	}
	b, err := os.ReadFile(path)
	do(err)
	return b
}

// sightCellsOf is what each cell out of sight holds, looks like and is under, as
// excelize reads it: nothing of the report is asked.
func sightCellsOf(t *testing.T, data []byte) (map[string]string, []string) {
	t.Helper()
	f, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	out := map[string]string{}
	looks := map[int]string{}
	sheets := f.GetSheetList()
	for _, sheet := range sheets {
		shown, _ := f.GetSheetVisible(sheet)
		notes := map[string]string{}
		cs, _ := f.GetComments(sheet)
		for _, c := range cs {
			notes[c.Cell] = c.Text
		}
		rules := map[string][]string{}
		cfs, _ := f.GetConditionalFormats(sheet)
		for at, opts := range cfs {
			for _, o := range opts {
				o.Format = nil
				rules[at] = append(rules[at], strings.TrimPrefix(o.Criteria, "=")+"&"+o.Value+"&"+strings.ReplaceAll(o.Type, "_", " "))
			}
		}
		dvs, _ := f.GetDataValidations(sheet)
		for _, d := range dvs {
			rules[d.Sqref] = append(rules[d.Sqref], d.Type+d.Operator+d.Formula1+d.Formula2)
		}
		type rule struct {
			on   []grid.Range
			says string
		}
		var all []rule
		for at, says := range rules {
			var rs []grid.Range
			for _, x := range strings.Fields(at) {
				if r, err := grid.ParseRange(x); err == nil {
					rs = append(rs, r)
				}
			}
			for _, x := range says {
				if len(rs) > 0 {
					all = append(all, rule{rs, html.UnescapeString(x)})
				}
			}
		}
		// GetRowVisible reports false beyond the last stored row, even
		// for a visible blank with a column format. Extend the in-memory
		// copy past the probe so that only real hidden flags count.
		if err := f.SetRowVisible(sheet, 21, true); err != nil {
			t.Fatal(err)
		}
		for row := 1; row <= 20; row++ {
			seen, _ := f.GetRowVisible(sheet, row)
			for col := 1; col <= 14; col++ {
				if on, _ := f.GetColVisible(sheet, grid.ColName(col)); shown && seen && on {
					continue
				}
				cell := grid.CellName(row, col)
				v, _ := f.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true})
				fm, _ := f.GetCellFormula(sheet, cell)
				if fm != "" {
					v = ""
				}
				id, _ := f.GetCellStyle(sheet, cell)
				if _, ok := looks[id]; !ok {
					st, _ := f.GetStyle(id)
					b, _ := json.Marshal([]any{st.Fill, st.Border, st.Font, st.Alignment, st.NumFmt, st.CustomNumFmt})
					looks[id] = string(b)
				}
				_, link, _ := f.GetCellHyperLink(sheet, cell)
				says := []string{v, fm, looks[id], notes[cell], link}
				var on []string
				for _, r := range all {
					if slices.ContainsFunc(r.on, func(x grid.Range) bool { return x.Contains(row, col) }) {
						// Read from the cell it is on, wherever its rule begins.
						top := grid.Range{R1: grid.MaxRows, C1: grid.MaxCols}
						for _, x := range r.on {
							top.R1, top.C1 = min(top.R1, x.R1), min(top.C1, x.C1)
						}
						on = append(on, formula.Shift(r.says, row-top.R1, col-top.C1))
					}
				}
				slices.Sort(on)
				out[sheet+"!"+cell] = strings.Join(append(says, on...), "\x00")
			}
		}
	}
	return out, sheets
}

// A sheet taken away leaves no cells in the new file to compare.
// Look for its hidden values and formulas in the original instead.
func sightGone(was map[string]string, left []string) (gone []string) {
	for at, held := range was {
		sheet, _, _ := strings.Cut(at, "!")
		if !slices.Contains(left, sheet) && !strings.HasPrefix(held, "\x00\x00") {
			gone = append(gone, at)
		}
	}
	return gone
}

// Every command there is that changes cells out of sight says how many, and what
// hides them: the same with either editor, in words and in --json. The commands are
// the program's own list, so a new one has to be put here.
func TestEveryCommandSaysWhatIsOutOfSight(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	by := map[string]string{"filter": "hidden by the filter on A1:E9", "by hand": "hidden by hand", "folded": "folded away in", "columns": "hidden by hand"}
	ways := []string{"filter", "by hand", "folded", "columns"}
	books := map[string][]byte{}
	for _, how := range ways {
		books[how] = sightBook(t, how)
	}
	for _, c := range Commands() {
		forms, ok := sightForms[c.Name]
		if x, exempt := sightExempt[c.Name]; exempt && !ok {
			sightNothing(t, x[0], x[1], books)
			continue
		} else if !ok || exempt {
			t.Errorf("%s: say in sightForms how it changes cells out of sight, or in sightExempt that it does not", c.Name)
			continue
		}
		if raceSlow > 1 { // the plain run has them all
			forms = forms[:1]
		}
		for i, form := range forms {
			ran, said := 0, false
			for k := range ways {
				if ran >= 2 && said { // two of the ways do for each, another two for the next
					break
				}
				how := ways[(i+k)%len(ways)]
				was, _ := sightCellsOf(t, books[how])
				lists := map[string]string{}
				for _, stream := range []string{"always", "never"} {
					t.Setenv("SHEETS_STREAM", stream)
					what := fmt.Sprintf("%s, %s, stream %s", form, how, stream)
					run := func(more ...string) (string, []byte, int) {
						path := filepath.Join(t.TempDir(), "book.xlsx")
						if err := os.WriteFile(path, books[how], 0o644); err != nil {
							t.Fatal(err)
						}
						args, err := words.Texts(form)
						if err != nil {
							t.Fatal(err)
						}
						args[slices.Index(args, "B")] = path
						var out bytes.Buffer
						code := Main(append(args, more...), strings.NewReader(sightInput[form]), &out, &out)
						b, err := os.ReadFile(path)
						if err != nil {
							t.Fatal(err)
						}
						return out.String(), b, code
					}
					text, after, code := run()
					if code != 0 {
						lists[stream] = "refused"
						t.Logf("%s: %.200s", what, text)
						continue
					}
					if stream == "always" {
						ran++
					}
					now, left := sightCellsOf(t, after)
					var changed []string
					for at, x := range now {
						if y, there := was[at]; there && x != y || !there && c.Name != "table total" && c.Name != "rows insert" {
							changed = append(changed, at)
						}
					}
					slices.Sort(changed)
					if c.Name == "rows insert" || c.Name == "cols insert" && !strings.Contains(form, "=") { // cells moved
						changed = nil
					}
					did := "changed"
					if gone := sightGone(was, left); len(gone) > 0 {
						did, changed = "deleted", gone
					} else if c.Name == "rows delete" || c.Name == "cols delete" {
						// What slid into their places doesn't count. Look for
						// values and formulas on the lines before deletion.
						did, changed = "deleted", nil
						_, at, _ := strings.Cut(form, "Data!")
						rg, err := grid.ParseRange(at)
						if err != nil {
							t.Fatal(err)
						}
						for key, held := range was {
							ref, ok := strings.CutPrefix(key, "Data!")
							if row, col, cell := grid.ParseCell(ref); ok && cell && rg.Contains(row, col) && !strings.HasPrefix(held, "\x00\x00") {
								changed = append(changed, key)
							}
						}
					}
					js, _, code := run("--json")
					var got struct {
						Change struct {
							OutOfSight []outOfSight `json:"out_of_sight"`
						}
					}
					if err := json.Unmarshal([]byte(js), &got); err != nil || code != 0 {
						t.Fatalf("%s --json: %v\n%s", what, err, js)
					}
					n, first := 0, []string{}
					for _, o := range got.Change.OutOfSight {
						if o.Did == did {
							n += o.Cells
							for _, x := range o.First {
								first = append(first, o.Sheet+"!"+x)
							}
							if !strings.Contains(text, fmt.Sprintf("out of sight: %s %s (", plural(o.Cells, "cell"), did)) {
								t.Errorf("%s: not in words: %+v\n%s", what, o, text)
							}
							said = true
						}
					}
					if len(changed) > n || did == "deleted" && len(changed) != n {
						t.Errorf("%s: %d cells out of sight changed, %v, and it says %d, %v", what, len(changed), changed, n, first)
					}
					if len(changed) == 0 && n > 0 && !slices.Contains([]string{"fmt", "sheet redate", "copy"}, c.Name) {
						t.Errorf("%s: none out of sight changed, and it says %d, %v", what, n, first)
					}
					if n > 0 && strings.HasPrefix(first[0], "Data!") && !strings.Contains(text, by[how]) {
						t.Errorf("%s: by what?\n%s", what, text)
					}
					b, _ := json.Marshal(got.Change.OutOfSight)
					lists[stream] = strings.ReplaceAll(string(b), filepath.Dir(""), "")
				}
				strip := func(s string) string {
					var os []outOfSight
					if json.Unmarshal([]byte(s), &os) != nil {
						return s
					}
					for i := range os {
						os[i].Show = ""
					}
					return fmt.Sprint(os)
				}
				if a, b := strip(lists["always"]), strip(lists["never"]); a != b {
					t.Errorf("%s, %s: the editors differ:\n%s\n%s", form, how, a, b)
				}
			}
			if ran == 0 {
				t.Errorf("%s: refused whatever hides the rows", form)
			} else if !said && c.Name != "rows insert" && !strings.Contains(form, "--source") && !strings.HasSuffix(form, "!C3 ''") { // no note, no link there
				t.Errorf("%s: it never says anything: is it over cells out of sight?", form)
			}
		}
	}
}

// sightNothing holds a command that says nothing of sight to what sightExempt says of
// it, with either editor: the hidden cells are as they were.
func sightNothing(t *testing.T, form, does string, books map[string][]byte) {
	t.Helper()
	if form == "" {
		return
	}
	ran := false
	for how, book := range books {
		if raceSlow > 1 && how != "folded" {
			continue
		}
		was, _ := sightCellsOf(t, book)
		for _, stream := range []string{"always", "never"} {
			t.Setenv("SHEETS_STREAM", stream)
			path := filepath.Join(t.TempDir(), "book.xlsx")
			if err := os.WriteFile(path, book, 0o644); err != nil {
				t.Fatal(err)
			}
			do := func(line string, out *bytes.Buffer) int {
				args, err := words.Texts(line)
				if err != nil {
					t.Fatal(err)
				}
				for i, w := range args {
					if w == "B" {
						args[i] = path
					}
				}
				return Main(args, strings.NewReader(""), out, out)
			}
			first, last, two := strings.Cut(form, "; ")
			var out bytes.Buffer
			if !two {
				last = first
			} else if do(first, &out) != 0 {
				t.Fatal(out.String())
			}
			out.Reset()
			if code := do(last, &out); code == 2 {
				t.Errorf("%s: not a command: %s", form, out.String())
			} else if code != 0 && !strings.HasPrefix(form, "lint") {
				continue // refused, over what hides these
			}
			ran = true
			b, err := os.ReadFile(path)
			if err != nil {
				t.Fatal(err)
			}
			now, left := sightCellsOf(t, b)
			if gone := sightGone(was, left); does != "renamed" && len(gone) > 0 {
				t.Errorf("%s, %s, stream %s: deleted hidden cells %v", form, how, stream, gone)
			}
			for at, x := range now {
				y, there := was[at]
				switch {
				case !there || x == y || strings.Contains(out.String(), "out of sight:"):
					continue
				case does == "looks" && cut(x, 2) == cut(y, 2):
					continue
				}
				t.Errorf("%s, %s, stream %s: %s changed from %q to %q, and it says\n%s", form, how, stream, at, y, x, out.String())
			}
		}
	}
	if !ran {
		t.Errorf("%s: refused whatever hides the rows", form)
	}
}

// cut leaves the look out of what sightCellsOf says of a cell.
func cut(says string, look int) string {
	parts := strings.Split(says, "\x00")
	return strings.Join(slices.Delete(parts, look, look+1), "\x00")
}

// Count only cells that held something, at their old addresses. The row
// taking a deleted row's place can be either shown or hidden.
func TestDeletedOutOfSight(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	const input = "Type\tCode\tQty\nIn\tA\t2\nOut\t\t5\nOut\tC\t6\nIn\tD\t7\n"
	for _, mode := range []string{"always", "never"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			file := filepath.Join(t.TempDir(), "stock.xlsx")
			run := func(in string, args ...string) string {
				t.Helper()
				out, code := runCLI(in, args...)
				if code != 0 {
					t.Fatalf("%v: %s", args, out)
				}
				return out
			}
			run(input, "write", file, "Stock!A1")
			run("", "sheet", "add", file, "Keep")
			run("", "filter", file, "Stock", "Type = In")
			hold := []string{"rows", "delete", file, "Stock!3:4", "--dry-run"}
			text := run("", hold...)
			if !strings.Contains(text, "out of sight: 5 cells deleted (A3, C3, A4") || !strings.Contains(text, "rows 3:4, hidden by the filter on A1:C5") || strings.Contains(text, "--clear") {
				t.Error(text)
			}
			check := func(js string) {
				t.Helper()
				var got struct {
					Change changeReport `json:"change"`
				}
				if err := json.Unmarshal([]byte(js), &got); err != nil {
					t.Fatalf("%v: %s", err, js)
				}
				os := got.Change.OutOfSight
				if len(os) != 1 || os[0].Did != "deleted" || os[0].Cells != 5 || os[0].Sheet != "Stock" ||
					!slices.Equal(os[0].Rows, []string{"3:4"}) || len(os[0].First) == 0 || os[0].First[0] != "A3" ||
					os[0].By != "the filter on A1:C5" || os[0].Show != "" {
					t.Errorf("deleted cells: %s", js)
				}
			}
			check(run("", append(hold, "--json")...))
			check(run("", "script", file, "-e", "workbook.getWorksheet('Stock').getRange('3:4').delete()", "--dry-run", "--json"))
			check(run("", "script", file, "-e", "const s = workbook.getWorksheet('Stock'); s.getRange('3:4').delete(); s.getRange('C2').setNumberFormat('0.00')", "--dry-run", "--json"))
			check(run("", "sheet", "delete", file, "Stock", "--dry-run", "--json"))
			check(run("", "script", file, "-e", "workbook.getWorksheet('Stock').delete()", "--dry-run", "--json"))
			check(run("", "script", file, "-e", "const s = workbook.getWorksheet('Stock'); s.setName('Old'); s.delete()", "--dry-run", "--json"))
			check(run("", "script", file, "-e", "const s = workbook.getWorksheet('Stock'); s.getRange('3:3').delete(); s.delete()", "--dry-run", "--json"))
			if out := run("", "sheet", "delete", file, "Keep", "--dry-run"); strings.Contains(out, "out of sight:") {
				t.Error(out)
			}
			if out := run("", "rows", "delete", file, "Stock!2", "--dry-run"); strings.Contains(out, "out of sight:") {
				t.Error(out)
			}
			run("", "filter", file, "Stock", "--clear")
			check(run("filter Stock 'Type = In'\nsheet delete Stock\n", "do", file, "--dry-run", "--json"))
			check(run("filter Stock 'Type = In'\nrows delete Stock!3:4\n", "do", file, "--json"))
		})
	}
}
