package cli

import (
	"maps"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// bothEditors runs commands on a workbook, with each editor, and hands on
// what they said and the parts of the file they left.
func bothEditors(t *testing.T, data []byte, cmds [][]string, check func(t *testing.T, said string, parts map[string]string)) {
	t.Helper()
	t.Setenv("SHEETS_UNDO", "off")
	for _, ed := range []string{"always", "never"} {
		t.Run(ed, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", ed)
			p := filepath.Join(t.TempDir(), "book.xlsx")
			book := data
			if ed == "always" {
				book = streamed(t, data)
			}
			writeText(t, p, string(book))
			var all strings.Builder
			for _, c := range cmds {
				c = slices.Clone(c)
				c[slices.Index(c, "BOOK")] = p
				said, code := runCLI("", c...)
				if code != 0 {
					t.Fatal(said)
				}
				all.WriteString(said)
			}
			parts, _ := partsOf(t, mustRead(t, p))
			check(t, all.String(), parts)
		})
	}
}

// What Excel does not let anyone do, or sheets cannot do as Excel does, is
// refused, and the file is left as it was.
func TestFollowRefused(t *testing.T) {
	data := placesBook(t)
	t.Setenv("SHEETS_UNDO", "off")
	for _, c := range []struct {
		cmd  []string
		says string
	}{
		{[]string{"rows", "insert", "BOOK", "P!6"}, `would go through the pivot table`},
		{[]string{"rows", "delete", "BOOK", "P!5"}, `hold part of the pivot table`},
		{[]string{"cols", "insert", "BOOK", "P!C"}, `would go through the pivot table`},
		{[]string{"cols", "delete", "BOOK", "P!B"}, `hold part of the pivot table`},
		{[]string{"move", "BOOK", "P!B5:B6", "P!H5"}, `pivot table`},
		{[]string{"move", "BOOK", "Other!A1:A3", "P!B5"}, `pivot table`},
		{[]string{"cols", "delete", "BOOK", "Tab!B"}, `slicer`},
		{[]string{"cols", "delete", "BOOK", "Tb[Region]"}, `slicer`},
		{[]string{"rows", "insert", "BOOK", "Data!14"}, `what-if data table Data!L13:M14`},
		{[]string{"rows", "delete", "BOOK", "Data!14"}, `delete all of L13:M14, or none of it`},
		{[]string{"cols", "insert", "BOOK", "Data!M"}, `what-if data table`},
		{[]string{"cols", "delete", "BOOK", "Data!L"}, `what-if data table`},
		{[]string{"move", "BOOK", "Data!M13:M14", "Data!Z1"}, `move all of L13:M14, or none of it`},
		{[]string{"move", "BOOK", "Data!L13:M14", "Data!Z1"}, `sheets cannot move: move it in Excel`},
		{[]string{"move", "BOOK", "Data!A1:B2", "Data!M14"}, `what-if data table`},
		{[]string{"set", "BOOK", "Data!M13", "1"}, `clear the whole of L13:M14 first`},
		{[]string{"clear", "BOOK", "Data!M13"}, `clear all of L13:M14, or none of it`},
		{[]string{"copy", "BOOK", "Data!A1:B1", "Data!L13"}, `what-if data table`},
	} {
		for _, ed := range []string{"always", "never"} {
			t.Setenv("SHEETS_STREAM", ed)
			p := filepath.Join(t.TempDir(), "book.xlsx")
			writeText(t, p, string(data))
			cmd := slices.Clone(c.cmd)
			cmd[slices.Index(cmd, "BOOK")] = p
			said, code := runCLI("", cmd...)
			if code == 0 || !strings.Contains(said, c.says) {
				t.Errorf("%s: %v: exit %d, want a refusal with %q: %s", ed, c.cmd, code, c.says, said)
			}
			if string(mustRead(t, p)) != string(data) {
				t.Errorf("%s: %v: refused, and the file changed", ed, c.cmd)
			}
		}
	}
	// Whole, it goes; and so does what is beside it.
	bothEditors(t, data, [][]string{{"rows", "delete", "BOOK", "Data!13:14"}, {"rows", "insert", "BOOK", "Data!13"}, {"set", "BOOK", "Data!M13", "1"}},
		func(t *testing.T, _ string, parts map[string]string) {
			if strings.Contains(parts["xl/worksheets/sheet1.xml"], "dataTable") {
				t.Error("the data table deleted is still there")
			}
		})
}

// An edit says what it leaves where it was.
func TestFollowSaid(t *testing.T) {
	data := placesBook(t)
	for _, c := range []struct {
		name string
		cmd  []string
		says []string
		not  []string
	}{
		{"link, rows", []string{"rows", "insert", "BOOK", "Data!2"},
			[]string{"1 link still goes where it did, as in Excel, which keeps the address a link was given: Other!A1 to Data!C5 (its cells are now Data!C6)"}, nil},
		{"link, rows below", []string{"rows", "insert", "BOOK", "Data!40"}, nil, []string{"link", "stayed"}},
		{"link, rename", []string{"sheet", "rename", "BOOK", "Data", "Sales 1"}, []string{"Other!A1 to Data!C5 (its cells are now 'Sales 1'!C5)"}, nil},
		{"link, moved cell", []string{"move", "BOOK", "Data!C5", "Data!P5"}, []string{"Other!A1 to Data!C5 (its cells are now Data!P5)"}, []string{"lost:"}},
		{"cells to a sheet", []string{"move", "BOOK", "Data!A5:F9", "Other!A30"},
			[]string{"only the cells moved: sparkline Data!F5, protected range Data!B7:B8 stayed where they were"}, []string{"lost:"}},
		{"drawings", []string{"move", "BOOK", "Data!H1:I30", "Data!T1"},
			[]string{"only the cells moved: ", "shape Data!H2 (Linked)", "chart Data!H25"}, []string{"lost:"}},
		{"filter, header", []string{"rows", "delete", "BOOK", "Fil!1"},
			[]string{"the filter on Fil!A1:D10 went with its header row, and the rows it hid show, as in Excel"}, nil},
		{"filter, column", []string{"cols", "delete", "BOOK", "Fil!B"},
			[]string{"the filter set on Fil!A1:D10 went with its column, and the rows it hid show, as in Excel"}, []string{"lost:"}},
		{"filter, another", []string{"cols", "delete", "BOOK", "Fil!D"}, []string{"8 cells deleted", "hidden by the filter on A1:D10"}, []string{"went with its column", "lost:"}},
	} {
		t.Run(c.name, func(t *testing.T) {
			bothEditors(t, data, [][]string{c.cmd}, func(t *testing.T, said string, _ map[string]string) {
				for _, w := range c.says {
					if !strings.Contains(said, w) {
						t.Errorf("want %q in: %s", w, said)
					}
				}
				for _, w := range c.not {
					if strings.Contains(said, w) {
						t.Errorf("no %q in: %s", w, said)
					}
				}
			})
		})
	}
}

// A sheet copied: what is on it reads the copy, as the copy's formulas do,
// and what reads the first sheet still does.
func TestFollowCopiedSheet(t *testing.T) {
	bothEditors(t, placesBook(t), [][]string{{"rows", "insert", "BOOK", "Data!3"}, {"sheet", "copy", "BOOK", "Data", "Copy"}, {"rows", "insert", "BOOK", "Copy!3"}},
		func(t *testing.T, _ string, parts map[string]string) {
			s := parts["xl/worksheets/sheet7.xml"]
			for _, want := range []string{`<xm:f>Copy!B4:D4</xm:f>`, `<xm:f>Copy!B7:D7</xm:f>`, `<protectedRange sqref="B9:B10"`, `<inputCells r="B7"`,
				`<formula>C8&gt;$B$9</formula>`, `<brk id="7"`, `<cellWatch r="C7"`} {
				if want == `<xm:f>Copy!B4:D4</xm:f>` {
					want = `<xm:f>Copy!B5:D5</xm:f>`
				}
				if !strings.Contains(s, want) {
					t.Errorf("the copy lacks %s", want)
				}
			}
			if s = parts["xl/worksheets/sheet1.xml"]; !strings.Contains(s, `<xm:f>Data!B6:D6</xm:f>`) || !strings.Contains(s, `<inputCells r="B6"`) {
				t.Error("the sheet copied changed with the copy")
			}
		})
}

// A table that takes in rows takes along what reads its column to its end.
func TestFollowGrownTable(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if _, err := f.NewSheet("Other"); err != nil {
			return err
		}
		if err := f.AddTable("Data", &excelize.Table{Range: "A1:D10", Name: "Tb"}); err != nil {
			return err
		}
		if err := f.AddSparkline("Other", &excelize.SparklineOptions{Location: []string{"B2"}, Range: []string{"Data!C2:C10"}}); err != nil {
			return err
		}
		return f.AddPivotTable(&excelize.PivotTableOptions{DataRange: "Data!A1:D10", PivotTableRange: "Other!H3:K12",
			Rows: []excelize.PivotTableField{{Data: "Region"}}, Data: []excelize.PivotTableField{{Data: "W", Subtotal: "Sum"}}})
	})
	bothEditors(t, mustRead(t, b), [][]string{{"set", "BOOK", "Data!A11", "r", "Data!B11", "5"}}, func(t *testing.T, said string, parts map[string]string) {
		for part, want := range map[string]string{
			"xl/tables/table1.xml":                    ` ref="A1:D11"`,
			"xl/worksheets/sheet2.xml":                `Data!C2:C11</xm:f>`,
			"xl/pivotCache/pivotCacheDefinition1.xml": ` ref="A1:D11"`,
		} {
			if !strings.Contains(parts[part], want) {
				t.Errorf("%s lacks %s: %s\n%s", part, want, said, regexp.MustCompile(`<worksheetSource[^>]*>|<xm:f>[^<]*`).FindString(parts[part]))
			}
		}
	})
}

// A table whose sort ran on a column deleted since keeps its other sort
// columns, and a range Excel accepts (an open #REF! there stops the file).
func TestFollowTableSort(t *testing.T) {
	p := followBook(t, func(f *excelize.File) error {
		return f.AddTable("Data", &excelize.Table{Range: "A1:D10", Name: "Tb"})
	})
	parts, order := partsOf(t, mustRead(t, p))
	was := parts["xl/tables/table1.xml"]
	sort := `<sortState ref="A2:D10"><sortCondition ref="B2:B10"/><sortCondition descending="1" ref="D2:D10"/></sortState>`
	parts["xl/tables/table1.xml"] = strings.Replace(was, "<tableColumns", sort+"<tableColumns", 1)
	data := zipOf(t, parts, order)
	for _, c := range []struct {
		cmd       []string
		want, not string
	}{
		{[]string{"cols", "delete", "BOOK", "Data!B"}, `<sortState ref="A2:C10"><sortCondition descending="1" ref="C2:C10"/></sortState>`, `#REF!`},
		{[]string{"rows", "insert", "BOOK", "Data!1", "-n", "2"}, `<sortState ref="A4:D12"><sortCondition ref="B4:B12"/><sortCondition descending="1" ref="D4:D12"/>`, `ref="A1:`},
		{[]string{"cols", "insert", "BOOK", "Data!A"}, `<sortCondition ref="C2:C10"/>`, `#REF!`},
	} {
		t.Run(strings.Join(c.cmd, " "), func(t *testing.T) {
			bothEditors(t, data, [][]string{c.cmd}, func(t *testing.T, _ string, parts map[string]string) {
				if x := parts["xl/tables/table1.xml"]; !strings.Contains(x, c.want) || strings.Contains(x, c.not) {
					t.Errorf("want %s in %s", c.want, x)
				}
			})
		})
	}
}

// A validation Excel 2010 keeps apart, whose list is on another sheet, is
// written once, whatever the editor.
func TestFollowValidationOnce(t *testing.T) {
	data := placesBook(t)
	parts, order := partsOf(t, data)
	const was = `</x14:sparklineGroups></ext>`
	const ext = `<ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Other!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>D20:D22</xm:sqref></x14:dataValidation></x14:dataValidations></ext>`
	s := parts["xl/worksheets/sheet1.xml"]
	if strings.Count(s, was) != 1 {
		t.Fatal("no sparklines to put it beside")
	}
	parts["xl/worksheets/sheet1.xml"] = strings.Replace(s, was, was+ext, 1)
	bothEditors(t, zipOf(t, parts, order), [][]string{{"rows", "insert", "BOOK", "Data!3"}, {"rows", "insert", "BOOK", "Other!2"}},
		func(t *testing.T, _ string, parts map[string]string) {
			s := parts["xl/worksheets/sheet1.xml"]
			if n := strings.Count(s, "D21:D23"); n != 1 || !strings.Contains(s, "Other!$A$1:$A$4") {
				t.Errorf("the validation is there %d times: %s", n, s[strings.Index(s, "<extLst"):])
			}
		})
}

// What a batch adds after its rows moved is where the command put it: the
// earlier commands do not move it again.
func TestFollowBatch(t *testing.T) {
	p := followBook(t, func(f *excelize.File) error {
		if _, err := f.NewSheet("Other"); err != nil {
			return err
		}
		return f.AddSparkline("Other", &excelize.SparklineOptions{Location: []string{"B2"}, Range: []string{"Data!C2:C10"}})
	})
	bothEditors(t, mustRead(t, p), [][]string{{"do", "BOOK", "rows insert Data!1 -n 2", "chart add Data!A3:D12 --x K --y W --type line --at H3",
		"cond Data!C4:C12 '> 50' color=red", "rows insert Data!1", "name Data!C5 Late"}},
		func(t *testing.T, _ string, parts map[string]string) {
			var all strings.Builder
			for n, x := range parts {
				if strings.HasPrefix(n, "xl/charts/") || strings.HasPrefix(n, "xl/worksheets/sheet") || n == "xl/workbook.xml" {
					all.WriteString(x)
				}
			}
			for _, want := range []string{`Data!$C$5:$C$13`, `sqref="C5:C13"`, `Data!C5:C13</xm:f>`, `Data!$C$5</definedName>`} {
				if !strings.Contains(all.String(), want) {
					t.Errorf("nothing says %s", want)
				}
			}
		})
}

// A result that is wrong in a row of a table that was sorted is not put down
// to the sort, though its formula names its row by the table's columns.
func TestFollowSortedWrongResult(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	for r, row := range [][]any{{"Name", "Qty", "Price", "Tot"}, {"a", 50, 6}, {"b", 12, 9}, {"c", 88, 12}, {"d", 3, 15}, {"e", 41, 18}} {
		cell, _ := excelize.CoordinatesToCellName(1, r+1)
		f.SetSheetRow("Sheet1", cell, &row)
	}
	if err := f.AddTable("Sheet1", &excelize.Table{Range: "A1:D6", Name: "Tb"}); err != nil {
		t.Fatal(err)
	}
	dir := t.TempDir()
	before, after := filepath.Join(dir, "before.xlsx"), filepath.Join(dir, "after.xlsx")
	if err := f.SaveAs(before); err != nil {
		t.Fatal(err)
	}
	run := func(want int, args ...string) string {
		t.Helper()
		out, code := runCLI("", args...)
		if code != want {
			t.Fatalf("%v: exit %d: %s", args, code, out)
		}
		return out
	}
	t.Setenv("SHEETS_UNDO", "off")
	run(0, "set", before, "D2:D6", "=Tb[[#This Row],[Qty]]*Tb[[#This Row],[Price]]")
	writeText(t, after, string(mustRead(t, before)))
	run(0, "sort", after, "Tb", "Qty")
	if out := run(0, "check", after, "--against", before); !strings.Contains(out, " 0 unexplained") {
		t.Errorf("sorted, and: %s", out)
	}
	parts, order := partsOf(t, mustRead(t, after))
	const sheet = "xl/worksheets/sheet1.xml"
	was := parts[sheet]
	parts[sheet] = regexp.MustCompile(`(<c r="D2"[^>]*>.*?<v>)[^<]*(</v>)`).ReplaceAllString(was, `${1}123456${2}`)
	if parts[sheet] == was {
		t.Fatal("no result to spoil")
	}
	// A file that says its results are out of date accounts for it.
	parts["xl/workbook.xml"] = regexp.MustCompile(` fullCalcOnLoad="[^"]*"`).ReplaceAllString(parts["xl/workbook.xml"], "")
	writeText(t, after, string(zipOf(t, parts, order)))
	out, _ := runCLI("", "check", after, "--against", before)
	if !strings.Contains(out, " 1 unexplained") || !strings.Contains(out, "D2") {
		t.Errorf("a wrong result in a sorted row passes: %s", out)
	}
}

// What a report on features does not compare it counts, so that nothing goes
// in silence under "0 features lost", a kind sheets has no name for neither.
func TestFollowFewer(t *testing.T) {
	data := placesBook(t)
	const sheet = "xl/worksheets/sheet1.xml"
	dir := t.TempDir()
	before, after := filepath.Join(dir, "before.xlsx"), filepath.Join(dir, "after.xlsx")
	parts, order := partsOf(t, data)
	parts[sheet] = strings.Replace(parts[sheet], "</extLst>", `<ext uri="{new}"><n:newThings xmlns:n="urn:new"><n:one/></n:newThings></ext></extLst>`, 1)
	writeText(t, before, string(zipOf(t, parts, order)))
	for _, c := range []struct{ drop, says string }{
		{`<cellWatches>.*?</cellWatches>`, "cell watches 1 → 0 (Data)"},
		{`<dataConsolidate.*?</dataConsolidate>`, "consolidation sources 1 → 0 (Data)"},
		{`<pageMargins[^>]*/>`, "page margins 1 → 0 (Data)"},
		{`<n:newThings.*?</n:newThings>`, "newThings 1 → 0 (Data)"},
	} {
		now := maps.Clone(parts)
		now[sheet] = regexp.MustCompile(`(?s)`+c.drop).ReplaceAllString(parts[sheet], "")
		if now[sheet] == parts[sheet] {
			t.Fatalf("nothing like %s", c.drop)
		}
		writeText(t, after, string(zipOf(t, now, order)))
		receipt := filepath.Join(t.TempDir(), "r.md")
		out, code := runCLI("", "check", after, "--against", before, "--receipt", receipt)
		said := "fewer (counted, not compared): " + c.says
		if code != 0 || !strings.Contains(out, " 0 features lost (fewer of 1 other kind, below)") || !strings.Contains(out, said+"\n") {
			t.Errorf("exit %d, want %q: %s", code, said, out)
		}
		if r := string(mustRead(t, receipt)); strings.Contains(r, "No changes.") || !strings.Contains(r, c.says) {
			t.Errorf("the receipt does not say %q: %s", c.says, r)
		}
	}
	writeText(t, after, string(mustRead(t, before)))
	if out, _ := runCLI("", "check", after, "--against", before); strings.Contains(out, "fewer") {
		t.Errorf("the same file, and: %s", out)
	}
	// A sheet deleted takes its page margins: the sheet is what is told.
	b := followBook(t, func(f *excelize.File) error { _, err := f.NewSheet("Gone"); return err })
	parts, order = partsOf(t, mustRead(t, b))
	for n, x := range parts {
		if strings.HasPrefix(n, "xl/worksheets/sheet") && !strings.Contains(x, "<pageMargins") {
			parts[n] = strings.Replace(x, "</worksheet>", `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`, 1)
		}
	}
	writeText(t, before, string(zipOf(t, parts, order)))
	writeText(t, after, string(mustRead(t, before)))
	if out, code := runCLI("", "sheet", "delete", after, "Gone"); code != 0 {
		t.Fatal(out)
	}
	if out, _ := runCLI("", "check", after, "--against", before); strings.Contains(out, "fewer") || !strings.Contains(out, "sheet removed: Gone") {
		t.Errorf("a sheet deleted, and: %s", out)
	}
}

// A sheet's own name stays its own when the sheets change places, one goes or
// is renamed; the file tells the sheet by its place among them.
func TestFollowLocalNames(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		for _, s := range []string{"Mid", "Own"} {
			if _, err := f.NewSheet(s); err != nil {
				return err
			}
		}
		return f.SetDefinedName(&excelize.DefinedName{Name: "Rate", RefersTo: "Data!$B$3", Scope: "Own"})
	})
	for _, c := range []struct {
		cmd  []string
		want string
	}{
		{[]string{"sheet", "move", "BOOK", "Own", "--first"}, `localSheetId="0"`},
		{[]string{"sheet", "delete", "BOOK", "Mid"}, `localSheetId="1"`},
		{[]string{"sheet", "rename", "BOOK", "Own", "Mine"}, `localSheetId="2"`},
		{[]string{"rows", "insert", "BOOK", "Data!2"}, `Data!$B$4<`},
	} {
		bothEditors(t, mustRead(t, b), [][]string{c.cmd}, func(t *testing.T, _ string, parts map[string]string) {
			if got := regexp.MustCompile(`<definedName [^>]*name="Rate"[^>]*>[^<]*<`).FindString(parts["xl/workbook.xml"]); !strings.Contains(got, c.want) || !strings.Contains(got, "localSheetId") {
				t.Errorf("%v: want %s in %s", c.cmd, c.want, got)
			}
		})
	}
}

// The cells a sheet says it uses are those it uses after the edit.
func TestFollowRemade(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error { return f.SetSheetDimension("Data", "A1:D10") })
	for want, cmd := range map[string][]string{
		"A1:D12": {"rows", "insert", "BOOK", "Data!3", "-n", "2"},
		"A1:D8":  {"rows", "delete", "BOOK", "Data!3:4"},
		"A1:E10": {"cols", "insert", "BOOK", "Data!B"},
		"A1:F10": {"set", "BOOK", "Data!F3", "1"},
	} {
		bothEditors(t, mustRead(t, b), [][]string{cmd}, func(t *testing.T, _ string, parts map[string]string) {
			if got := regexp.MustCompile(`<dimension [^>]*>`).FindString(parts["xl/worksheets/sheet1.xml"]); !strings.Contains(got, `"`+want+`"`) {
				t.Errorf("%v: want %s, got %s", cmd, want, got)
			}
		})
	}
}

// How a sheet is laid out to be read and printed is counted too: each of these
// taken off is told, and none of a sheet deleted or renamed.
func TestFollowFewerLooks(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		on, off, color := true, false, "FF0000"
		if _, err := f.NewSheet("Other"); err != nil {
			return err
		}
		for _, s := range []string{"Data", "Other"} {
			for _, err := range []error{
				f.SetPanes(s, &excelize.Panes{Freeze: true, YSplit: 1, TopLeftCell: "A2", ActivePane: "bottomLeft"}),
				f.SetSheetProps(s, &excelize.SheetPropsOptions{TabColorRGB: &color, FitToPage: &on}),
				f.SetSheetView(s, 0, &excelize.ViewOptions{ShowGridLines: &off}),
				f.SetRowOutlineLevel(s, 4, 1), f.SetRowVisible(s, 6, false),
				f.SetColOutlineLevel(s, "C", 1), f.SetColVisible(s, "F:G", false),
			} {
				if err != nil {
					return err
				}
			}
		}
		return f.SetSheetVisible("Other", false)
	})
	parts, order := partsOf(t, mustRead(t, b))
	t.Setenv("SHEETS_UNDO", "off")
	p := filepath.Join(t.TempDir(), "after.xlsx")
	for _, c := range []struct{ part, re, to, says string }{
		{"xl/worksheets/sheet1.xml", `<pane [^>]*(?:/>|></pane>)`, "", "frozen panes 1 → 0 (Data)"},
		{"xl/worksheets/sheet1.xml", `<tabColor [^>]*(?:/>|></tabColor>)`, "", "tab colors 1 → 0 (Data)"},
		{"xl/worksheets/sheet1.xml", ` fitToPage="[^"]*"`, "", "fit to page 1 → 0 (Data)"},
		{"xl/worksheets/sheet1.xml", ` showGridLines="[^"]*"`, "", "gridlines turned off 1 → 0 (Data)"},
		{"xl/worksheets/sheet1.xml", `(<row [^>]*) outlineLevel="1"`, "$1", "grouped rows 1 → 0 (Data)"},
		{"xl/worksheets/sheet1.xml", `(<row [^>]*) hidden="[^"]*"`, "$1", "hidden rows 1 → 0 (Data)"},
		{"xl/worksheets/sheet1.xml", `(<col [^>]*) outlineLevel="1"`, "$1", "grouped columns 1 → 0 (Data)"},
		{"xl/worksheets/sheet1.xml", `(<col [^>]*) hidden="[^"]*"`, "$1", "hidden columns 2 → 0 (Data)"},
		{"xl/workbook.xml", ` state="hidden"`, "", "hidden sheets 1 → 0 (Other)"},
	} {
		now := maps.Clone(parts)
		if now[c.part] = regexp.MustCompile(c.re).ReplaceAllString(parts[c.part], c.to); now[c.part] == parts[c.part] {
			t.Fatalf("nothing like %s in %s", c.re, parts[c.part])
		}
		writeText(t, p, string(zipOf(t, now, order)))
		out, _ := runCLI("", "check", p, "--against", b)
		if !strings.Contains(out, " 0 features lost (fewer of 1 other kind, below)") || !strings.Contains(out, "compared): "+c.says+"\n") {
			t.Errorf("want %q: %s", c.says, out)
		}
	}
	for _, cmd := range [][]string{{"sheet", "delete", p, "Other"}, {"sheet", "rename", p, "Data", "New"}} {
		writeText(t, p, string(mustRead(t, b)))
		if out, code := runCLI("", cmd...); code != 0 {
			t.Fatal(out)
		}
		if out, _ := runCLI("", "check", p, "--against", b); strings.Contains(out, "fewer") {
			t.Errorf("%v, and: %s", cmd, out)
		}
	}
}

// What is on in one version and off in the other is told, also when the
// element that held it is still there (openpyxl writes an empty lock).
func TestFollowFewerSettings(t *testing.T) {
	b := followBook(t, func(*excelize.File) error { return nil })
	parts, order := partsOf(t, mustRead(t, b))
	const sheet, book = "xl/worksheets/sheet1.xml", "xl/workbook.xml"
	root := regexp.MustCompile(`<worksheet[^>]*>`)
	view := func(attr string) string {
		return `<sheetViews><sheetView` + attr + ` workbookViewId="0"/></sheetViews>`
	}
	views := regexp.MustCompile(`<sheetViews>.*</sheetViews>`)
	t.Setenv("SHEETS_UNDO", "off")
	dir := t.TempDir()
	was, now := filepath.Join(dir, "was.xlsx"), filepath.Join(dir, "now.xlsx")
	for _, c := range []struct{ at, was, now, says string }{
		{"names", `<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$B$5</definedName>`, "", "print areas 1 → 0 (Data)"},
		{"names", `<definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$1:$1</definedName>`, "", "print titles 1 → 0 (Data)"},
		{"names", `<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$B$5</definedName>`, `<definedName name="_xlnm.Print_Area" localSheetId="0">Data!#REF!</definedName>`, "print areas 1 → 0 (Data)"},
		{"names", `<definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$A:$A,Data!$1:$1</definedName>`, `<definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$A:$A,Data!#REF!</definedName>`, ""},
		{"book", `<workbookProtection lockStructure="1"/>`, `<workbookProtection/>`, "locks on the workbook's sheets 1 → 0"},
		{"book", `<workbookProtection/>`, "", ""},
		{"calc", `<calcPr calcId="1" iterate="1"/>`, `<calcPr calcId="1"/>`, "iterative calculation 1 → 0"},
		{"calc", `<calcPr calcMode="manual"/>`, "", "manual calculation 1 → 0"},
		{"calc", `<calcPr fullPrecision="0"/>`, "", "precision as displayed 1 → 0"},
		{"view", view(` rightToLeft="1"`), view(""), "right-to-left sheets 1 → 0 (Data)"},
		{"view", view(` showZeros="0"`), view(""), "zeros hidden 1 → 0 (Data)"},
		{"view", view(` showRowColHeaders="0"`), view(""), "headings turned off 1 → 0 (Data)"},
		{"view", view(` showFormulas="1"`), view(""), "formulas shown 1 → 0 (Data)"},
		{"view", view(` showZeros="1" rightToLeft="0"`), view(""), ""},
		{"tail", `<sheetProtection sheet="1"/>`, `<sheetProtection/>`, "sheet protection 1 → 0 (Data)"},
		{"tail", `<printOptions horizontalCentered="1"/>`, `<printOptions/>`, "print options 1 → 0 (Data)"},
		{"tail", `<pageSetup orientation="landscape" paperSize="9"/>`, `<pageSetup paperSize="9"/>`, "page setup settings 2 → 1 (Data)"},
		{"tail", `<pageSetup orientation="portrait" scale="100"/>`, "", ""},
		{"tail", `<headerFooter><oddHeader>&amp;CHi</oddHeader><oddFooter/></headerFooter>`, `<headerFooter><oddHeader/><oddFooter/></headerFooter>`, "headers and footers 1 → 0 (Data)"},
	} {
		with := func(s string) string {
			out := maps.Clone(parts)
			switch c.at {
			case "names":
				out[book] = strings.Replace(out[book], "</sheets>", "</sheets><definedNames>"+s+"</definedNames>", 1)
			case "calc":
				out[book] = regexp.MustCompile(`<calcPr[^>]*>(?:</calcPr>)?`).ReplaceAllString(out[book], "")
				out[book] = strings.Replace(out[book], "</sheets>", "</sheets>"+s, 1)
			case "book":
				out[book] = strings.Replace(out[book], "<sheets>", s+"<sheets>", 1)
			case "tail":
				out[sheet] = strings.Replace(out[sheet], "</sheetData>", "</sheetData>"+s, 1)
			case "view":
				out[sheet] = views.ReplaceAllString(out[sheet], "")
				out[sheet] = strings.Replace(out[sheet], root.FindString(out[sheet]), root.FindString(out[sheet])+s, 1)
			}
			return string(zipOf(t, out, order))
		}
		writeText(t, was, with(c.was))
		writeText(t, now, with(c.now))
		out, _ := runCLI("", "check", now, "--against", was)
		if c.says == "" && strings.Contains(out, "fewer") || !strings.Contains(out, " 0 features lost") || c.says != "" && !strings.Contains(out, "compared): "+c.says+"\n") {
			t.Errorf("%s, want %q: %s", c.was, c.says, out)
		}
	}
}

// Rows and columns that come and go among the frozen ones leave each pane its
// selected cells, and none to a pane that went.
func TestFrozenPanesKeepSelection(t *testing.T) {
	b := mustRead(t, followBook(t, func(f *excelize.File) error {
		return f.SetPanes("Data", &excelize.Panes{Freeze: true, XSplit: 1, YSplit: 2, TopLeftCell: "B3", ActivePane: "bottomRight", Selection: []excelize.Selection{
			{SQRef: "C1", ActiveCell: "C1", Pane: "topRight"}, {SQRef: "A5", ActiveCell: "A5", Pane: "bottomLeft"}, {SQRef: "D6", ActiveCell: "D6", Pane: "bottomRight"}}})
	}))
	pane := regexp.MustCompile(`<selection [^>]*pane="([^"]*)"`)
	for _, c := range []struct {
		cmd  []string
		want string
	}{
		{[]string{"rows", "insert", "BOOK", "Data!2"}, "topRight bottomLeft bottomRight"},
		{[]string{"rows", "delete", "BOOK", "Data!1"}, "topRight bottomLeft bottomRight"},
		{[]string{"rows", "delete", "BOOK", "Data!1:2"}, "topRight"},
		{[]string{"cols", "insert", "BOOK", "Data!A"}, "topRight bottomLeft bottomRight"},
		{[]string{"cols", "delete", "BOOK", "Data!A"}, "bottomLeft"},
	} {
		t.Run(strings.Join(c.cmd, " "), func(t *testing.T) {
			bothEditors(t, b, [][]string{c.cmd}, func(t *testing.T, _ string, parts map[string]string) {
				var got []string
				for _, m := range pane.FindAllStringSubmatch(parts["xl/worksheets/sheet1.xml"], -1) {
					got = append(got, m[1])
				}
				if s := strings.Join(got, " "); s != c.want {
					t.Errorf("selections of %q, want %q", s, c.want)
				}
			})
		})
	}
}
