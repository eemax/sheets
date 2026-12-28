package cli

import (
	"bytes"
	"encoding/json"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/xuri/excelize/v2"
)

// The location extends beyond the displayed figures on purpose: a blank
// cell within it belongs to the pivot just as much as a grand total.
func pivotBook(t *testing.T) []byte {
	file := followBook(t, func(f *excelize.File) error {
		if _, err := f.NewSheet("Report"); err != nil {
			return err
		}
		if err := f.AddPivotTable(&excelize.PivotTableOptions{Name: "Breakdown", DataRange: "Data!A1:D10", PivotTableRange: "Report!B4:D8",
			Rows: []excelize.PivotTableField{{Data: "Region"}}, Data: []excelize.PivotTableField{{Data: "W", Subtotal: "Sum"}}}); err != nil {
			return err
		}
		for i, row := range [][]any{{"Region", "Sum"}, {"East", 200}, {"West", 340}, {"Grand Total", 540}} {
			if err := f.SetSheetRow("Report", grid.CellName(i+4, 2), &row); err != nil {
				return err
			}
		}
		id, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
		if err != nil {
			return err
		}
		return f.SetConditionalFormat("Report", "C4:C7", []excelize.ConditionalFormatOptions{{Type: "formula", Criteria: "C4>DATE(2026,3,1)", Format: &id}})
	})
	return mustRead(t, file)
}

func pivotCommand(t *testing.T, file, form string) (string, int) {
	t.Helper()
	args, err := words.Texts(form)
	if err != nil {
		t.Fatal(err)
	}
	args[slices.Index(args, "B")] = file
	return runCLI("100\n", args...)
}

// Every command that can put something on the pivot has to refuse before
// saving anything, including an earlier write in the same script or batch.
func TestEveryCommandRespectsPivots(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	forms := map[string][]string{
		"set":          {"set B Report!C5 99", "set B Report!D8 1", "set B Report!B4:D8 1", "set B Report!A8 '=SEQUENCE(1,4)'"},
		"clear":        {"clear B Report!B4:D8", "clear B Report!D8 --all"},
		"write":        {"write B Report!C5", "write B Report --clear", "write B Report --append"},
		"replace":      {"replace B East New Report"},
		"sort":         {"sort B Report!B5:C6 C:desc"},
		"copy":         {"copy B Data!A1:B2 Report!A3", "copy B Data!A1 Report!C5 --look"},
		"move":         {"move B Data!C3 Report!D8", "move B Report!C5 Report!G5"},
		"fill":         {"fill B Report!C2:C5 1 2"},
		"cond":         {"cond B Report!C4:C5 bars", "cond B Report --clear"},
		"validate":     {"validate B Report!C5 whole between 1 and 2", "validate B Report --clear"},
		"note":         {"note B Report!B4 text"},
		"link":         {"link B Report!B4 https://example.org"},
		"style":        {"style B Report!B4:C4 merge", "style B Report!D8 bold"},
		"fmt":          {"fmt B --sheet Report"},
		"filter":       {"filter B Report!B4:C6 Region=East"},
		"view":         {"view B Report --filter B4:C6"},
		"table add":    {"table add B Report!B4:C6 --name Sales"},
		"chart add":    {"chart add B Data!A1:B10 --at Report!A1"},
		"sheet redate": {"sheet redate B Report --months 1"},
		"cols insert":  {"cols insert B Report!C"}, "cols delete": {"cols delete B Report!C"},
		"rows insert": {"rows insert B Report!5"}, "rows delete": {"rows delete B Report!5"},
		"query":        {"query B 'SELECT * FROM Data' --into Report!C5", "query B 'SELECT * FROM Data' --into Report"},
		"script":       {`script B -e 'let s=workbook.getWorksheet("Report"); s.getRange("H1").setValue(42); s.getRange("C5").setValue(1)'`, `script B -e 'let s=workbook.getWorksheet("Report"); s.getRange("D8").copyFrom(s.getRange("H1"))'`, `script B -e 'workbook.getWorksheet("Report").getRange("C5").clear()'`, `script B -e 'workbook.getWorksheet("Report").addTable("B4:C6",true)'`},
		"do":           {"do B 'set Report!H1 1' 'set Report!C5 3'", "do B 'rows insert Report!1' 'set Report!D9 1'", "do B 'sheet rename Report Renamed' 'style Renamed!B4 bold'", "do B 'style Report!H1 bold' 'style Report!C5 italic'"},
		"table resize": {"table resize B List B1:C6"},
		"table total":  {"table total B List"},
	}
	// Read-only commands, whole sheets, lines that do not move cells,
	// and edits confined to a different object.
	apart := strings.Fields("info peek read find lint diff render agent-docs functions convert check name")
	for _, kind := range []string{"rows", "cols"} {
		for _, op := range []string{"group", "ungroup", "fold", "unfold"} {
			apart = append(apart, kind+" "+op)
		}
	}
	apart = append(apart, "sheet add", "sheet delete", "sheet copy", "sheet rename", "sheet move", "sheet hide", "sheet show", "chart list", "chart set", "chart delete", "table remove", "table rename", "table style")
	data := pivotBook(t)
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		for _, cmd := range Commands() {
			if slices.Contains(apart, cmd.Name) {
				continue
			}
			if len(forms[cmd.Name]) == 0 {
				t.Errorf("try %s over a pivot or say why not", cmd.Name)
			}
			for _, form := range forms[cmd.Name] {
				file := filepath.Join(t.TempDir(), "book.xlsx")
				writeText(t, file, string(data))
				if cmd.Name == "table resize" || cmd.Name == "table total" {
					for _, step := range []string{"set B Report!B1 Region Report!C1 Sales Report!B2 X Report!C2 2", "table add B Report!B1:C2 --name List"} {
						if said, code := pivotCommand(t, file, step); code != 0 {
							t.Fatal(said)
						}
					}
				}
				before := mustRead(t, file)
				said, code := pivotCommand(t, file, form)
				if code == 0 || !strings.Contains(said, "pivot table") || !bytes.Equal(before, mustRead(t, file)) {
					t.Errorf("stream %s %s: wanted an atomic pivot refusal, got %d: %s", mode, form, code, said)
				}
			}
		}
	}
}

func TestPivotReports(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	data := pivotBook(t)
	dir := t.TempDir()
	before, file := filepath.Join(dir, "before.xlsx"), filepath.Join(dir, "book.xlsx")
	writeText(t, before, string(data))
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		for _, c := range []struct {
			cmd           string
			lost, changed int
			want          string
		}{
			{"set B Data!C2 49", 0, 1, "refresh in Excel"},
			{"do B 'set Data!C2 41' 'set Data!C3 22'", 0, 1, "refresh in Excel"},
			{`script B -e 'workbook.getWorksheet("Data").getRange("B2").setValue(5)'`, 0, 1, "refresh in Excel"},
			{"set B Data!E2 49", 0, 0, ""},
			{"sheet rename B Data Items", 0, 0, ""},
			{"sheet delete B Data", 1, 0, "Change Data Source"},
			{"clear B Data!A1:D10", 1, 0, "Change Data Source"},
			{"sheet delete B Report", 2, 0, "Breakdown"},
		} {
			writeText(t, file, string(data))
			said, code := pivotCommand(t, file, c.cmd+" --json")
			var edit struct{ Change changeReport }
			if code != 0 || json.Unmarshal([]byte(said), &edit) != nil || edit.Change.FeaturesLost != c.lost || edit.Change.FeaturesChanged != c.changed || !strings.Contains(said, c.want) {
				t.Errorf("%s edit %s: exit %d: %s", mode, c.cmd, code, said)
			}
			said, code = runCLI("", "check", file, "--against", before, "--json")
			var got struct{ Summary againstSummary }
			if (code != 0) != (c.lost > 0) || json.Unmarshal([]byte(said), &got) != nil || got.Summary.FeaturesLost != c.lost || got.Summary.FeaturesChanged != c.changed || !strings.Contains(said, c.want) {
				t.Errorf("%s against %s: exit %d: %s", mode, c.cmd, code, said)
			}
			if c.cmd == "sheet delete B Data" {
				if !strings.Contains(said, "pivot-source on 1 pivot table") {
					t.Errorf("wrong unit for a pivot: %s", said)
				}
				if said, code := runCLI("", "check", file); code != 1 || !strings.Contains(said, "Breakdown") || !strings.Contains(said, "source sheet") {
					t.Errorf("check: exit %d: %s", code, said)
				}
			}
		}
	}
}

func TestPivotCopyAndRead(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		file := filepath.Join(t.TempDir(), "book.xlsx")
		writeText(t, file, string(pivotBook(t)))
		for _, cmd := range []string{"info B --json", "peek B Report --json", "query B --schema --json"} {
			if said, code := pivotCommand(t, file, cmd); code != 0 || !strings.Contains(said, "pivot_tables") || !strings.Contains(said, "Breakdown") {
				t.Errorf("%s: %d: %s", cmd, code, said)
			}
		}
		for _, cmd := range []string{"info B", "peek B Report", "query B 'SELECT * FROM Report'", "query B 'SELECT * FROM Report' --json", "query B --table q=Report!B4:C6 'select * from q'", "query B 'SELECT * FROM Report' --into Summary --json", "sheet copy B Report Twin",
			`script B -e 'workbook.getWorksheet("Report").copy()'`} {
			said, code := pivotCommand(t, file, cmd)
			if code != 0 || !strings.Contains(said, "pivot table") || !strings.Contains(said, "Breakdown") || !strings.Contains(said, "stored figures") {
				t.Errorf("%s: exit %d: %s", cmd, code, said)
			}
		}
		for _, cmd := range []string{"rows insert B Twin!1", "set B Twin!C6 10"} {
			if said, code := pivotCommand(t, file, cmd); code != 0 {
				t.Fatal(said)
			}
		}
		wb, err := xlsx.ReadBytes(mustRead(t, file))
		if err != nil {
			t.Fatal(err)
		}
		src, cp := wb.Sheet("Report"), wb.Sheet("Twin")
		if len(src.Pivots) != 1 || src.Pivots[0].Range.String() != "B4:D8" || src.Get(5, 3).Num != 200 || len(cp.Pivots) != 0 || cp.Get(6, 3).Num != 10 {
			t.Errorf("pivots after copy: %+v %+v", src.Pivots, cp.Pivots)
		}
	}
}

func TestPivotHeld(t *testing.T) {
	data := pivotBook(t)
	for _, mode := range []string{"never", "always"} {
		t.Setenv("SHEETS_STREAM", mode)
		state := xlsx.NewState(data)
		run := func(s *xlsx.State, line string) *HeldRun {
			t.Helper()
			steps, err := ParseSteps(line)
			if err != nil {
				t.Fatal(err)
			}
			r, err := RunHeld("book.xlsx", s, steps)
			if err != nil {
				t.Fatal(err)
			}
			return r
		}
		for _, line := range []string{"rows insert Report!1\nset Report!D9 1", "style Report!D8 bold", "set Report!C5 3"} {
			steps, err := ParseSteps(line)
			if err != nil {
				t.Fatal(err)
			}
			if _, err = RunHeld("book.xlsx", state, steps); err == nil || !strings.Contains(err.Error(), "pivot table") {
				t.Errorf("%s: %v", line, err)
			}
		}
		r := run(state, "set Data!B2 4")
		report, err := r.Report()
		if err != nil || !strings.Contains(report, "refresh in Excel") {
			t.Errorf("source edit: %s %v", report, err)
		}
		moved := run(r.After, "rows insert Report!1")
		next := run(moved.After, "set Report!B4 text")
		b, err := next.After.Data()
		if err != nil {
			t.Fatal(err)
		}
		wb, err := xlsx.ReadBytes(b)
		if err != nil {
			t.Fatal(err)
		}
		if got := wb.Sheet("Report").Pivots[0].Range.String(); got != "B5:D9" {
			t.Errorf("after insert: %s", got)
		}
	}
}

func TestPivotSourceByName(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	for _, table := range []bool{false, true} {
		file := filepath.Join(t.TempDir(), "book.xlsx")
		writeText(t, file, string(pivotBook(t)))
		create, drop := "name B Data!A1:D10 Sales", "name B Sales --delete --force"
		if table {
			create, drop = "table add B Data!A1:D10 --name Sales", "table remove B Sales"
		}
		if said, code := pivotCommand(t, file, create); code != 0 {
			t.Fatal(said)
		}
		parts, order := partsOf(t, mustRead(t, file))
		cache := "xl/pivotCache/pivotCacheDefinition1.xml"
		x := parts[cache]
		i := strings.Index(x, "<worksheetSource ")
		if i < 0 {
			t.Fatal(x)
		}
		j := i + strings.IndexByte(x[i:], '>')
		if x[j-1] == '/' {
			j--
		}
		parts[cache] = x[:i] + `<worksheetSource name='Sales'` + x[j:]
		// Cache id alone, without the definition's own relationship.
		order = slices.DeleteFunc(order, func(part string) bool { return strings.HasPrefix(part, "xl/pivotTables/_rels/") })
		writeText(t, file, string(zipOf(t, parts, order)))
		if said, code := pivotCommand(t, file, "set B Data!C3 5"); code != 0 || !strings.Contains(said, "refresh in Excel") {
			t.Errorf("set: exit %d: %s", code, said)
		}
		if said, code := pivotCommand(t, file, drop); code != 0 || !strings.Contains(said, "Breakdown") {
			t.Errorf("remove: exit %d: %s", code, said)
		}
		if said, code := pivotCommand(t, file, "check B --json"); code != 1 || !strings.Contains(said, "pivot-source") {
			t.Errorf("check: exit %d: %s", code, said)
		}
	}
}

// A definition may be linked by absolute path. Its report filters sit
// above the rectangle in location, separated from it by a blank row.
func TestPivotParts(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	parts, order := partsOf(t, pivotBook(t))
	const def = "xl/pivotTables/pivotTable1.xml"
	const rel = "xl/worksheets/_rels/sheet2.xml.rels"
	parts[def] = strings.Replace(parts[def], "<location ", "<location rowPageCount='1' colPageCount='1' ", 1)
	parts[rel] = strings.ReplaceAll(parts[rel], "../pivotTables/", "/xl/pivotTables/")
	data := zipOf(t, parts, order)
	const other = "xl/worksheets/_rels/sheet1.xml.rels"
	parts[other] = parts[rel]
	if !slices.Contains(order, other) {
		order = append(order, other)
	}
	shared := zipOf(t, parts, order)
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		file := filepath.Join(t.TempDir(), "book.xlsx")
		writeText(t, file, string(data))
		if said, code := pivotCommand(t, file, "set B Report!B2 4"); code == 0 || !strings.Contains(said, "Breakdown") {
			t.Errorf("report filter: exit %d: %s", code, said)
		}
		writeText(t, file, string(shared))
		for _, cmd := range []string{"check B", "rows insert B Report!1"} {
			if said, code := pivotCommand(t, file, cmd); code != 1 || !strings.Contains(said, "shares its definition") || !bytes.Equal(shared, mustRead(t, file)) {
				t.Errorf("shared %s: exit %d: %s", cmd, code, said)
			}
		}
	}
}

func TestSweepsBesidePivots(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	for _, suffix := range []string{"", " --json"} {
		file := filepath.Join(t.TempDir(), "book.xlsx")
		writeText(t, file, string(pivotBook(t)))
		run := func(form string) string {
			t.Helper()
			out, code := pivotCommand(t, file, form+suffix)
			if code != 0 || suffix != "" && !json.Valid([]byte(out)) {
				t.Fatalf("%s: %d %s", form, code, out)
			}
			return out
		}
		run("set B Report!F5 East")
		for _, cmd := range []string{"replace B East North", "fmt B"} {
			out := run(cmd)
			if !strings.Contains(out, "skipped") || !strings.Contains(out, "Breakdown") || !strings.Contains(out, "Report") {
				t.Errorf("%s: %s", cmd, out)
			}
			if cmd == "fmt B" && !strings.Contains(out, "Data") {
				t.Errorf("other sheet: %s", out)
			}
			wb, err := xlsx.ReadBytes(mustRead(t, file))
			if err != nil {
				t.Fatal(err)
			}
			sh := wb.Sheet("Report")
			if sh.Get(5, 2).Text != "East" || sh.Get(5, 6).Text != "North" || len(sh.Pivots) != 1 {
				t.Fatalf("%s: %s", cmd, out)
			}
		}
	}
}
