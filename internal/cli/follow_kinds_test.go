package cli

import (
	"maps"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// kindEdit is a later version of a workbook, and what the report on it says.
type kindEdit struct {
	name string
	// what the later version differs in: commands, or a part rewritten.
	cmds [][]string
	part string
	was  string
	now  string
	says []string // of the report; none: nothing lost, changed or unexplained
}

func runKinds(t *testing.T, b string, edits []kindEdit) {
	t.Helper()
	t.Setenv("SHEETS_UNDO", "off")
	for _, c := range edits {
		t.Run(c.name, func(t *testing.T) {
			p := filepath.Join(t.TempDir(), "after.xlsx")
			writeText(t, p, string(mustRead(t, b)))
			if c.part != "" {
				q := filepath.Join(t.TempDir(), "was.xlsx")
				writeText(t, q, string(mustRead(t, b)))
				done := false
				rewriteParts(t, q, p, func(name string, b []byte) []byte {
					if name != c.part || !strings.Contains(string(b), c.was) {
						return b
					}
					done = true
					return []byte(strings.Replace(string(b), c.was, c.now, 1))
				})
				if !done {
					t.Fatalf("%s holds no %s: %s", c.part, c.was, followPart(t, b, c.part))
				}
			}
			for _, cmd := range c.cmds {
				args := append([]string{}, cmd...)
				for i := range args {
					if args[i] == "" {
						args[i] = p
					}
				}
				if out, code := runCLI("", args...); code != 0 {
					t.Fatal(out)
				}
			}
			r, _ := against(t, p, b)
			out, code := runCLI("", "check", p, "--against", b)
			if len(c.says) == 0 && len(r.FeaturesLost)+len(r.FeaturesChanged)+len(r.Unexplained) > 0 {
				t.Errorf("exit %d, and nothing should be said:\n%s", code, out)
			}
			if len(c.says) > 0 && len(r.FeaturesLost)+len(r.FeaturesChanged) == 0 {
				t.Errorf("silent (exit %d):\n%s", code, out)
			}
			for _, w := range c.says {
				if !strings.Contains(out, w) {
					t.Errorf("want %q (exit %d):\n%s", w, code, out)
				}
			}
		})
	}
}

// Rules broken, shrunk, moved: of each sort, and not when the lines or a
// table's growth account for it.
func TestFollowAgainstRules(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		id, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
		if err != nil {
			return err
		}
		if err := f.SetConditionalFormat("Data", "B2:B10", []excelize.ConditionalFormatOptions{{Type: "cell", Criteria: ">", Value: "$D$2", Format: &id}}); err != nil {
			return err
		}
		if err := f.SetConditionalFormat("Data", "D2:D10", []excelize.ConditionalFormatOptions{{Type: "3_color_scale", Criteria: "=", MinType: "min", MidType: "percentile", MidValue: "50", MaxType: "max", MinColor: "#FF0000", MidColor: "#FFFF00", MaxColor: "#00FF00"}}); err != nil {
			return err
		}
		custom := excelize.NewDataValidation(true)
		custom.Sqref = "A2:A10"
		custom.Type = "custom"
		custom.Formula1 = "C2>0"
		if err := f.AddDataValidation("Data", custom); err != nil {
			return err
		}
		list := excelize.NewDataValidation(true)
		list.Sqref = "B2:B10"
		list.SetSqrefDropList("$C$2:$C$5")
		return f.AddDataValidation("Data", list)
	})
	const sheet = "xl/worksheets/sheet1.xml"
	runKinds(t, b, []kindEdit{
		{name: "validation and list lose their column", cmds: [][]string{{"cols", "delete", "", "Data!C"}}, says: []string{"2 features lost", "#REF!"}},
		{name: "threshold and scale lose their column", cmds: [][]string{{"cols", "delete", "", "Data!D"}}, says: []string{"2 features lost", "is there, but broken: cellIs greaterThan #REF!"}},
		{name: "scale shrunk", part: sheet, was: `sqref="D2:D10"`, now: `sqref="D2:D4"`, says: []string{"0 features lost (1 changed)", "D2:D4"}},
		{name: "validation shrunk", part: sheet, was: `sqref="A2:A10"`, now: `sqref="A2:A3"`, says: []string{"0 features lost (1 changed)", "A2:A3"}},
		{name: "scale on another column", part: sheet, was: `sqref="D2:D10"`, now: `sqref="C2:C10"`, says: []string{"C2:C10"}},
		{name: "first row left out", part: sheet, was: `sqref="D2:D10"`, now: `sqref="D3:D10"`, says: []string{"D3:D10"}},
		{name: "rows deleted", cmds: [][]string{{"rows", "delete", "", "Data!4:5"}}},
		{name: "rows and columns put in", cmds: [][]string{{"rows", "insert", "", "Data!4"}, {"cols", "insert", "", "Data!A"}}},
		{name: "sheet renamed twice", cmds: [][]string{{"sheet", "rename", "", "Data", "A"}, {"sheet", "rename", "", "A", "B"}}},
	})
}

// Charts and sparklines that read other cells, of each part they read.
func TestFollowAgainstDrawn(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if err := f.AddChart("Data", "F5", &excelize.Chart{Type: excelize.Col, Series: []excelize.ChartSeries{
			{Name: "Data!$C$1", Categories: "Data!$A$2:$A$10", Values: "Data!$C$2:$C$10"},
			{Name: "Data!$D$1", Categories: "Data!$A$2:$A$10", Values: "Data!$D$2:$D$10"}}}); err != nil {
			return err
		}
		return f.AddSparkline("Data", &excelize.SparklineOptions{Location: []string{"F2", "F3"}, Range: []string{"Data!B2:D2", "Data!B3:D3"}})
	})
	const chart, sheet = "xl/charts/chart1.xml", "xl/worksheets/sheet1.xml"
	runKinds(t, b, []kindEdit{
		{name: "categories", part: chart, was: `Data!$A$2:$A$10`, now: `Data!$B$2:$B$10`, says: []string{"0 features lost (1 changed)", "$B$2:$B$10"}},
		{name: "series name", part: chart, was: `Data!$C$1`, now: `Data!$D$1`, says: []string{"0 features lost (1 changed)"}},
		{name: "a series shorter", part: chart, was: `Data!$D$2:$D$10`, now: `Data!$D$2:$D$9`, says: []string{"0 features lost (1 changed)", "$D$9"}},
		{name: "one series gone with its column", cmds: [][]string{{"cols", "delete", "", "Data!D"}}, says: []string{"chart"}},
		{name: "both", cmds: [][]string{{"cols", "delete", "", "Data!C:D"}}, says: []string{"feature", "lost", "chart"}},
		{name: "sparkline draws the row below", part: sheet, was: `Data!B2:D2`, now: `Data!B3:D3`, says: []string{"0 features lost (1 changed)", "B3:D3"}},
		{name: "sparkline draws nothing", part: sheet, was: `Data!B2:D2`, now: `Data!#REF!`, says: []string{"1 feature lost"}},
		{name: "rows and sort", cmds: [][]string{{"rows", "insert", "", "Data!4"}, {"cols", "insert", "", "Data!B"}}},
		{name: "rows deleted", cmds: [][]string{{"rows", "delete", "", "Data!2"}}, says: []string{"1 feature lost", "sparkline", "Data!F2"}},
	})
}

// Things that go without a word when another tool saves the file.
func TestFollowAgainstDropped(t *testing.T) {
	data := placesBook(t)
	b := filepath.Join(t.TempDir(), "before.xlsx")
	writeText(t, b, string(data))
	parts, order := partsOf(t, data)
	for name, c := range map[string]struct{ part, re, says string }{
		"link":       {"xl/worksheets/sheet2.xml", `(?s)<hyperlinks>.*?</hyperlinks>`, "link"},
		"breaks":     {"xl/worksheets/sheet1.xml", `(?s)<rowBreaks.*?</rowBreaks>`, "page_break"},
		"protected":  {"xl/worksheets/sheet1.xml", `(?s)<protectedRanges>.*?</protectedRanges>`, "protected_range"},
		"scenarios":  {"xl/worksheets/sheet1.xml", `(?s)<scenarios.*?</scenarios>`, "scenario"},
		"filter":     {"xl/worksheets/sheet3.xml", `(?s)<autoFilter.*?</autoFilter>`, "filter"},
		"sparklines": {"xl/worksheets/sheet1.xml", `(?s)<x14:sparklineGroups.*?</x14:sparklineGroups>`, "sparkline"},
	} {
		t.Run(name, func(t *testing.T) {
			now := replaceIn(t, parts, c.part, c.re)
			p := filepath.Join(t.TempDir(), "after.xlsx")
			writeText(t, p, string(zipOf(t, now, order)))
			r, _ := against(t, p, b)
			if len(r.FeaturesLost) == 0 || r.FeaturesLost[0].Kind != c.says {
				t.Errorf("want a %s lost: %+v", c.says, r.FeaturesLost)
			}
		})
	}
}

// Sheets renamed around: three of them, two that swap names, one renamed and
// one added under its old name's likeness.
func TestFollowAgainstRenames(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		for i, s := range []string{"Sum", "Plan"} {
			if _, err := f.NewSheet(s); err != nil {
				return err
			}
			if err := f.SetCellFormula(s, "A1", []string{"SUM(Data!C2:C10)", "Sum!A1*2"}[i]); err != nil {
				return err
			}
			if err := f.SetCellValue(s, "B1", s+" of the year"); err != nil {
				return err
			}
			if err := f.AddChart(s, "D2", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Values: "Data!$C$2:$C$10"}}}); err != nil {
				return err
			}
		}
		return nil
	})
	if out, code := runCLI("", "check", b, "--fix"); code != 0 {
		t.Fatal(out)
	}
	ren := func(a, b string) []string { return []string{"sheet", "rename", "", a, b} }
	runKinds(t, b, []kindEdit{
		{name: "three", cmds: [][]string{ren("Data", "D"), ren("Sum", "S"), ren("Plan", "P")}},
		{name: "swapped", cmds: [][]string{ren("Sum", "x"), ren("Plan", "Sum"), ren("x", "Plan")}},
		{name: "renamed and rows", cmds: [][]string{ren("Data", "D"), ren("Sum", "S"), {"rows", "insert", "", "D!3"}}},
	})
}

// A table's rows deleted at its top, middle and end, then sorted either way.
func TestFollowAgainstDeletesThenSort(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if err := f.SetCellFormula("Data", "F1", "SUM(Tb[W])"); err != nil {
			return err
		}
		return f.AddTable("Data", &excelize.Table{Range: "A1:D10", Name: "Tb"})
	})
	if out, code := runCLI("", "check", b, "--fix"); code != 0 {
		t.Fatal(out)
	}
	for _, rows := range []string{"Data!2", "Data!5:6", "Data!10", "Data!9:10"} {
		for _, dir := range []string{"W:desc", "Region"} {
			t.Run(rows+" "+dir, func(t *testing.T) {
				followClean(t, b, []string{"rows", "delete", "", rows}, []string{"sort", "", "Tb", dir})
			})
		}
	}
}

// Workbooks with a chart sheet take every edit of lines and sheets.
func TestFollowChartSheetEdits(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if err := f.AddChartSheet("Graph", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Values: "Data!$C$2:$C$10"}}}); err != nil {
			return err
		}
		_, err := f.NewSheet("Last")
		return err
	})
	const chart = "charts/chart1.xml$"
	followRun(t, b, []followCase{
		{"rows delete", []string{"rows", "delete", "Data!3"}, chart, `Data!$C$2:$C$9`},
		{"cols insert", []string{"cols", "insert", "Data!B"}, chart, `Data!$D$2:$D$10`},
		{"cols delete", []string{"cols", "delete", "Data!B"}, chart, `Data!$B$2:$B$10`},
		{"move cells", []string{"move", "Data!C1:C10", "Last!A1"}, chart, `Last!$A$2:$A$10`},
		{"rename", []string{"sheet", "rename", "Data", "New"}, chart, `New!$C$2:$C$10`},
		{"copy", []string{"sheet", "copy", "Data", "Again"}, chart, `Data!$C$2:$C$10`},
		{"delete another", []string{"sheet", "delete", "Last"}, chart, `Data!$C$2:$C$10`},
	})
}

// Names of a table's columns, its data and all of it go on being that.
func TestFollowTableNames(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		return f.AddTable("Data", &excelize.Table{Range: "A1:D10", Name: "Tb"})
	})
	bothEditors(t, mustRead(t, b), [][]string{{"name", "BOOK", "Tb[[W]:[X]]", "Two"}, {"name", "BOOK", "Tb[#Data]", "Rows"}, {"name", "BOOK", "Tb[#All]", "All"}, {"name", "BOOK", "Data!C2:C5", "Four"},
		{"set", "BOOK", "Data!A11", "new"}, {"set", "BOOK", "Data!F1", "=ROWS(Two)", "Data!F2", "=ROWS(Rows)", "Data!F3", "=ROWS(All)", "Data!F4", "=ROWS(Four)"}, {"read", "BOOK", "Data!F1:F4", "--format", "tsv"}},
		func(t *testing.T, said string, _ map[string]string) {
			got := strings.Fields(said[strings.LastIndex(said, "Data!F4"):])
			if s := strings.Join(got, " "); !strings.Contains(s, "10 10 11 4") {
				t.Errorf("want 10 10 11 4: %s", s)
			}
		})
}

// replaceIn takes what re finds out of one part.
func replaceIn(t *testing.T, parts map[string]string, part, re string) map[string]string {
	t.Helper()
	now := maps.Clone(parts)
	now[part] = regexp.MustCompile(re).ReplaceAllString(parts[part], "")
	if now[part] == parts[part] {
		t.Fatalf("%s holds nothing like %s", part, re)
	}
	return now
}

// A sheet replaced by another laid out like it, reading other columns, is one
// removed and one added; not even when rows came to what they read.
func TestFollowAgainstReplaced(t *testing.T) {
	book := func(name, title string, cols [2]string, rows int) string {
		return followBook(t, func(f *excelize.File) error {
			if _, err := f.NewSheet(name); err != nil {
				return err
			}
			if err := f.SetCellValue(name, "A1", title); err != nil {
				return err
			}
			for r := 2; r <= 9; r++ {
				at := strconv.Itoa(r)
				if err := f.SetCellFormula(name, "A"+at, "Data!"+cols[0]+at); err != nil {
					return err
				}
				if err := f.SetCellFormula(name, "B"+at, "Data!"+cols[1]+at+"*2"); err != nil {
					return err
				}
			}
			if rows > 0 {
				return f.SetCellValue("Data", "A"+strconv.Itoa(10+rows), "more")
			}
			return nil
		})
	}
	b := book("Costs", "What it costs", [2]string{"A", "B"}, 0)
	for rows := range 2 {
		p := book("Sales", "What it sells", [2]string{"C", "D"}, rows)
		out, _ := runCLI("", "check", p, "--against", b)
		if !strings.Contains(out, "sheet removed: Costs") || !strings.Contains(out, "sheet added: Sales") || strings.Contains(out, "renamed") {
			t.Errorf("%d rows more: %s", rows, out)
		}
	}
}

func TestLostSparklineAtEditAndComparison(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if _, err := f.NewSheet("Report"); err != nil {
			return err
		}
		return f.AddSparkline("Report", &excelize.SparklineOptions{Location: []string{"B1"}, Range: []string{"Data!B2:B4"}})
	})
	p := filepath.Join(t.TempDir(), "copy.xlsx")
	writeText(t, p, string(mustRead(t, b)))
	edit, exit := runCLI("", "sheet", "delete", p, "Data")
	check, code := runCLI("", "check", p, "--against", b)
	if exit != 0 || code != 1 {
		t.Fatalf("edit %d %s, check %d %s", exit, edit, code, check)
	}
	for _, out := range []string{edit, check} {
		for _, want := range []string{"1 feature lost", "Report!B1", "draws nothing"} {
			if !strings.Contains(out, want) {
				t.Errorf("missing %q in %s", want, out)
			}
		}
	}
}
