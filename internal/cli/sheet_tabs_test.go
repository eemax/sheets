package cli

import (
	"bytes"
	"encoding/xml"
	"html"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestSheetCopyModule(t *testing.T) {
	src := followBook(t, func(f *excelize.File) error {
		name := "DataModule"
		return f.SetSheetProps("Data", &excelize.SheetPropsOptions{CodeName: &name})
	})
	parts, order := partsOf(t, mustRead(t, src))
	const module = "xl/vbaProject.bin"
	parts[module] = "inert test data"
	parts["xl/_rels/workbook.xml.rels"] = strings.Replace(parts["xl/_rels/workbook.xml.rels"], "</Relationships>", `<Relationship Id="rIdVBA" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>`, 1)
	parts["[Content_Types].xml"] = strings.Replace(parts["[Content_Types].xml"], "</Types>", `<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>`, 1)
	withModule := zipOf(t, parts, append(order, module))
	bothEditors(t, withModule, [][]string{
		{"sheet", "copy", "BOOK", "Data", "Copy"},
		{"sheet", "copy", "BOOK", "Data", "Brought", "--from", src},
		{"script", "BOOK", "-e", `workbook.getWorksheet("Data").copy()`},
	}, func(t *testing.T, said string, got map[string]string) {
		if strings.Count(said, "VBA code name") != 3 {
			t.Errorf("missing VBA notice: %s", said)
		}
		if got[module] != parts[module] {
			t.Error("VBA project changed")
		}
		for part, b := range got {
			if strings.HasPrefix(part, "xl/worksheets/") && strings.Contains(b, `codeName=`) != (part == "xl/worksheets/sheet1.xml") {
				t.Errorf("%s has the wrong code name: %s", part, b)
			}
		}
		if !strings.Contains(got["xl/worksheets/sheet1.xml"], `codeName="DataModule"`) {
			t.Error("the original lost its code name")
		}
	})
}

func TestNamedSheetSpan(t *testing.T) {
	src := followBook(t, func(f *excelize.File) error {
		if _, err := f.NewSheet("Last day"); err != nil {
			return err
		}
		return f.SetDefinedName(&excelize.DefinedName{Name: "Report", RefersTo: `SUM('Data:Last day'!$A$1)`})
	})
	bothEditors(t, mustRead(t, src), [][]string{
		{"sheet", "rename", "BOOK", "Data", "Day one"},
		{"sheet", "rename", "BOOK", "Last day", "O'Brien"},
	}, func(t *testing.T, _ string, got map[string]string) {
		if !strings.Contains(html.UnescapeString(got["xl/workbook.xml"]), `SUM('Day one:O''Brien'!$A$1)`) {
			t.Errorf("bad name: %s", got["xl/workbook.xml"])
		}
	})
	refuseTabEdits(t, src, "3-D reference", [][]string{
		{"sheet", "move", "BOOK", "Data", "--last"},
		{"sheet", "delete", "BOOK", "Last day", "--force"},
	})
}

func TestChartTabs(t *testing.T) {
	src := followBook(t, func(f *excelize.File) error {
		if err := f.AddChartSheet("CS1", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Values: "Data!$C$2:$C$10"}}}); err != nil {
			return err
		}
		_, err := f.NewSheet("Last")
		return err
	})
	check := func(cmds [][]string, active int, hidden string) {
		t.Helper()
		bothEditors(t, mustRead(t, src), cmds, func(t *testing.T, said string, got map[string]string) {
			var book struct {
				View struct {
					Active int `xml:"activeTab,attr"`
				} `xml:"bookViews>workbookView"`
				Sheets []struct {
					Name  string `xml:"name,attr"`
					State string `xml:"state,attr"`
				} `xml:"sheets>sheet"`
			}
			if err := xml.Unmarshal([]byte(got["xl/workbook.xml"]), &book); err != nil {
				t.Fatal(err)
			}
			if book.View.Active != active || len(book.Sheets) != 3 {
				t.Error(got["xl/workbook.xml"])
			}
			for _, s := range book.Sheets {
				if (s.State == "hidden") != slices.Contains(strings.Fields(hidden), s.Name) {
					t.Errorf("%s: %s; %s", s.Name, s.State, said)
				}
			}
			for i, part := range []string{"xl/worksheets/sheet1.xml", "xl/chartsheets/sheet2.xml", "xl/worksheets/sheet3.xml"} {
				if got[part] == "" {
					t.Errorf("missing %s", part)
					continue
				}
				if active != 0 {
					selected := strings.Contains(got[part], `tabSelected="true"`) || strings.Contains(got[part], `tabSelected="1"`)
					if selected != (i == active) {
						t.Errorf("wrong selection for %s: %s", part, got[part])
					}
				}
			}
		})
	}
	hideData := []string{"sheet", "hide", "BOOK", "Data"}
	hideChart := []string{"sheet", "hide", "BOOK", "CS1"}
	check([][]string{{"sheet", "hide", "BOOK", "Last"}}, 0, "Last")
	check([][]string{hideData}, 1, "Data")
	check([][]string{hideData, hideChart}, 2, "Data CS1")
	check([][]string{hideChart, {"sheet", "show", "BOOK", "cs1"}}, 0, "")
	refuseTabEdits(t, src, "chart sheet", [][]string{
		{"sheet", "delete", "BOOK", "CS1", "--force"},
		{"sheet", "copy", "BOOK", "cs1", "Twin"},
		{"render", "BOOK", "cs1"},
		{"read", "BOOK", "CS1!A1"},
		{"set", "BOOK", "CS1!A1", "4"},
	})
	refuseTabEdits(t, src, "visible sheet", [][]string{
		{"do", "BOOK", "sheet hide Data", "sheet hide Last", "sheet hide CS1"},
		{"do", "BOOK", "sheet hide Data", "sheet hide CS1", "sheet delete Last"},
	})
}

func refuseTabEdits(t *testing.T, src, why string, cmds [][]string) {
	t.Helper()
	t.Setenv("SHEETS_UNDO", "off")
	data := mustRead(t, src)
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		p := filepath.Join(t.TempDir(), "book.xlsx")
		writeText(t, p, string(data))
		for _, cmd := range cmds {
			args := slices.Clone(cmd)
			args[slices.Index(args, "BOOK")] = p
			if out, code := runCLI("", args...); code == 0 || !strings.Contains(out, why) || !bytes.Equal(mustRead(t, p), data) {
				t.Errorf("%s %v: want refusal (%s) and no change; got %s", mode, cmd, why, out)
			}
		}
	}
}
