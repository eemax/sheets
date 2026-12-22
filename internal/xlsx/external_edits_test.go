package xlsx

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"maps"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

type linkEditor interface {
	fixEditor
	Save(dryRun bool) error
	InsertRows(string, int, int) error
	InsertCols(string, int, int) error
	SetName(name, sheet, ref, comment string) (NameChange, error)
	RenameName(name, sheet, to string) (NameChange, error)
	AddTableColumn(table, name, before, formula string) (TableColumn, error)
	DeleteTableColumn(table, name string) (TableColumn, error)
}

// linkedTableParts is linkedParts with this workbook's table Sales grown to
// C1:F4 of Rates: Units, Linked and Table, whose formulas read the closed
// workbook, and Last. The stored results are ones the kept values do not give.
func linkedTableParts(t *testing.T, calc string) []byte {
	t.Helper()
	data := linkedParts(t, linkedCells, calc)
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	must(t, err)
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, f := range zr.File {
		r, err := f.Open()
		must(t, err)
		b, err := io.ReadAll(r)
		must(t, err)
		s := string(b)
		switch f.Name {
		case "xl/worksheets/sheet2.xml":
			rows := `<row r="1"><c r="A1"><v>1000</v></c>`
			for i, h := range []string{"Units", "Linked", "Table", "Last"} {
				rows += fmt.Sprintf(`<c r="%s1" t="inlineStr"><is><t>%s</t></is></c>`, grid.ColName(3+i), h)
			}
			rows += `</row>`
			for r := 2; r <= 4; r++ {
				a := ""
				if r == 2 {
					a = `<c r="A2"><v>2000</v></c>`
				}
				units := []int{0, 0, 5, 0, 0}[r] // together the 5 linkedParts has
				rows += fmt.Sprintf(`<row r="%d">%s<c r="C%d"><v>%d</v></c><c r="D%d"><f>[1]Rates!$D$2+SUM([1]Rates!D2:D4)+%d</f><v>%d</v></c><c r="E%d"><f>SUM([1]!Sales[Units])</f><v>42</v></c><c r="F%d"><v>%d</v></c></row>`, r, a, r, units, r, r, 500+r, r, r, r)
			}
			i, j := strings.Index(s, "<sheetData>"), strings.Index(s, "</sheetData>")
			s = s[:i] + "<sheetData>" + rows + s[j:]
		case "xl/tables/table1.xml":
			i := strings.Index(s, ` ref="C1:C2"`)
			s = s[:i] + ` ref="C1:F4"><autoFilter ref="C1:F4"/><tableColumns count="4"><tableColumn id="1" name="Units"/><tableColumn id="2" name="Linked"/>` +
				`<tableColumn id="3" name="Table"><calculatedColumnFormula>SUM([1]!Sales[Units])</calculatedColumnFormula></tableColumn><tableColumn id="4" name="Last"/></tableColumns></table>`
		}
		w, err := zw.Create(f.Name)
		must(t, err)
		w.Write([]byte(s))
	}
	must(t, zw.Close())
	return out.Bytes()
}

// Names, columns of a table and rows it takes in leave the results that read
// a closed workbook as Excel stored them, wherever their formulas go: only
// what reads a cell the edit changed is worked out again.
func TestLinksThroughEdits(t *testing.T) {
	onS := map[string]float64{"B1": 14, "B2": 100, "B4": 101, "B6": 42, "B10": 1, "B12": 42, "B13": 100, "B15": 9, "B18": 47}
	set := func(e linkEditor, sheet, ref, v string) error {
		r, c, _ := grid.ParseCell(ref)
		return e.Set(sheet, r, c, input.Parse(v, false))
	}
	name := func(_ NameChange, err error) error { return err }
	column := func(_ TableColumn, err error) error { return err }
	for _, tt := range []struct {
		name    string
		edit    func(linkEditor) error
		linked  string            // where the table's Linked column is after it ("" for gone)
		table   string            // and its Table column
		first   int               // the row its first data row is on
		reached string            // cells of S the edit reaches, with what they come to
		texts   map[string]string // formulas after it
	}{
		{name: "name added", edit: func(e linkEditor) error { return name(e.SetName("Extra", "", "S!$A$1", "")) }},
		{name: "name renamed", edit: func(e linkEditor) error { return name(e.RenameName("Euro", "", "Kurs")) }, texts: map[string]string{"B13": "Kurs*A1"}},
		{name: "table column added at the end", edit: func(e linkEditor) error { return column(e.AddTableColumn("Sales", "Net", "", "=[@Units]*2")) }},
		{name: "table column added before", edit: func(e linkEditor) error { return column(e.AddTableColumn("Sales", "Net", "Linked", "=[@Units]*2")) }, linked: "E", table: "F"},
		{name: "table column added, reading the other's table", edit: func(e linkEditor) error {
			return column(e.AddTableColumn("Sales", "Net", "Linked", "=SUM([1]!Sales[Units])"))
		}, linked: "E", table: "F"},
		{name: "table column deleted after", edit: func(e linkEditor) error { return column(e.DeleteTableColumn("Sales", "Last")) }},
		{name: "table column deleted before", edit: func(e linkEditor) error { return column(e.DeleteTableColumn("Sales", "Linked")) }, linked: "-", table: "D"},
		{name: "table column deleted that the closed table has too", edit: func(e linkEditor) error { return column(e.DeleteTableColumn("Sales", "Units")) }, linked: "C", table: "D", reached: "B14 B18",
			texts: map[string]string{"B14": "SUM(Rates!A1:A2,#REF!)+[1]Rates!A1", "B18": "SUM([1]!Sales[Units])+SUM(#REF!)"}},
		{name: "header renamed that the closed table has too", edit: func(e linkEditor) error { return set(e, "Rates", "C1", "Pieces") },
			texts: map[string]string{"B14": "SUM(Rates!A1:A2,Sales[Pieces])+[1]Rates!A1", "B18": "SUM([1]!Sales[Units])+SUM(Sales[Pieces])"}},
		{name: "row typed below the table", edit: func(e linkEditor) error { return set(e, "Rates", "F5", "9") }, reached: "B18"},
		{name: "row put in the table's middle", edit: func(e linkEditor) error { return e.InsertRows("Rates", 3, 1) }, reached: "B18"},
		{name: "row put in above the table", edit: func(e linkEditor) error { return e.InsertRows("Rates", 1, 1) }, first: 3},
		{name: "column put in before the table", edit: func(e linkEditor) error { return e.InsertCols("Rates", 2, 1) }, linked: "E", table: "F"},
	} {
		for _, calc := range []string{"", ` fullCalcOnLoad="1"`} {
			t.Run(tt.name+calc, func(t *testing.T) {
				bothEditors(t, func(t *testing.T) {
					data := linkedTableParts(t, calc)
					path := filepath.Join(t.TempDir(), "l.xlsx")
					must(t, os.WriteFile(path, data, 0o644))
					run := func(edit func(linkEditor) error) *grid.Workbook {
						t.Helper()
						data, err := os.ReadFile(path)
						must(t, err)
						var e linkEditor
						if os.Getenv("SHEETS_STREAM") == "never" {
							e, err = OpenEditorData(path, data)
						} else {
							e, err = OpenAuto(path, data)
						}
						must(t, err)
						defer e.Close()
						must(t, edit(e))
						must(t, e.Save(false))
						out, err := os.ReadFile(path)
						must(t, err)
						wb, err := ReadBytes(out)
						must(t, err)
						return wb
					}
					holds := func(step string, wb *grid.Workbook, sheet, ref string, want float64) {
						t.Helper()
						r, c, _ := grid.ParseCell(ref)
						if v := wb.Sheet(sheet).Get(r, c); v.Kind != grid.Number || v.Num != want {
							t.Errorf("%s: %s!%s (=%s) holds %+v, want %g", step, sheet, ref, v.Formula, v, want)
						}
					}
					still := func(step string, wb *grid.Workbook) {
						t.Helper()
						for ref, want := range onS {
							if !strings.Contains(tt.reached, ref) {
								holds(step, wb, "S", ref, want)
							}
						}
						linked, table, first := "D", "E", 2
						if tt.linked != "" {
							linked, table = tt.linked, tt.table
						}
						if tt.first > 0 {
							first = tt.first
						}
						for i := range 3 {
							r := first + i
							if strings.Contains(tt.name, "middle") && i > 0 {
								r++
							}
							if linked != "-" {
								holds(step, wb, "Rates", fmt.Sprint(linked, r), float64(502+i))
								_, c, _ := grid.ParseCell(linked + "1")
								if got, want := wb.Sheet("Rates").Get(r, c).Formula, fmt.Sprintf("[1]Rates!$D$2+SUM([1]Rates!D2:D4)+%d", 2+i); got != want {
									t.Errorf("%s: %s%d is =%s, want =%s", step, linked, r, got, want)
								}
							}
							holds(step, wb, "Rates", fmt.Sprint(table, r), 42)
						}
						texts := map[string]string{"B1": "[1]Rates!A1*A1", "B6": "SUM([1]!Sales[Units])*A1"}
						maps.Copy(texts, tt.texts)
						for ref, want := range texts {
							r, c, _ := grid.ParseCell(ref)
							if got := wb.Sheet("S").Get(r, c).Formula; got != want {
								t.Errorf("%s: %s is =%s, want =%s", step, ref, got, want)
							}
						}
					}
					still("edited", run(tt.edit))
					still("then set", run(func(e linkEditor) error { return set(e, "S", "A36", "1") }))
				})
			})
		}
	}
}
