package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"fmt"
	"html"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"sort"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// Excel's own answers: testdata/edits holds workbooks, one edit per sheet,
// and what Excel made of them (scripts/edits_oracle.py). Both editors must
// make the same: each cell's look and formula, rows' heights, columns'
// widths, the ranges of conditional formats and validations, and the Excel
// tables.
func TestEditsAsExcel(t *testing.T) {
	dir := filepath.Join("testdata", "edits")
	b, err := os.ReadFile(filepath.Join(dir, "cases.json"))
	if err != nil {
		t.Fatal(err)
	}
	var cases []oracleCase
	if err := json.Unmarshal(b, &cases); err != nil {
		t.Fatal(err)
	}
	books := map[string][]oracleCase{}
	for _, c := range cases {
		books[c.Book] = append(books[c.Book], c)
	}
	for name, cs := range books {
		want := sheetFacts(t, filepath.Join(dir, name+"-excel.xlsx"))
		for _, editor := range []string{"full", "stream"} {
			t.Run(name+"/"+editor, func(t *testing.T) {
				data, err := os.ReadFile(filepath.Join(dir, name+".xlsx"))
				if err != nil {
					t.Fatal(err)
				}
				path := filepath.Join(t.TempDir(), name+".xlsx")
				for _, c := range cs {
					var ed oracleEditor
					if editor == "full" {
						ed, err = OpenEditorData(path, data)
					} else {
						ed, err = OpenAuto(path, data)
					}
					if err != nil {
						t.Fatal(err)
					}
					if err := c.edit(ed); err != nil {
						t.Fatalf("%s %v: %v", c.Sheet, c.Do, err)
					}
					if data, err = ed.Render(); err != nil {
						t.Fatalf("%s %v: %v", c.Sheet, c.Do, err)
					}
				}
				if err := os.WriteFile(path, data, 0o644); err != nil {
					t.Fatal(err)
				}
				got := sheetFacts(t, path)
				for sheet, facts := range want {
					diffFacts(t, sheet, got[sheet], facts)
				}
			})
		}
	}
}

type oracleCase struct {
	Book, Sheet string
	Do          []any
}

type oracleEditor interface {
	InsertRows(sheet string, at, n int) error
	InsertCols(sheet string, at, n int) error
	ExtendTable(sheet string, body grid.Range, n int)
	Set(sheet string, row, col int, v input.Value) error
	Render() ([]byte, error)
}

type tableColumnEditor interface {
	AddTableColumn(table, name, before, text string) (TableColumn, error)
	DeleteTableColumn(table, name string) (TableColumn, error)
}

func (c oracleCase) edit(ed oracleEditor) error {
	num := func(i int) int { return int(c.Do[i].(float64)) }
	switch c.Do[0] {
	case "rows":
		return ed.InsertRows(c.Sheet, num(1), num(2))
	case "cols":
		return ed.InsertCols(c.Sheet, num(1), num(2))
	case "cutcols":
		full, ok := ed.(interface {
			DeleteCols(sheet string, from, to int) error
		})
		if !ok {
			return fmt.Errorf("no columns deleted")
		}
		return full.DeleteCols(c.Sheet, num(1), num(1)+num(2)-1)
	case "append":
		rows := c.Do[1].([]any)
		if strings.HasSuffix(c.Sheet, "Total") {
			if err := ed.InsertRows(c.Sheet, 6, len(rows)); err != nil {
				return err
			}
		}
		ed.ExtendTable(c.Sheet, grid.Range{R1: 2, C1: 1, R2: 5, C2: 5}, len(rows))
		for i, r := range rows {
			for j, v := range r.([]any) {
				if err := ed.Set(c.Sheet, 6+i, 1+j, oracleValue(v)); err != nil {
					return err
				}
			}
		}
		return nil
	case "tcol":
		full, ok := ed.(tableColumnEditor)
		if !ok {
			return fmt.Errorf("no table columns")
		}
		table := "t" + c.Sheet + "_x"
		if c.Do[1] == "delete" {
			_, err := full.DeleteTableColumn(table, c.Do[2].(string))
			return err
		}
		cols := []string{"Item", "Price", "Margin", "When", "Calc"}
		before := ""
		if num(2) < len(cols) {
			before = cols[num(2)]
		}
		vals := c.Do[4].([]any)
		text, _ := vals[0].(string)
		if _, err := full.AddTableColumn(table, c.Do[3].(string), before, text); err != nil || text != "" {
			return err
		}
		for i, v := range vals {
			if err := ed.Set(c.Sheet, 2+i, 1+num(2), oracleValue(v)); err != nil {
				return err
			}
		}
		return nil
	case "type":
		row, col, _ := grid.ParseCell(c.Do[1].(string))
		return ed.Set(c.Sheet, row, col, oracleValue(c.Do[2]))
	}
	return fmt.Errorf("unknown edit %v", c.Do)
}

func oracleValue(v any) input.Value {
	switch x := v.(type) {
	case float64:
		return input.Value{Kind: grid.Number, Num: x}
	case string:
		if strings.HasPrefix(x, "=") {
			return input.Value{Formula: x[1:]}
		}
		return input.Value{Kind: grid.Text, Text: x}
	}
	return input.Value{}
}

// sheetFacts describes each sheet of a workbook, fact by fact.
func sheetFacts(t *testing.T, path string) map[string]map[string]string {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	wb, layouts, _, err := parse(data)
	if err != nil {
		t.Fatal(err)
	}
	f, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	font, _ := f.GetDefaultFont()
	out := map[string]map[string]string{}
	for _, s := range wb.Sheets {
		facts := map[string]string{}
		out[s.Name] = facts
		for row := 1; row <= 14; row++ {
			if h, _ := f.GetRowHeight(s.Name, row); h > 15.5 {
				facts[fmt.Sprintf("height %d", row)] = fmt.Sprintf("%.0f", h)
			}
			for col := 1; col <= 24; col++ {
				at := grid.CellName(row, col)
				id, err := f.GetCellStyle(s.Name, at)
				if err != nil {
					t.Fatal(err)
				}
				st, err := f.GetStyle(id)
				if err != nil {
					t.Fatal(err)
				}
				look := strings.ReplaceAll(strings.Join(describeStyle(st, font), " "), `\`, "")
				look = strings.ReplaceAll(look, "format=m/d/yyyy", "format=yyyy-mm-dd")
				if look != "" {
					facts[at+" look"] = strings.ReplaceAll(look, `"$"`, "$")
				}
				if c := s.Get(row, col); c.Formula != "" {
					facts[at+" formula"] = c.Formula
				}
			}
		}
		for col := 1; col <= 24; col++ {
			if w, _ := f.GetColWidth(s.Name, grid.ColName(col)); w > 15 {
				facts["width "+grid.ColName(col)] = fmt.Sprintf("%.0f", w)
			}
		}
		b, err := readPart(data, s.Name)
		if err != nil {
			t.Fatal(err)
		}
		sec, _ := condsIn(b)
		if cfs, err := condFormats(sec.xml(), s.Name, nil); err == nil {
			for _, cf := range cfs {
				facts["cond "+cf.Range] = cf.Rule
			}
		}
		if dvs, err := f.GetDataValidations(s.Name); err == nil {
			for _, dv := range dvs {
				facts["validation "+dv.Sqref] = dv.Formula1
			}
		}
		for _, tb := range layouts[s.Name].tables {
			facts["table "+tb.name] = fmt.Sprint(tb.ref, tb.totals, strings.Join(columnNames(tb.xml), ","), strings.Join(calculatedFormulas(tb.xml), ","))
		}
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	for _, zf := range zr.File {
		if !strings.HasPrefix(zf.Name, "xl/charts/chart") {
			continue
		}
		for _, m := range regexp.MustCompile(`<(?:c:)?f>([^<]*)</`).FindAllStringSubmatch(zipText(t, zf), -1) {
			ref := strings.ReplaceAll(html.UnescapeString(m[1]), "'", "") // as openpyxl and Excel quote it
			sheet, r, _ := strings.Cut(ref, "!")
			if out[sheet] != nil {
				out[sheet]["chart "+strings.Split(r, "$")[1]] = r
			}
		}
	}
	for _, n := range f.GetDefinedName() {
		if facts := out[strings.TrimPrefix(n.Name, "n")]; facts != nil {
			facts["name "+n.Name] = strings.ReplaceAll(n.RefersTo, "'", "")
		}
	}
	return out
}

func zipText(t *testing.T, zf *zip.File) string {
	t.Helper()
	r, err := zf.Open()
	if err != nil {
		t.Fatal(err)
	}
	defer r.Close()
	b, err := io.ReadAll(r)
	if err != nil {
		t.Fatal(err)
	}
	return string(b)
}

func readPart(data []byte, sheet string) ([]byte, error) {
	p, parts, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	return p.read(parts[sheet])
}

// oracleApart are facts not held against the recording, and why.
var oracleApart = map[string]string{
	"TAdd E6 formula":    "sheets write fills the calculated column, not the editor (tables_rows.txtar)",
	"TAdd E7 formula":    "as above",
	"FGrow E6 formula":   "as above",
	"FGrow J13 formula":  "Excel's API puts the row in, moving what is below down; sheets writes it where nothing is",
	"TAddTotal height 6": "added through the API, which gives no height; sheets inserts a row, as Excel's Tab key does",
	// Excel driven by a program does not extend formats to a value written;
	// typed in by a person it does, which only its documentation says.
	"Value look": "extend data range formats", "Below look": "as above", "Beside look": "as above",
	"Formula look":             "a formula written alone takes no look here",
	"Formula table tFormula_x": "Excel makes a total written right below a table its total row; sheets leaves it a formula",
	"Right table tRight_x":     "a value beside a table's rows, without a header: Excel adds Column1, sheets does not",
}

func diffFacts(t *testing.T, sheet string, got, want map[string]string) {
	t.Helper()
	keys := map[string]bool{}
	for k := range got {
		keys[k] = true
	}
	for k := range want {
		keys[k] = true
	}
	var all []string
	for k := range keys {
		if got[k] != want[k] {
			all = append(all, k)
		}
	}
	sort.Strings(all)
	for _, k := range all {
		if why := oracleApart[sheet+" "+k]; why != "" || oracleApart[sheet+" "+strings.Fields(k)[len(strings.Fields(k))-1]] != "" {
			continue
		}
		t.Errorf("%s: %s is %q, Excel's %q", sheet, k, got[k], want[k])
	}
}
