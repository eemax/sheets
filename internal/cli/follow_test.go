package cli

import (
	"archive/zip"
	"io"
	"path/filepath"
	"regexp"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// followPart reads the parts whose name matches re, joined.
func followPart(t *testing.T, path, re string) string {
	t.Helper()
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	var out strings.Builder
	for _, zf := range zr.File {
		if regexp.MustCompile(re).MatchString(zf.Name) {
			r, _ := zf.Open()
			b, _ := io.ReadAll(r)
			r.Close()
			out.Write(b)
		}
	}
	return out.String()
}

// followBook is ten rows of data (Data) with a total, and build's addition.
func followBook(t *testing.T, build func(f *excelize.File) error) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetSheetName("Sheet1", "Data"); err != nil {
		t.Fatal(err)
	}
	for r := 1; r <= 10; r++ {
		row := []any{"r", r, r * 10, r * 100}
		if r == 1 {
			row = []any{"K", "Region", "W", "X"}
		}
		cell, _ := excelize.CoordinatesToCellName(1, r)
		if err := f.SetSheetRow("Data", cell, &row); err != nil {
			t.Fatal(err)
		}
	}
	if err := build(f); err != nil {
		t.Fatal(err)
	}
	p := filepath.Join(t.TempDir(), "before.xlsx")
	if err := f.SaveAs(p); err != nil {
		t.Fatal(err)
	}
	return p
}

type followCase struct {
	about string
	args  []string // after the file
	part  string
	want  string // must be in the part
}

func followRun(t *testing.T, before string, cases []followCase) {
	for _, ed := range []string{"always", "never"} {
		for _, c := range cases {
			t.Run(ed+"/"+c.about, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", ed)
				t.Setenv("SHEETS_UNDO", "off")
				p := filepath.Join(t.TempDir(), "book.xlsx")
				writeText(t, p, string(mustRead(t, before)))
				args := append([]string{c.args[0], c.args[1], p}, c.args[2:]...)
				if c.args[0] == "move" {
					args = append([]string{"move", p}, c.args[1:]...)
				}
				out, code := runCLI("", args...)
				if code != 0 {
					t.Fatalf("exit %d: %s", code, out)
				}
				if got := followPart(t, p, c.part); !strings.Contains(got, c.want) {
					t.Errorf("no %s in %s; it has %q\nsaid: %s", c.want, c.part, regexp.MustCompile(`<xm:f>[^<]*</xm:f><xm:sqref>[^<]*|textlink="[^"]*"|FmlaLink>[^<]*|<filterColumn[^>]*>|<brk [^>]*>|<location [^>]*>|<xdr:from>.*?</xdr:from>`).FindAllString(got, 4), out)
				}
			})
		}
	}
}

func TestFollowSparklinesFollow(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		return f.AddSparkline("Data", &excelize.SparklineOptions{Location: []string{"E3"}, Range: []string{"Data!B3:D3"}})
	})
	const s = "xl/worksheets/sheet1.xml"
	followRun(t, b, []followCase{
		{"rows insert", []string{"rows", "insert", "Data!2"}, s, "<xm:f>Data!B4:D4</xm:f><xm:sqref>E4<"},
		{"rows delete", []string{"rows", "delete", "Data!2"}, s, "<xm:f>Data!B2:D2</xm:f><xm:sqref>E2<"},
		{"cols insert", []string{"cols", "insert", "Data!A"}, s, "<xm:f>Data!C3:E3</xm:f><xm:sqref>F3<"},
		{"sheet rename", []string{"sheet", "rename", "Data", "Sales"}, s, "<xm:f>Sales!B3:D3</xm:f>"},
	})
}

func TestFollowTableColumnSparkline(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if err := f.AddTable("Data", &excelize.Table{Range: "A1:D10", Name: "Tb"}); err != nil {
			return err
		}
		return f.AddSparkline("Data", &excelize.SparklineOptions{Location: []string{"F3"}, Range: []string{"Data!B3:D3"}})
	})
	followRun(t, b, []followCase{
		{"cols insert table", []string{"cols", "insert", "Tb[New]", "--before", "W"}, "xl/worksheets/sheet1.xml", "<xm:f>Data!B3:E3</xm:f><xm:sqref>G3<"},
	})
}

func TestFollowLinkedShapesFollow(t *testing.T) {
	src := followBook(t, func(f *excelize.File) error {
		if err := f.AddShape("Data", &excelize.Shape{Cell: "F2", Type: "rect", Paragraph: []excelize.RichTextRun{{Text: "x"}}}); err != nil {
			return err
		}
		return nil
	})
	b := filepath.Join(t.TempDir(), "linked.xlsx")
	rewriteParts(t, src, b, func(name string, b []byte) []byte {
		if name == "xl/drawings/drawing1.xml" {
			s := regexp.MustCompile(`<xdr:sp macro=""[^>]*>`).ReplaceAllString(string(b), `<xdr:sp macro="" textlink="Data!$$C$$5">`)
			if !strings.Contains(s, `textlink="Data!$C$5"`) {
				t.Fatal("fixture: no textlink")
			}
			return []byte(s)
		}
		return b
	})
	const d = "xl/drawings/drawing1.xml"
	followRun(t, b, []followCase{
		{"rows insert", []string{"rows", "insert", "Data!3"}, d, `textlink="Data!$C$6"`},
		{"cols insert", []string{"cols", "insert", "Data!A"}, d, `textlink="Data!$D$5"`},
		{"sheet rename", []string{"sheet", "rename", "Data", "Sales"}, d, `textlink="Sales!$C$5"`},
		{"move", []string{"move", "Data!C5", "Data!C20"}, d, `textlink="Data!$C$20"`},
	})
}

func TestFollowControlLinkFollows(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		return f.AddFormControl("Data", excelize.FormControl{Cell: "F2", Type: excelize.FormControlCheckBox, Text: "ok", CellLink: "Data!$C$5"})
	})
	followRun(t, b, []followCase{
		{"rows insert", []string{"rows", "insert", "Data!3"}, `\.vml$`, `C$6`},
		{"cols insert", []string{"cols", "insert", "Data!A"}, `\.vml$`, `D$5`},
	})
}

func TestFollowSheetFilterColumn(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		return f.AutoFilter("Data", "A1:D10", []excelize.AutoFilterOptions{{Column: "B", Expression: "x == 3"}})
	})
	if got := followPart(t, b, "sheet1.xml"); !strings.Contains(got, `<filterColumn colId="1"`) {
		t.Fatal("fixture", got)
	}
	followRun(t, b, []followCase{
		{"cols insert", []string{"cols", "insert", "Data!B"}, "sheet1.xml", `<filterColumn colId="2"`},
		{"cols delete", []string{"cols", "delete", "Data!A"}, "sheet1.xml", `<filterColumn colId="0"`},
	})
}

func TestFollowPageBreakFollows(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error { return f.InsertPageBreak("Data", "A6") })
	followRun(t, b, []followCase{{"rows insert", []string{"rows", "insert", "Data!3", "-n", "2"}, "sheet1.xml", `<brk id="7"`}})
}

func TestFollowDrawingAnchor(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		return f.AddChart("Data", "F5", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Values: "Data!$C$2:$C$10"}}})
	})
	followRun(t, b, []followCase{{"rows insert", []string{"rows", "insert", "Data!3", "-n", "2"}, "drawing1.xml$", `<xdr:row>6</xdr:row>`}})
}

func TestFollowChartSheet(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		return f.AddChartSheet("Graph", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Values: "Data!$C$2:$C$10"}}})
	})
	followRun(t, b, []followCase{
		{"rows insert", []string{"rows", "insert", "Data!3"}, "charts/chart1.xml$", `Data!$C$2:$C$11`},
	})
}

func TestFollowPivotStays(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if _, err := f.NewSheet("P"); err != nil {
			return err
		}
		return f.AddPivotTable(&excelize.PivotTableOptions{DataRange: "Data!A1:D10", PivotTableRange: "P!A3:C12",
			Rows: []excelize.PivotTableField{{Data: "Region"}}, Data: []excelize.PivotTableField{{Data: "W", Subtotal: "Sum"}}})
	})
	followRun(t, b, []followCase{{"rows insert", []string{"rows", "insert", "P!1", "-n", "2"}, "pivotTables/pivotTable1.xml$", `<location ref="A5:C14"`}})
}

// The header row of a filtered range deleted: the filter goes, its rows show.
func TestFollowFilterHeaderDeleted(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if err := f.AutoFilter("Data", "A1:D10", []excelize.AutoFilterOptions{{Column: "B", Expression: "x == 3"}}); err != nil {
			return err
		}
		for _, r := range []int{2, 4, 5, 6} {
			if err := f.SetRowVisible("Data", r, false); err != nil {
				return err
			}
		}
		return nil
	})
	for _, ed := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", ed)
		t.Setenv("SHEETS_UNDO", "off")
		p := filepath.Join(t.TempDir(), "book.xlsx")
		writeText(t, p, string(mustRead(t, b)))
		said, _ := runCLI("", "rows", "delete", p, "Data!1")
		if got := regexp.MustCompile(`<row [^>]*hidden="(?:1|true)"[^>]*>`).FindAllString(followPart(t, p, "sheet1.xml"), -1); len(got) > 0 {
			t.Errorf("%s: still hidden, with no filter: %q\nsaid: %s", ed, got, said)
		}
	}
}
