package xlsx

import (
	"archive/zip"
	"bytes"
	"cmp"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"reflect"
	"regexp"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/testwork"
)

// Excel's own answers: what it shows for the colours its palette offers, the
// theme's lighter and darker by the tints it writes.
func TestSightTint(t *testing.T) {
	tints := []string{"+80", "+60", "+40", "-25", "-50"}
	for base, want := range map[string]string{
		"4F81BD": "DCE6F1 B8CCE4 95B3D7 366092 244062",
		"4472C4": "D9E1F2 B4C6E7 8EA9DB 305496 203764",
		"ED7D31": "FCE4D6 F8CBAD F4B084 C65911 833C0C",
		"A5A5A5": "EDEDED DBDBDB C9C9C9 7B7B7B 525252",
		"FFC000": "FFF2CC FFE699 FFD966 BF8F00 806000",
		"5B9BD5": "DDEBF7 BDD7EE 9BC2E6 2F75B5 1F4E78",
		"70AD47": "E2EFDA C6E0B4 A9D08E 548235 375623",
		"44546A": "D6DCE4 ACB9CA 8497B0 333F4F 222B35",
	} {
		for i, w := range strings.Fields(want) {
			if got := tintedAsExcel(base, themed("A"+tints[i]).tint()); got != w {
				t.Errorf("%s%s: %s, Excel shows %s", base, tints[i], got, w)
			}
		}
	}
	for tint, w := range map[float64]string{-0.0499893185216834: "F2F2F2", -0.14999847407452621: "D9D9D9", -0.249977111117893: "BFBFBF", -0.34998626667073579: "A6A6A6", -0.499984740745262: "808080"} {
		if got := tintedAsExcel("FFFFFF", tint); got != w {
			t.Errorf("white %+.2f: %s, Excel shows %s", tint, got, w)
		}
	}
	for tint, w := range map[float64]string{0.0499893185216834: "0D0D0D", 0.14999847407452621: "262626", 0.249977111117893: "404040", 0.34998626667073579: "595959", 0.499984740745262: "808080"} {
		if got := tintedAsExcel("000000", tint); got != w {
			t.Errorf("black %+.2f: %s, Excel shows %s", tint, got, w)
		}
	}
}

func (c themed) tint() float64 { _, t := c.theme(1); return t }

// sightFixtures are workbooks as openpyxl, XlsxWriter, Excel (…-excel.xlsx,
// scripts/oracle) and LibreOffice (testdata/sight, which has saved looks.xlsx
// and drawn.xlsx again) write them.
func sightFixtures(t testing.TB) []string {
	var out []string
	for _, dir := range []string{"testdata", "testdata/sight", "testdata/edits", "testdata/edits/desktop", "testdata/follow", "../../scripts/oracle/testdata", "../../scripts/oracle/testdata/recorded", "../../scripts/oracle/excel/testdata/opened"} {
		fs, _ := filepath.Glob(filepath.Join(dir, "*.xlsx"))
		out = append(out, fs...)
	}
	if len(out) < 80 {
		t.Fatalf("%d test workbooks", len(out))
	}
	return out
}

// Every cell with something in it looks as excelize reads it, and stands where
// the reader has it. Where excelize is known to be wrong, it is left out:
//   - a font of the theme's: excelize gives the name written beside it;
//   - a tint: it counts in fractions (one or two off), so two are let pass;
//   - a format of 0 in a row or column that has one: excelize takes that one;
//   - automatic colours (indexed 64), which it gives as black or white;
//   - a font without a name or size of its own, which openpyxl writes for
//     Font(bold=True): it gives none, where here it is the workbook's own;
//   - validations of Excel 2010's kind, which it does not list;
//
// and, in workbooks not here, the theme's two colours of links, which it gives
// as black, and a number format Excel numbers that the file words anew.
func TestSightAsExcelize(t *testing.T) {
	cells := 0
	for _, file := range sightFixtures(t) {
		data, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		wb, err := ReadBytes(data)
		if err != nil {
			continue
		}
		s, err := Sights(data)
		if err != nil {
			t.Errorf("%s: %v", file, err)
			continue
		}
		f, err := excelize.OpenReader(bytes.NewReader(data))
		if err != nil {
			continue
		}
		if len(s.Sheets) != len(wb.Sheets) {
			t.Errorf("%s: %d sheets, not %d", file, len(s.Sheets), len(wb.Sheets))
			continue
		}
		seen := map[int]bool{}
		for i, sh := range wb.Sheets {
			v := &s.Sheets[i]
			same := func(what string, got, want any) {
				if !reflect.DeepEqual(got, want) && fmt.Sprint(got) != fmt.Sprint(want) {
					t.Errorf("%s %s: %s\n got %+v\nwant %+v", file, sh.Name, what, got, want)
				}
			}
			same("name", v.Name, sh.Name)
			same("hidden", v.State != "visible", sh.Hidden)
			same("merges", v.Merges, sh.Merges)
			same("filter", v.Filter, sh.Filter)
			tables := slices.Clone(sh.Tables)
			for i := range tables {
				tables[i].FilterXML = "" // what is chosen is for those who judge rows
			}
			same("tables", v.Tables, tables)
			same("notes", v.Notes, sh.Notes)
			same("links", v.Links, sh.Links)
			same("outline", v.Outline, sh.Outline)
			var charts []grid.Chart
			for _, c := range sh.Charts {
				charts = append(charts, c.Shown())
			}
			same("charts", len(v.Charts), len(charts))
			for i, c := range v.Charts {
				same("chart place", grid.CellName(max(c.Row, 1), max(c.Col, 1)), charts[i].Anchor)
				same("chart", []any{c.Type, c.Title, c.Legend, len(c.Series)}, []any{charts[i].Type, charts[i].Title, charts[i].Legend, len(charts[i].Series)})
			}
			valid, err := validations(f, sh.Name)
			var got []Validation
			for _, x := range v.Validations {
				got = append(got, x.Validation)
			}
			if err == nil && len(got) >= len(valid) {
				got = got[:len(valid)]
				same("validations", got, valid)
			}
			var hidden []grid.Run
			for _, r := range v.Rows {
				if r.Hidden {
					hidden = grid.AddRun(hidden, r.From, r.To)
				}
			}
			same("hidden rows", hidden, sh.HiddenRows)

			styles := s.Styles(sh.Name)
			sh.Each(sh.Used(), func(row, col int, c *grid.Cell) {
				cells++
				style := styles.At(row, col)
				styles.Each(grid.Range{R1: row, C1: col, R2: row, C2: col}, func(_, _, _, at int, empty bool) {
					if at != style || empty && !(c.Kind == grid.Text && c.Text == "") {
						t.Errorf("%s %s: format %d, empty %v; At says %d", file, grid.FormatRef(sh.Name, grid.Range{R1: row, C1: col, R2: row, C2: col}), at, empty, style)
					}
				})
				id, err := f.GetCellStyle(sh.Name, grid.CellName(row, col))
				if err != nil {
					t.Fatal(err)
				}
				if id != style {
					if style != 0 {
						t.Errorf("%s %s!%s: format %d, excelize %d", file, sh.Name, grid.CellName(row, col), style, id)
					}
					return
				}
				if seen[id] {
					return
				}
				seen[id] = true
				x, err := CellStyle(f, id)
				if err != nil {
					t.Fatal(err)
				}
				for _, d := range sightDiffs(s, s.Look(id), f, id, x) {
					t.Errorf("%s format %d: %s", file, id, d)
				}
			})
		}
		f.Close()
	}
	if cells < 5000 {
		t.Errorf("only %d cells looked at", cells)
	}
}

func sightDiffs(s *Sight, l CellLook, f *excelize.File, id int, x *excelize.Style) []string {
	var out []string
	is := func(what string, got, want any) {
		if got != want {
			out = append(out, fmt.Sprintf("%s: %v, excelize %v", what, got, want))
		}
	}
	color := func(what, got, want string) {
		if got == "" && (want == "" || want == "000000") {
			return
		}
		if sightFar(got, want) > 2 {
			is(what, got, "#"+want)
		}
	}
	if x.Font != nil {
		if xf := f.Styles.CellXfs.Xf[id]; xf.FontID != nil && f.Styles.Fonts.Font[*xf.FontID].Scheme == nil {
			is("font", l.Font, cmp.Or(x.Font.Family, s.Font))
		}
		is("size", l.Size, cmp.Or(x.Font.Size, s.Size))
		is("bold, italic, strike", fmt.Sprint(l.Bold, l.Italic, l.Strike), fmt.Sprint(x.Font.Bold, x.Font.Italic, x.Font.Strike))
		is("underline", l.Underline, strings.TrimPrefix(x.Font.Underline, "none"))
		want := x.Font.Color
		if want == "" && x.Font.ColorTheme != nil {
			want = strings.TrimPrefix(excelize.ThemeColor(f.GetBaseColor("", 0, x.Font.ColorTheme), x.Font.ColorTint), "FF")
		}
		if want == "" && x.Font.ColorIndexed > 0 && x.Font.ColorIndexed < 64 {
			want = sixDigits(f.GetBaseColor("", x.Font.ColorIndexed, nil))
		}
		color("color", l.Color, want)
	}
	if x.Fill.Type == "pattern" && x.Fill.Pattern == 1 && len(x.Fill.Color) > 0 {
		color("fill", l.Fill, x.Fill.Color[0])
	} else if x.Fill.Pattern == 0 {
		is("fill", l.Fill, "")
	}
	names := []string{"", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"}
	edges := map[string]Edge{"left": l.Left, "right": l.Right, "top": l.Top, "bottom": l.Bottom, "diagonalUp": l.DiagonalUp, "diagonalDown": l.DiagonalDown}
	for _, b := range x.Border {
		if b.Style > 0 {
			is(b.Type, edges[b.Type].Style, names[b.Style])
			color(b.Type, edges[b.Type].Color, b.Color)
		}
		delete(edges, b.Type)
	}
	for side, e := range edges {
		is(side, e, Edge{})
	}
	if a := x.Alignment; a != nil {
		is("align", l.Align, strings.TrimPrefix(a.Horizontal, "general"))
		is("valign", l.VAlign, strings.TrimPrefix(a.Vertical, "bottom"))
		is("wrap, shrink, indent", fmt.Sprint(l.Wrap, l.Shrink, l.Indent), fmt.Sprint(a.WrapText, a.ShrinkToFit, a.Indent))
		rotate := a.TextRotation
		if rotate > 90 && rotate < 255 {
			rotate = 90 - rotate
		}
		if l.Stacked {
			l.Rotate = 255
		}
		is("rotate", l.Rotate, rotate)
	}
	if x.CustomNumFmt != nil {
		is("format", l.NumberFormat, *x.CustomNumFmt)
	} else if code, ok := grid.BuiltinFormatCode(x.NumFmt); ok && x.NumFmt > 0 {
		is("format", l.NumberFormat, code)
	}
	return out
}

func sightFar(a, b string) int {
	var x, y [3]int
	if n, _ := fmt.Sscanf(strings.TrimPrefix(a, "#"), "%02X%02X%02X", &x[0], &x[1], &x[2]); n != 3 {
		return 999
	}
	if n, _ := fmt.Sscanf(strings.TrimPrefix(b, "#"), "%02X%02X%02X", &y[0], &y[1], &y[2]); n != 3 {
		return 999
	}
	far := 0
	for i := range x {
		far = max(far, x[i]-y[i], y[i]-x[i])
	}
	return far
}

// Cells look, under a table's style, as sheets writes that style into them,
// which is held to desktop Excel's own answers (testdata/table-looks.txt).
func TestSightTables(t *testing.T) {
	tried := 0
	for _, file := range sightFixtures(t) {
		data, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		s, err := Sights(data)
		if err != nil {
			continue
		}
		for i := range s.Sheets {
			sh := &s.Sheets[i]
			if len(sh.tables) == 0 {
				continue
			}
			f, left, err := TableLooks(data, sh.Name, 1, grid.MaxRows)
			if err != nil {
				continue
			}
			if fmt.Sprint(left) != fmt.Sprint(sh.PlainTables) {
				t.Errorf("%s %s: styles not known: %v, not %v", file, sh.Name, sh.PlainTables, left)
			}
			for _, tb := range sh.tables {
				for row := tb.ref.R1; row <= tb.ref.R2; row++ {
					for col := tb.ref.C1; col <= tb.ref.C2; col++ {
						id, _ := f.GetCellStyle(sh.Name, grid.CellName(row, col))
						x, err := CellStyle(f, id)
						if err != nil {
							t.Fatal(err)
						}
						tried++
						for _, d := range sightDiffs(s, s.LookAt(sh.Name, row, col), f, id, x) {
							t.Errorf("%s %s!%s: %s", file, sh.Name, grid.CellName(row, col), d)
						}
					}
				}
			}
			f.Close()
		}
	}
	if tried < 100 {
		t.Errorf("only %d cells of tables looked at", tried)
	}
}

var (
	sightTag   = regexp.MustCompile(`<(/?)([A-Za-z]\w*)((?:\s[^<>]*)?)>`)
	sightXmlns = regexp.MustCompile(`\sxmlns="([^"]*)"`)
	sightAttrs = regexp.MustCompile(`="([^"']*)"`)
)

// The same workbooks with every element under a prefix, and values in single
// quotes, look the same.
func TestSightRespelled(t *testing.T) {
	for _, file := range sightFixtures(t) {
		data, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		want, err := Sights(data)
		if err != nil {
			continue
		}
		got, err := Sights(respell(t, data))
		if err != nil {
			t.Errorf("%s: %v", file, err)
			continue
		}
		if !reflect.DeepEqual(got, want) {
			for i := range want.Sheets {
				g, w := reflect.ValueOf(got.Sheets[i]), reflect.ValueOf(want.Sheets[i])
				for k := range g.NumField() {
					if fmt.Sprintf("%+v", g.Field(k)) != fmt.Sprintf("%+v", w.Field(k)) {
						t.Errorf("%s %s:\n got %+v\nwant %+v", file, g.Type().Field(k).Name, g.Field(k), w.Field(k))
					}
				}
			}
			if !reflect.DeepEqual(got.looks, want.looks) {
				t.Errorf("%s: other looks", file)
			}
		}
	}
}

// rewritten gives a package with its parts put through fn.
func rewritten(t testing.TB, data []byte, fn func(name string, b []byte) []byte) []byte {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		r, err := zf.Open()
		if err != nil {
			t.Fatal(err)
		}
		b, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			t.Fatal(err)
		}
		w, err := zw.Create(zf.Name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := w.Write(fn(zf.Name, b)); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

func respell(t *testing.T, data []byte) []byte {
	return rewritten(t, data, func(name string, b []byte) []byte {
		if !strings.HasPrefix(name, "xl/") || !strings.HasSuffix(name, ".xml") || strings.Contains(name, "drawing") || strings.Contains(name, "chart") {
			return b
		}
		if bytes.Count(b, []byte(` xmlns="`)) != 1 { // a second default namespace within
			return b
		}
		return sightTag.ReplaceAllFunc(b, func(m []byte) []byte {
			g := sightTag.FindSubmatch(m)
			rest := sightXmlns.ReplaceAll(g[3], []byte(` xmlns:x="$1"`))
			rest = sightAttrs.ReplaceAll(rest, []byte(` = '$1'`))
			return []byte("<" + string(g[1]) + "x:" + string(g[2]) + string(rest) + ">")
		})
	})
}

const sightStyleSheet = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0&quot; km&quot;"/></numFmts>
<fonts count="3"><font><sz val="12"/><name val="Arial"/></font>
<font><b val="0"/><i/><u val="double"/><sz val="14"/><color theme="4" tint="-0.249977111117893"/><name val="Courier"/><scheme val="minor"/></font>
<font><b/><color indexed="17"/></font></fonts>
<fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor theme="4" tint="0.79998168889431442"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="mediumGray"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFFFFFF"/></patternFill></fill>
<fill><gradientFill><stop position="0"><color rgb="FF000000"/></stop><stop position="1"><color rgb="FFFFFFFF"/></stop></gradientFill></fill>
<fill><patternFill patternType="solid"><fgColor indexed="13"/></patternFill></fill></fills>
<borders count="2"><border/><border diagonalUp="1"><left style="thin"><color auto="1"/></left><right style="none"/><top/><bottom style="double"><color rgb="FF00FF00"/></bottom><diagonal style="hair"/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="5" borderId="0"/>
<xf numFmtId="164" fontId="1" fillId="2" borderId="1"><alignment horizontal="general" vertical="bottom" textRotation="135" indent="2" wrapText="1"/><protection locked="0"/></xf>
<xf numFmtId="9" fontId="2" fillId="3" borderId="0"><alignment textRotation="255" shrinkToFit="1"/></xf>
<xf fontId="0" fillId="4"/><xf fontId="0" fillId="1"/><xf/><xf/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`

const sightSheet = `<?xml version="1.0"?><!-- <sheetData> --><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetPr><tabColor indexed="10"/><outlinePr summaryBelow="0"/></sheetPr>
<sheetViews><sheetView showGridLines="0" showZeros="0" rightToLeft="1" zoomScale="85" topLeftCell="A3" workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B9" state="frozen"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols><col min="2" max="2" width="20.5" style="3" customWidth="1"/><col min="3" max="3" width="20.5" style="3" customWidth="1"/><col min="5" max="16384" hidden="1"/></cols>
<sheetData>
<row r="1"><c r="A1" s="1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1" s="2"/><c s="2"><v/></c><c r="H1" t="inlineStr"><is><t>a &gt; b</t></is></c></row>
<row r="2" s="4" customFormat="1" ht="30" customHeight="1"><c r="C2" s="1"/></row>
<row r="3" s="4" ht="20.25"/>
<row><c><f>1&gt;0</f></c></row>
<row r="6" ht="0" customHeight="1"/><row r="7" hidden="1"/><row r="8" hidden="true" outlineLevel="1"/>
<row r="10" s="0" customFormat="1"/>
</sheetData>
<sheetProtection sheet="1" password="x"/></worksheet>`

func sightBook(t testing.TB, sheet, styles string) []byte {
	data, err := os.ReadFile("testdata/refs.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	return rewritten(t, data, func(name string, b []byte) []byte {
		switch name {
		case "xl/worksheets/sheet1.xml":
			return []byte(sheet)
		case "xl/styles.xml":
			return []byte(styles)
		case "xl/theme/theme1.xml":
			return []byte(`<a:theme xmlns:a="a"><a:themeElements><a:clrScheme name="x"><a:dk1><a:sysClr val="windowText"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="4F81BD"/></a:accent1></a:clrScheme><a:fontScheme><a:minorFont><a:latin typeface="Cambria"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`)
		}
		return b
	})
}

func TestSightWritten(t *testing.T) {
	s, err := Sights(sightBook(t, sightSheet, sightStyleSheet))
	if err != nil {
		t.Fatal(err)
	}
	is := func(what string, got, want any) {
		t.Helper()
		if !reflect.DeepEqual(got, want) {
			t.Errorf("%s:\n got %+v\nwant %+v", what, got, want)
		}
	}
	is("own font", fmt.Sprint(s.Font, s.Size), "Arial12")
	is("first look", s.Look(0), CellLook{Font: "Arial", Size: 12, Fill: "#FFFF00", NumberFormat: "General"})
	is("look 1", s.Look(1), CellLook{Font: "Cambria", Size: 14, Italic: true, Underline: "double", Color: "#366092", Fill: "#DCE6F1",
		Left: Edge{"thin", ""}, Bottom: Edge{"double", "#00FF00"}, DiagonalUp: Edge{"hair", ""}, Wrap: true, Indent: 2, Rotate: -45, NumberFormat: `0.0" km"`, Unlocked: true})
	is("look 2", s.Look(2), CellLook{Font: "Arial", Size: 12, Bold: true, Color: "#008000", Fill: "#FF8080", Pattern: "mediumGray", Stacked: true, Shrink: true, NumberFormat: "0%"})
	is("gradient", s.Look(3).Fill+s.Look(3).Pattern, "#808080gradient")
	is("gray125", s.Look(4).Fill, "#DFDFDF")

	sh := &s.Sheets[0]
	is("tab", sh.TabColor, "#FF0000")
	is("view", fmt.Sprint(sh.GridLines, sh.Headings, sh.Zeros, sh.RightToLeft, sh.Zoom, sh.Freeze, sh.Protected), "false true false true 85 {4 1} true")
	is("cols", sh.Cols, []ColSize{{2, 3, 20.5, false, 3}, {5, 16384, 64.0 / 7, true, 0}})
	is("rows", sh.Rows, []RowSize{{2, 2, 30, false, false, 4}, {3, 3, 20.25, true, false, -1}, {6, 8, 0, false, true, -1}, {10, 10, 0, false, false, 0}})
	is("outline", sh.Outline, grid.Outline{Above: true, Rows: []grid.Level{{From: 8, To: 8, Level: 1}}})
	st := s.Styles("SHEET1")
	if st == nil {
		st = sh.cells
	}
	for at, want := range map[string]int{
		"A1": 1,
		"B1": 0, // a cell without a format has the first one, whatever its column's
		"C1": 2, "D1": 2, "E1": 0, "H1": 0,
		"B2": 4, "C2": 1, "Z2": 4, // the row's before the column's
		"B3":  3, // s on a row counts with customFormat only
		"A4":  0, // neither the row nor the cell says where it is
		"C5":  3, // no such row
		"C10": 0, // a row of format 0 has one
		"C99": 3, "D99": 0,
	} {
		r, c, _ := grid.ParseCell(at)
		if got := st.At(r, c); got != want {
			t.Errorf("%s: format %d, not %d", at, got, want)
		}
	}
	var runs []string
	st.Each(grid.Range{R1: 1, C1: 2, R2: 9, C2: 99}, func(row, from, to, style int, empty bool) {
		runs = append(runs, fmt.Sprint(row, from, to, style, empty))
	})
	is("cells", runs, []string{"1 2 2 0 false", "1 3 4 2 true", "1 8 8 0 false", "2 3 3 1 true"})
	is("used", st.Used(), grid.Range{R1: 1, C1: 1, R2: 4, C2: 8})
	is("no such sheet", s.Styles("none").At(1, 1), 0)
}

func TestSightHiddenRest(t *testing.T) {
	sheet := `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr defaultRowHeight="15" zeroHeight="1"/><sheetData><row r="1"/><row r="2"/><row r="4" hidden="1"/></sheetData></worksheet>`
	s, err := Sights(sightBook(t, sheet, sightStyleSheet))
	if err != nil {
		t.Fatal(err)
	}
	if sh := s.Sheets[0]; !sh.RestHidden || !reflect.DeepEqual(sh.Rows, []RowSize{{1, 2, 0, false, false, -1}, {4, 4, 0, false, true, -1}}) {
		t.Errorf("%v %+v", sh.RestHidden, sh.Rows)
	}
	for _, cut := range []int{len(sheet) - 30, len(sheet) - 45, len(sheet) - 60, len(sheet) - 5} {
		if _, err := Sights(sightBook(t, sheet[:cut], sightStyleSheet)); err == nil {
			t.Errorf("a sheet cut off at %d is read", cut)
		}
	}
	if s, err := Sights(sightBook(t, `<worksheet/>`, `<styleSheet/>`)); err != nil || s.Look(7).NumberFormat != "General" {
		t.Errorf("an empty sheet: %v", err)
	}
}

func TestSightRules(t *testing.T) {
	sheet := `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:y="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:z="http://schemas.microsoft.com/office/excel/2006/main"><sheetData/>
<conditionalFormatting sqref='A1:A9 C1'><cfRule type="cellIs" operator="lessThan" priority="2" stopIfTrue="1"><formula>0</formula></cfRule>
<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color theme="4"/></dataBar><extLst><ext><y:id>{A}</y:id></ext></extLst></cfRule></conditionalFormatting>
<dataValidations><dataValidation type="list" sqref="B1:B3" prompt="one &amp; only"><formula1>"a,b &amp;amp; c"</formula1></dataValidation><dataValidation type="list" showDropDown="1" sqref="B4"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations>
<extLst><ext><y:conditionalFormattings><y:conditionalFormatting><y:cfRule type="dataBar" id="{A}"><y:dataBar/></y:cfRule><z:sqref>A1:A9</z:sqref></y:conditionalFormatting>
<y:conditionalFormatting><y:cfRule type="expression" priority="3" id="{B}"><z:f>Other!A1&gt;1</z:f></y:cfRule><z:sqref>D1</z:sqref></y:conditionalFormatting></y:conditionalFormattings></ext>
<ext><y:dataValidations><y:dataValidation type="list" errorStyle="warning"><y:formula1><z:f>Other!$A$1:$A$3</z:f></y:formula1><z:sqref>E1</z:sqref></y:dataValidation></y:dataValidations></ext>
<ext><y:sparklineGroups><y:sparklineGroup type="stacked"><y:colorSeries rgb="FF376092"/><y:sparklines><y:sparkline><z:f>S!B2:M2</z:f><z:sqref>N2</z:sqref></y:sparkline></y:sparklines></y:sparklineGroup></y:sparklineGroups></ext></extLst></worksheet>`
	s, err := Sights(sightBook(t, sheet, sightStyleSheet))
	if err != nil {
		t.Fatal(err)
	}
	sh := s.Sheets[0]
	cell := func(a string) grid.Range { r, _ := grid.ParseRange(a); return r }
	for _, x := range []struct{ what, got, want any }{
		{"conditionals", sh.Conditionals, []Conditional{{[]grid.Range{cell("A1:A9"), cell("C1")}, "< 0", 2, true}, {[]grid.Range{cell("A1:A9"), cell("C1")}, "bars 4F81BD", 1, false}, {[]grid.Range{cell("D1")}, "=Other!A1>1", 3, false}}},
		{"validations", sh.Validations, []ValidationSight{
			{Validation{Range: "B1:B3", Rule: "list a,b &amp; c", Prompt: "one & only"}, []grid.Range{cell("B1:B3")}, true},
			{Validation{Range: "B4", Rule: "list =$A$1:$A$3"}, []grid.Range{cell("B4")}, false},
			{Validation{Range: "E1", Rule: "list =Other!$A$1:$A$3", Warn: true}, []grid.Range{cell("E1")}, true}}},
		{"sparklines", sh.Sparklines, []Sparkline{{2, 14, "winloss", "S!B2:M2", "#376092"}}},
	} {
		if !reflect.DeepEqual(x.got, x.want) {
			t.Errorf("%s:\n got %+v\nwant %+v", x.what, x.got, x.want)
		}
	}
}

func TestSightDrawn(t *testing.T) {
	data, err := os.ReadFile("testdata/drawn.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	const drawing = `<d:wsDr xmlns:d="d" xmlns:a="a" xmlns:mc="mc">
<d:twoCellAnchor><d:from><d:col>1</d:col><d:colOff>19050</d:colOff><d:row>2</d:row><d:rowOff>0</d:rowOff></d:from><d:to><d:col>4</d:col><d:colOff>0</d:colOff><d:row>9</d:row><d:rowOff>95250</d:rowOff></d:to>
<d:sp><d:nvSpPr><d:cNvPr id="2" name="Box 1" descr="a box"/></d:nvSpPr><d:spPr><a:xfrm><a:ext cx="9525" cy="9525"/></a:xfrm></d:spPr><d:txBody><a:p><a:r><a:t>One</a:t></a:r></a:p><a:p><a:r><a:t>Two</a:t></a:r></a:p></d:txBody></d:sp><d:clientData/></d:twoCellAnchor>
<d:oneCellAnchor><d:from><d:col>0</d:col><d:colOff>0</d:colOff><d:row>0</d:row><d:rowOff>0</d:rowOff></d:from><d:ext cx="952500" cy="476250"/>
<mc:AlternateContent><mc:Choice><d:graphicFrame><d:nvGraphicFramePr><d:cNvPr id="3" name="Slicer"/></d:nvGraphicFramePr></d:graphicFrame></mc:Choice><mc:Fallback><d:sp><d:nvSpPr><d:cNvPr id="4" name="old"/></d:nvSpPr></d:sp></mc:Fallback></mc:AlternateContent></d:oneCellAnchor>
<d:absoluteAnchor><d:pos x="95250" y="9525"/><d:ext cx="19050" cy="19050"/><d:pic><d:nvPicPr><d:cNvPr id="5" name="Logo"/></d:nvPicPr></d:pic></d:absoluteAnchor>
<d:oneCellAnchor><d:from><d:col>0</d:col><d:row>0</d:row></d:from><d:ext cx="1" cy="1"/><d:pic><d:nvPicPr><d:cNvPr id="6" name="gone" hidden="1"/></d:nvPicPr></d:pic></d:oneCellAnchor></d:wsDr>`
	n := 0
	s, err := Sights(rewritten(t, data, func(name string, b []byte) []byte {
		if strings.HasPrefix(name, "xl/drawings/drawing") {
			n++
			return []byte(drawing)
		}
		return b
	}))
	if err != nil || n == 0 {
		t.Fatal(n, err)
	}
	want := []Drawn{
		{Place{Row: 3, Col: 2, X: 2, ToRow: 10, ToCol: 5, ToY: 10}, "shape", "Box 1", "a box", "One\nTwo"},
		{Place{Row: 1, Col: 1, Width: 100, Height: 50}, "other", "Slicer", "", ""},
		{Place{X: 10, Y: 1, Width: 2, Height: 2}, "picture", "Logo", "", ""},
	}
	for _, sh := range s.Sheets {
		if len(sh.Drawn) > 0 && !reflect.DeepEqual(sh.Drawn, want) {
			t.Errorf("\n got %+v\nwant %+v", sh.Drawn, want)
		}
	}
}

func TestSightChartColors(t *testing.T) {
	pal := &sightPalette{themeColors: themeColors{scheme: [12]string{"FFFFFF", "000000", "", "", "4F81BD"}}}
	in := `<a:schemeClr val="accent1"/><a:schemeClr val='tx1'><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr><a:schemeClr val="accent1"><a:shade val="5"/></a:schemeClr>`
	want := `<a:srgbClr val="4F81BD"/><a:srgbClr val="595959"/><a:schemeClr val="accent1"><a:shade val="5"/></a:schemeClr>`
	if got := string(pal.ownColors([]byte(in))); got != want {
		t.Errorf("\n got %s\nwant %s", got, want)
	}
}

// 200,000 rows of eight cells take well under a second to go through.
func TestSightLarge(t *testing.T) {
	var b strings.Builder
	b.WriteString(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>`)
	for r := 1; r <= 200000; r++ {
		fmt.Fprintf(&b, `<row r="%d" ht="15">`, r)
		for c := 1; c <= 8; c++ {
			fmt.Fprintf(&b, `<c r="%s" s="%d"><v>%d</v></c>`, grid.CellName(r, c), c%3, r*c)
		}
		b.WriteString(`</row>`)
	}
	b.WriteString(`</sheetData></worksheet>`)
	data := sightBook(t, b.String(), sightStyleSheet)
	start := testwork.CPU()
	s, err := Sights(data)
	if err != nil {
		t.Fatal(err)
	}
	took := testwork.CPU() - start
	t.Logf("%d MB of sheet in %v", b.Len()>>20, took)
	if st := s.Sheets[0].cells; len(st.kinds) != 1 || len(st.rows) != 200000 || len(s.Sheets[0].Rows) != 1 || st.At(199999, 5) != 2 {
		t.Errorf("%d kinds of row, %d rows, %d sizes", len(st.kinds), len(st.rows), len(s.Sheets[0].Rows))
	}
	if took > 5*time.Second*raceSlow {
		t.Errorf("took %v", took)
	}
}

// SIGHT_BOOK=<file> measures a workbook of one's own.
func BenchmarkSights(b *testing.B) {
	name := os.Getenv("SIGHT_BOOK")
	if name == "" {
		name = "testdata/review.xlsx"
	}
	data, err := os.ReadFile(name)
	if err != nil {
		b.Fatal(err)
	}
	b.Run("all", func(b *testing.B) {
		b.ReportAllocs()
		for b.Loop() {
			if _, err := Sights(data); err != nil {
				b.Fatal(err)
			}
		}
	})
	p, parts, err := openPkg(data)
	if err != nil {
		b.Fatal(err)
	}
	var big []byte
	for _, part := range parts {
		if raw, err := p.readSized(part); err == nil && len(raw) > len(big) {
			big = raw
		}
	}
	b.Run("cells", func(b *testing.B) {
		b.ReportAllocs()
		b.SetBytes(int64(len(big)))
		for b.Loop() {
			if _, _, err := new(sightCells).read(big); err != nil {
				b.Fatal(err)
			}
		}
	})
	s, _ := Sights(data)
	last := s.Sheets[0].Name
	for _, sh := range s.Sheets {
		if len(sh.cells.rows) > len(s.Styles(last).rows) {
			last = sh.Name
		}
	}
	b.Run("window", func(b *testing.B) { // 60 rows of 30 columns
		b.ReportAllocs()
		for b.Loop() {
			for r := 1000; r < 1060; r++ {
				for c := 1; c <= 30; c++ {
					s.LookAt(last, r, c)
				}
			}
		}
	})
}
