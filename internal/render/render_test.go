package render

import (
	"archive/zip"
	"bytes"
	"image"
	"image/png"
	"io"
	"maps"
	"math"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

const rich = "../xlsx/testdata/rich.xlsx" // a table and a chart, made by openpyxl

func TestPNG(t *testing.T) {
	var buf bytes.Buffer
	res, err := PNG(rich, &buf, Options{Sheet: "Data", Scale: 1, Headers: true})
	if err != nil {
		t.Fatal(err)
	}
	if res.Charts != 1 || res.Range == "" {
		t.Errorf("result = %+v", res)
	}
	img, err := png.Decode(&buf)
	if err != nil {
		t.Fatal(err)
	}
	if b := img.Bounds(); b.Dx() != res.Width || b.Dy() != res.Height {
		t.Errorf("image %v, result %dx%d", b, res.Width, res.Height)
	}
	// The chart (anchored at E2) puts its default blue bars on the page.
	if !hasColor(img, func(r, g, b uint32) bool { return b > r+0x2000 && b > g }) {
		t.Error("no chart colour drawn")
	}
	// Text is drawn: some dark pixels in the first data cell.
	if !hasColorIn(img, image.Rect(headerW, headerH+20, headerW+64, headerH+40), func(r, g, b uint32) bool { return r < 0x6000 && g < 0x6000 && b < 0x6000 }) {
		t.Error("no text in A2")
	}
}

func TestRangeAndScale(t *testing.T) {
	var buf bytes.Buffer
	rg, _ := grid.ParseRange("A1:B2")
	res, err := PNG(rich, &buf, Options{Sheet: "Data", Range: &rg, Scale: 2})
	if err != nil {
		t.Fatal(err)
	}
	img, _ := png.Decode(&buf)
	if res.Range != "A1:B2" || res.Charts != 0 || img.Bounds().Dx() != 2*res.Width {
		t.Errorf("result = %+v, image %v", res, img.Bounds())
	}
}

func TestHTML(t *testing.T) {
	var buf bytes.Buffer
	if _, err := HTML(rich, &buf, Options{Sheet: "Data", Headers: true}); err != nil {
		t.Fatal(err)
	}
	out := buf.String()
	for _, want := range []string{"<table", "<td>North</td>", `<img class="chart"`, "data:image/png;base64,"} {
		if !strings.Contains(out, want) {
			t.Errorf("html lacks %s", want)
		}
	}
}

// The ends and steps Excel was seen to choose.
func TestAutoScale(t *testing.T) {
	no := math.NaN()
	for _, tt := range []struct {
		lo, hi, step float64
		most         int
		a, b, by     float64
	}{
		{0.31, 1.21, 0.5, 10, 0, 1.5, 0.5},
		{618, 812, 250, 10, 0, 1000, 250},
		{1210, 1990, 500, 10, 0, 2500, 500},
		{70, 230, no, 10, 0, 250, 50},
		{55, 133, no, 10, 0, 140, 20},
		{40, 360, no, 10, 0, 400, 50},
		{3, 7, no, 10, 0, 8, 1},
		{310, 4800, no, 10, 0, 6000, 1000},
	} {
		if a, b, by := autoScale(reach{tt.lo, tt.hi, true}, no, no, tt.step, tt.most, false); a != tt.a || b != tt.b || by != tt.by {
			t.Errorf("%v to %v: %v to %v by %v, want %v to %v by %v", tt.lo, tt.hi, a, b, by, tt.a, tt.b, tt.by)
		}
	}
}

func hasColor(img image.Image, ok func(r, g, b uint32) bool) bool {
	return hasColorIn(img, img.Bounds(), ok)
}

func hasColorIn(img image.Image, area image.Rectangle, ok func(r, g, b uint32) bool) bool {
	area = area.Intersect(img.Bounds())
	for y := area.Min.Y; y < area.Max.Y; y++ {
		for x := area.Min.X; x < area.Max.X; x++ {
			r, g, b, _ := img.At(x, y).RGBA()
			if ok(r, g, b) {
				return true
			}
		}
	}
	return false
}

// Hidden rows and columns take no room, rows without a height of their own
// fit large type, and a centre-across label spans the empty cells after it.
func TestGeometry(t *testing.T) {
	f := excelize.NewFile()
	f.SetCellValue("Sheet1", "A1", "Big title")
	big, _ := f.NewStyle(&excelize.Style{Font: &excelize.Font{Size: 22}})
	f.SetCellStyle("Sheet1", "A1", "A1", big)
	f.SetCellValue("Sheet1", "B2", "Q1")
	cc, _ := f.NewStyle(&excelize.Style{Alignment: &excelize.Alignment{Horizontal: "centerContinuous"}})
	f.SetCellStyle("Sheet1", "B2", "D2", cc)
	for r := 3; r <= 5; r++ {
		f.SetCellValue("Sheet1", "A"+itoa(r), r)
	}
	f.SetRowVisible("Sheet1", 4, false)
	f.SetRowHeight("Sheet1", 5, 30)
	f.SetColVisible("Sheet1", "E", false)
	f.SetCellValue("Sheet1", "F1", "x")
	if err := f.AutoFilter("Sheet1", "A3:B5", nil); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "geo.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	sh, err := load(path, Options{})
	if err != nil {
		t.Fatal(err)
	}
	height := func(r int) int { return sh.rowY[r] - sh.rowY[r-1] }
	if h := height(1); h < 36 {
		t.Errorf("22pt row is %dpx high", h)
	}
	if h := height(3); h != 20 {
		t.Errorf("default row is %dpx high", h)
	}
	if h := height(4); h != 0 {
		t.Errorf("hidden row is %dpx high", h)
	}
	if h := height(5); h != 40 {
		t.Errorf("30pt row is %dpx high", h)
	}
	if w := sh.colX[5] - sh.colX[4]; w != 0 {
		t.Errorf("hidden column is %dpx wide", w)
	}
	if last := sh.continuous(2, 2); last != 4 {
		t.Errorf("centre-across label spans to column %d, want 4", last)
	}
	if want := map[[2]int]bool{{3, 1}: false, {3, 2}: false}; !maps.Equal(sh.buttons, want) {
		t.Errorf("filter buttons at %v, want A3 and B3, nothing chosen", sh.buttons)
	}
	if last := sh.runsOn(1, 1, "left"); last != 2 {
		t.Errorf("title runs on to column %d, want 2", last)
	}
}

// Banding is drawn when another rule shares its range (excelize's
// GetConditionalFormats keeps one rule per range).
func TestBandingSharingItsRange(t *testing.T) {
	f := excelize.NewFile()
	for r := 1; r <= 6; r++ {
		f.SetCellValue("Sheet1", grid.CellName(r, 1), "x")
		f.SetCellValue("Sheet1", grid.CellName(r, 2), r)
	}
	band, err := f.NewConditionalStyle(&excelize.Style{Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"F2F2F2"}}})
	if err != nil {
		t.Fatal(err)
	}
	hi, err := f.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	if err != nil {
		t.Fatal(err)
	}
	// Two formats over one range, as fmt's banding and a cond make.
	for _, o := range []excelize.ConditionalFormatOptions{
		{Type: "formula", Criteria: "MOD(ROW()-2,2)=1", Format: &band},
		{Type: "formula", Criteria: "$B2>4", Format: &hi},
	} {
		if err := f.SetConditionalFormat("Sheet1", "A2:B6", []excelize.ConditionalFormatOptions{o}); err != nil {
			t.Fatal(err)
		}
	}
	path := filepath.Join(t.TempDir(), "band.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	sh, err := load(path, Options{Sheet: "Sheet1"})
	if err != nil {
		t.Fatal(err)
	}
	for r := 2; r <= 6; r++ {
		ce := sh.cell(r, 1)
		banded := ce.look != nil && ce.look.fill != nil
		if banded != (r%2 == 1) {
			t.Errorf("row %d banded = %v", r, banded)
		}
	}
	if !strings.Contains(strings.Join(sh.missing, ";"), "other than banding") {
		t.Errorf("the other rule is not reported: %v", sh.missing)
	}
}

// A table's style is drawn, under what its cells have of their own; one sheets
// does not know is said not to be.
func TestTableStyleIsDrawn(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	for r, row := range [][]any{{"Item", "Units"}, {"a", 1}, {"b", 2}, {"c", 3}} {
		cell, _ := excelize.CoordinatesToCellName(1, r+1)
		if err := f.SetSheetRow("Sheet1", cell, &row); err != nil {
			t.Fatal(err)
		}
	}
	red, err := f.NewStyle(&excelize.Style{Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"FF0000"}}})
	if err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellStyle("Sheet1", "A2", "A2", red); err != nil {
		t.Fatal(err)
	}
	if err := f.AddTable("Sheet1", &excelize.Table{Range: "A1:B4", Name: "Tb", StyleName: "TableStyleMedium2"}); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "table.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	sh, err := load(path, Options{Sheet: "Sheet1"})
	if err != nil {
		t.Fatal(err)
	}
	fill := func(r, c int) any {
		if lk := sh.cell(r, c).look; lk != nil && lk.fill != nil {
			return lk.fill
		}
		return nil
	}
	if fill(1, 1) == nil || !sh.cell(1, 1).look.bold || fill(2, 2) == nil || fill(3, 2) != nil || fill(2, 1) == fill(2, 2) {
		t.Errorf("header %v, rows %v, %v; a cell of its own colour %v", fill(1, 1), fill(2, 2), fill(3, 2), fill(2, 1))
	}
	if len(sh.missing) > 0 {
		t.Errorf("not drawn: %v", sh.missing)
	}
}

func TestPicturesNamed(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	var pngData bytes.Buffer
	if err := png.Encode(&pngData, image.NewRGBA(image.Rect(0, 0, 60, 60))); err != nil {
		t.Fatal(err)
	}
	if err := f.AddPictureFromBytes("Sheet1", "B2", &excelize.Picture{Extension: ".png", File: pngData.Bytes()}); err != nil {
		t.Fatal(err)
	}
	if _, err := f.NewSheet("Other"); err != nil {
		t.Fatal(err)
	}
	if _, err := f.NewSheet("Backdrop"); err != nil {
		t.Fatal(err)
	}
	if err := f.SetSheetBackgroundFromBytes("Backdrop", ".png", pngData.Bytes()); err != nil {
		t.Fatal(err)
	}
	file := filepath.Join(t.TempDir(), "pictures.xlsx")
	if err := f.SaveAs(file); err != nil {
		t.Fatal(err)
	}
	for _, draw := range []func(string, io.Writer, Options) (*Result, error){PNG, HTML} {
		for _, sheet := range []string{"Sheet1", "Other", "Backdrop"} {
			res, err := draw(file, io.Discard, Options{Sheet: sheet})
			if err != nil {
				t.Fatal(err)
			}
			if strings.Contains(res.Missing, "picture") != (sheet != "Other") ||
				strings.Contains(res.Missing, "B2") != (sheet == "Sheet1") ||
				strings.Contains(res.Missing, "background picture") != (sheet == "Backdrop") {
				t.Errorf("%s: %s", sheet, res.Missing)
			}
		}
	}
}

// A picture placed in a cell is stored as #VALUE!, as are newer errors.
// The cell's vm leads through the metadata to the rich value and its type.
func TestPicturesInCells(t *testing.T) {
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	const rd = "http://schemas.microsoft.com/office/2017/06/relationships"
	var data bytes.Buffer
	zw := zip.NewWriter(&data)
	for name, body := range map[string]string{
		"[Content_Types].xml": `<Types><Default Extension="xml" ContentType="application/xml"/></Types>`,
		"_rels/.rels":         `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="` + rel + `/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
		"xl/workbook.xml":     `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="` + rel + `"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
		"xl/_rels/workbook.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
			<Relationship Id="rId1" Type="` + rel + `/worksheet" Target="worksheets/sheet1.xml"/>
			<Relationship Id="rId2" Type="` + rel + `/sheetMetadata" Target="metadata.xml"/>
			<Relationship Id="rId3" Type="` + rd + `/rdRichValue" Target="richData/rdrichvalue.xml"/>
			<Relationship Id="rId4" Type="` + rd + `/rdRichValueStructure" Target="richData/rdrichvaluestructure.xml"/>
		</Relationships>`,
		"xl/worksheets/sheet1.xml": `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
			<row r="1"><c r="A1" t="e"><v>#VALUE!</v></c><c r="B1" t="e" vm="1"><v>#VALUE!</v></c></row>
			<row r="2"><c r="A2" t="e" vm="2"><v>#VALUE!</v></c><c r="B2" t="e" vm="3"><v>#VALUE!</v></c></row>
			<row r="20"><c r="A20" t="e" vm="2"><v>#VALUE!</v></c><c r="B20" t="e" vm="2"><v>#VALUE!</v></c><c r="C20" t="e" vm="2"><v>#VALUE!</v></c></row>
		</sheetData></worksheet>`,
		"xl/metadata.xml": `<metadata xmlns:xlrd="r"><metadataTypes><metadataType name="XLRICHVALUE"/></metadataTypes>
			<futureMetadata name="XLRICHVALUE">
				<bk><extLst><ext><xlrd:rvb i="1"/></ext></extLst></bk>
				<bk><extLst><ext><xlrd:rvb i="2"/></ext></extLst></bk>
				<bk><extLst><ext><xlrd:rvb i="0"/></ext></extLst></bk>
			</futureMetadata>
			<valueMetadata><bk><rc t="1" v="0"/></bk><bk><rc t="1" v="2"/></bk><bk><rc t="1" v="1"/></bk></valueMetadata>
		</metadata>`,
		"xl/richData/rdrichvalue.xml":          `<rvData><rv s="2"><v>0</v></rv><rv s="0"><v>8</v></rv><rv s="1"><v>0</v></rv></rvData>`,
		"xl/richData/rdrichvaluestructure.xml": `<rvStructures><s t="_error"><k n="errorType"/></s><s t="_webimage"/><s t="_localImage"/></rvStructures>`,
	} {
		w, err := zw.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := io.WriteString(w, body); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	file := filepath.Join(t.TempDir(), "cells.xlsx")
	if err := os.WriteFile(file, data.Bytes(), 0o644); err != nil {
		t.Fatal(err)
	}
	for _, draw := range []func(string, io.Writer, Options) (*Result, error){PNG, HTML} {
		for _, mode := range []opening{openAll, openPart} {
			for ref, want := range map[string]string{
				"A1:B1":  "",
				"A1:A2":  "picture in A2",
				"A1:B2":  "picture in A2, picture in B2",
				"A20":    "picture in A20",
				"A1:C20": "picture in A2, picture in B2, picture in A20, picture in B20, 1 more",
			} {
				rg, err := grid.ParseRange(ref)
				if err != nil {
					t.Fatal(err)
				}
				res, err := draw(file, io.Discard, Options{Range: &rg, open: mode})
				if err != nil {
					t.Fatal(err)
				}
				if res.Missing != want {
					t.Errorf("%s: not drawn %q, want %q", ref, res.Missing, want)
				}
			}
		}
	}
}

func TestPicturePreviews(t *testing.T) {
	const file = "../cli/testdata/cell-pictures.xlsx"
	for _, mode := range []opening{openAll, openPart} {
		opts := Options{open: mode, Scale: 1}
		var b bytes.Buffer
		res, err := HTML(file, &b, opts)
		if err != nil {
			t.Fatal(err)
		}
		if s := b.String(); strings.Contains(s, "#VALUE!") || !strings.Contains(s, "Red]") || !strings.Contains(s, "Blue]") || strings.Count(s, "data:image/png;base64,") != 2 || strings.Contains(res.Missing, "picture in") {
			t.Errorf("HTML pictures: %s, %s", res.Missing, s)
		}
		b.Reset()
		if _, err := PNG(file, &b, opts); err != nil {
			t.Fatal(err)
		}
		img, err := png.Decode(&b)
		if err != nil {
			t.Fatal(err)
		}
		if !hasColor(img, func(r, g, b uint32) bool { return r > 0xee00 && b < 0x1100 }) || !hasColor(img, func(r, g, b uint32) bool { return b > 0xee00 && r < 0x1100 }) {
			t.Error("missing picture colours")
		}
	}
}
