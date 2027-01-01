package cli

import (
	"bytes"
	"fmt"
	"image"
	"image/color"
	"image/png"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/xuri/excelize/v2"
)

// Small pictures as in a product list. The name, description and relationship
// must stay together. One picture ends on the next row's top grid line.
func objectBook(t *testing.T) []byte {
	t.Helper()
	file := followBook(t, func(f *excelize.File) error {
		for i, name := range []string{"Red", "Blue", "Fixed", "Tall", "Edge", "Origin"} {
			var data bytes.Buffer
			im := image.NewRGBA(image.Rect(0, 0, 8, 8))
			im.Set(1, 1, color.RGBA{R: uint8(i + 1), A: 255})
			if err := png.Encode(&data, im); err != nil {
				return err
			}
			if err := f.AddPictureFromBytes("Data", "C2", &excelize.Picture{Extension: ".png", File: data.Bytes(), Format: &excelize.GraphicOptions{AltText: name}}); err != nil {
				return err
			}
		}
		if _, err := f.NewSheet("Other"); err != nil {
			return err
		}
		if err := f.MergeCell("Data", "G2", "H2"); err != nil {
			return err
		}
		return f.AddSparkline("Data", &excelize.SparklineOptions{Location: []string{"E2"}, Range: []string{"Data!B2:D2"}})
	})
	parts, order := partsOf(t, mustRead(t, file))
	const drawing = "xl/drawings/drawing1.xml"
	i := 0
	parts[drawing] = regexp.MustCompile(`(?s)<xdr:twoCellAnchor[^>]*>.*?<xdr:pic>`).ReplaceAllStringFunc(parts[drawing], func(s string) string {
		i++
		mode, r1, r2, off := "", 1, 1, 80000
		switch i {
		case 2:
			mode, r1, r2 = ` editAs="oneCell"`, 2, 2
		case 3:
			mode = ` editAs="absolute"`
		case 4:
			r2 = 2
		case 5:
			r2, off = 2, 0
		}
		if i == 6 {
			return `<xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>20</xdr:rowOff></xdr:from><xdr:ext cx="80000" cy="80000"/><xdr:pic>`
		}
		return fmt.Sprintf(`<xdr:twoCellAnchor%s><xdr:from><xdr:col>2</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>20</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>90000</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>%d</xdr:rowOff></xdr:to><xdr:pic>`, mode, r1, r2, off)
	})
	if i != 6 {
		t.Fatal("missing pictures", i)
	}
	j := strings.LastIndex(parts[drawing], "</xdr:twoCellAnchor>")
	parts[drawing] = parts[drawing][:j] + strings.Replace(parts[drawing][j:], "twoCellAnchor", "oneCellAnchor", 1)
	return zipOf(t, parts, order)
}

func TestFollowRowObjects(t *testing.T) {
	data := objectBook(t)
	e, err := xlsx.OpenAuto("", data)
	if err != nil {
		t.Fatal(err)
	}
	defer e.Close()
	if _, err := e.SortRange("Data", grid.Range{R1: 2, C1: 1, R2: 3, C2: 5}, []xlsx.SortKey{{Col: 3, Desc: true}}); err != nil || !e.Streaming() {
		t.Fatalf("picture sort did not stream: %v", err)
	}
	for _, c := range []struct {
		name    string
		cmd     []string
		rows    string
		sparks  []string
		merge   string
		message string
	}{
		{"sort", []string{"sort", "BOOK", "Data!A1:E3", "W:desc"}, "2 1 1 1 2 2", []string{"Data!B3:D3:E3"}, "G2:H2", "spans more than one sorted row"},
		{"copy", []string{"copy", "BOOK", "Data!B2:H2", "Data!B6"}, "1 5 2 1 1 1 5 1 5", []string{"Data!B2:D2:E2", "Data!B6:D6:E6"}, "G6:H6", "whole, plain pictures"},
		{"move", []string{"move", "BOOK", "Data!B2:H2", "Data!B6"}, "5 2 1 1 5 5", []string{"Data!B6:D6:E6"}, "G6:H6", "crosses the edge"},
		{"across", []string{"copy", "BOOK", "Data!B2:H2", "Other!B6"}, "1 2 1 1 1 1", []string{"Data!B2:D2:E2"}, "G2:H2", "sparkline at Data!E2 not copied"},
		{"insert", []string{"rows", "insert", "BOOK", "Data!2"}, "2 3 1 2 2 2", []string{"Data!B3:D3:E3"}, "G3:H3", ""},
		{"delete", []string{"rows", "delete", "BOOK", "Data!2"}, "1 1 1 1", nil, "", ""},
		{"clear", []string{"clear", "BOOK", "Data!B2:H2"}, "1 2 1 1 1 1", []string{"Data!B2:D2:E2"}, "G2:H2", ""},
		{"all", []string{"clear", "BOOK", "Data!B2:H2", "--all"}, "1 2 1 1 1 1", nil, "", ""},
	} {
		t.Run(c.name, func(t *testing.T) {
			bothEditors(t, data, [][]string{c.cmd}, func(t *testing.T, said string, parts map[string]string) {
				d, s := parts["xl/drawings/drawing1.xml"], parts["xl/worksheets/sheet1.xml"]
				var rows []string
				for _, m := range regexp.MustCompile(`<xdr:from>.*?<xdr:row>(\d+)</xdr:row>`).FindAllStringSubmatch(d, -1) {
					rows = append(rows, m[1])
				}
				if strings.Join(rows, " ") != c.rows {
					t.Errorf("anchor rows %v, want %s; %s", rows, c.rows, said)
				}
				ids := map[string]bool{}
				for _, m := range regexp.MustCompile(`<xdr:cNvPr id="(\d+)"`).FindAllStringSubmatch(d, -1) {
					if ids[m[1]] {
						t.Errorf("duplicate picture id %s", m[1])
					}
					ids[m[1]] = true
				}
				if len(ids) != len(rows) {
					t.Errorf("missing shape ids")
				}
				if c.name == "sort" {
					if !strings.Contains(d, `<xdr:row>2</xdr:row><xdr:rowOff>80000</xdr:rowOff></xdr:to>`) || !strings.Contains(d, `<xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`) {
						t.Error("wrong end marker")
					}
					before, _ := partsOf(t, data)
					pic := regexp.MustCompile(`(?s)<xdr:pic>.*?</xdr:pic>`)
					if strings.Join(pic.FindAllString(d, -1), "") != strings.Join(pic.FindAllString(before["xl/drawings/drawing1.xml"], -1), "") {
						t.Error("sorting changed the pictures")
					}
				}
				if strings.Count(s, "<x14:sparkline>") != len(c.sparks) {
					t.Errorf("sparkline count, want %v, got %s", c.sparks, regexp.MustCompile(`<x14:sparklineGroups.*`).FindString(s))
				}
				for _, spark := range c.sparks {
					at := strings.LastIndexByte(spark, ':')
					want := "<xm:f>" + spark[:at] + "</xm:f><xm:sqref>" + spark[at+1:] + "</xm:sqref>"
					if !strings.Contains(s, want) {
						t.Errorf("missing %s", want)
					}
				}
				if c.merge == "" && strings.Contains(s, "<mergeCell ") || c.merge != "" && !strings.Contains(s, `ref="`+c.merge+`"`) {
					t.Errorf("wrong merge, want %s", c.merge)
				}
				if !strings.Contains(said, c.message) {
					t.Errorf("missing %s in %s", c.message, said)
				}
			})
		})
	}
}

// A single check box, represented three times, over the same cell. The
// control's reference is different from its anchor and is not a sort key.
func TestFollowBoxAnchors(t *testing.T) {
	parts, order := partsOf(t, streamed(t, placesBook(t)))
	const sheet = "xl/worksheets/sheet1.xml"
	const drawing = "xl/drawings/drawing1.xml"
	const vml = "xl/drawings/vmlDrawing1.vml"
	for _, name := range []string{sheet, drawing} {
		parts[name] = strings.NewReplacer("<xdr:col>13</xdr:col>", "<xdr:col>2</xdr:col>", "<xdr:col>15</xdr:col>", "<xdr:col>2</xdr:col>", "<xdr:row>4</xdr:row>", "<xdr:row>1</xdr:row>").Replace(parts[name])
	}
	parts[vml] = regexp.MustCompile(`<x:Anchor>[^<]+</x:Anchor>`).ReplaceAllString(parts[vml], "<x:Anchor>2, 1, 1, 2, 2, 12, 1, 6</x:Anchor>")
	data := zipOf(t, parts, order)
	for _, c := range []struct {
		name string
		cmd  []string
		row  int
	}{
		{"sort", []string{"sort", "BOOK", "Data!A1:D3", "W:desc"}, 2},
		{"move", []string{"move", "BOOK", "Data!C2", "Data!C20"}, 19},
		{"delete", []string{"rows", "delete", "BOOK", "Data!2"}, -1},
		{"insert", []string{"rows", "insert", "BOOK", "Data!2"}, 2},
		{"copy", []string{"copy", "BOOK", "Data!C2", "Data!C20"}, 1},
	} {
		t.Run(c.name, func(t *testing.T) {
			bothEditors(t, data, [][]string{c.cmd}, func(t *testing.T, said string, got map[string]string) {
				for _, name := range []string{sheet, drawing, vml} {
					var anchor string
					switch name {
					case sheet:
						anchor = regexp.MustCompile(`(?s)<anchor\b.*?</anchor>`).FindString(got[name])
					case drawing:
						for _, a := range regexp.MustCompile(`(?s)<xdr:twoCellAnchor\b.*?</xdr:twoCellAnchor>`).FindAllString(got[name], -1) {
							if strings.Contains(a, "Check Box 1") {
								anchor = a
								break
							}
						}
					case vml:
						// The full editor reserves the low numbers for notes.
						rels := got["xl/worksheets/_rels/sheet1.xml.rels"]
						if m := regexp.MustCompile(`Target="(?:\.\./|/xl/)(drawings/[^"]+\.vml)"`).FindStringSubmatch(rels); m != nil {
							anchor = regexp.MustCompile(`<x:Anchor>[^<]+</x:Anchor>`).FindString(got["xl/"+m[1]])
						}
					}
					if c.row < 0 {
						if anchor != "" || strings.Contains(got[name], "Check Box 1") {
							t.Errorf("%s: control survived", name)
						}
						continue
					}
					if name == vml {
						if want := fmt.Sprintf("<x:Anchor>2, 1, %d, 2, 2, 12, %d, 6</x:Anchor>", c.row, c.row); anchor != want {
							t.Errorf("want %s got %s", want, anchor)
						}
					} else if strings.Count(anchor, fmt.Sprintf("<xdr:row>%d</xdr:row>", c.row)) != 2 {
						t.Errorf("%s: want row %d, got %.400s", name, c.row, anchor)
					}
				}
				if c.name == "copy" && !strings.Contains(said, "controls") {
					t.Errorf("missing warning: %s", said)
				}
			})
		})
	}
}

func TestFollowObjectsAfterDuplicates(t *testing.T) {
	before := followBook(t, func(f *excelize.File) error {
		for i, key := range []string{"a", "a", "b", "b", "c"} {
			if err := f.SetCellStr("Data", fmt.Sprintf("A%d", i+2), key); err != nil {
				return err
			}
			if err := f.MergeCell("Data", fmt.Sprintf("F%d", i+2), fmt.Sprintf("G%d", i+2)); err != nil {
				return err
			}
			if err := f.AddShape("Data", &excelize.Shape{Cell: fmt.Sprintf("C%d", i+2), Type: "rect", Width: 8, Height: 8, Paragraph: []excelize.RichTextRun{{Text: fmt.Sprintf("Entry%d", i+2)}}}); err != nil {
				return err
			}
		}
		return f.AddSparkline("Data", &excelize.SparklineOptions{Location: []string{"E3", "E6"}, Range: []string{"Data!B3:D3", "Data!B6:D6"}})
	})
	parts, order := partsOf(t, mustRead(t, before))
	const d = "xl/drawings/drawing1.xml"
	parts[d] = regexp.MustCompile(`<xdr:twoCellAnchor[^>]*>`).ReplaceAllString(parts[d], "<xdr:twoCellAnchor>")
	data := zipOf(t, parts, order)
	bothEditors(t, data, [][]string{{"script", "BOOK", "-e", `workbook.getWorksheet("Data").getRange("A1:G6").removeDuplicates([0],true)`}}, func(t *testing.T, said string, got map[string]string) {
		anchors := regexp.MustCompile(`(?s)<xdr:twoCellAnchor\b.*?</xdr:twoCellAnchor>`).FindAllString(got[d], -1)
		if len(anchors) != 3 {
			t.Fatalf("got %d anchors; %s", len(anchors), said)
		}
		s := got["xl/worksheets/sheet1.xml"]
		for i, old := range []int{2, 4, 6} {
			if !strings.Contains(anchors[i], fmt.Sprintf("Entry%d", old)) || strings.Count(anchors[i], fmt.Sprintf("<xdr:row>%d</xdr:row>", i+1)) != 2 {
				t.Errorf("wrong shape at row %d: %.400s", i+2, anchors[i])
			}
			if !strings.Contains(s, fmt.Sprintf(`ref="F%d:G%d"`, i+2, i+2)) {
				t.Errorf("missing merge at %d", i+2)
			}
		}
		if !strings.Contains(s, "<xm:f>Data!B4:D4</xm:f><xm:sqref>E4</xm:sqref>") || strings.Count(s, "<x14:sparkline>") != 1 {
			t.Errorf("wrong sparkline: %s", regexp.MustCompile(`<x14:sparklineGroups.*`).FindString(s))
		}
	})
}

// An in-cell check box is a boolean with an XF complement, not a shape.
// Exercise the style index separately from what the feature bag says.
func TestFollowCellControlStyle(t *testing.T) {
	before := followBook(t, func(f *excelize.File) error {
		return f.SetCellBool("Data", "B2", true)
	})
	parts, order := partsOf(t, mustRead(t, before))
	const styles = "xl/styles.xml"
	const sheet = "xl/worksheets/sheet1.xml"
	const box = `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><extLst><ext uri="urn:control"><b:xfComplement xmlns:b="urn:box" i="0"/></ext></extLst></xf>`
	if !strings.Contains(parts[styles], `<cellXfs count="1">`) {
		t.Fatal("expected one style")
	}
	parts[styles] = strings.NewReplacer(`<cellXfs count="1">`, `<cellXfs count="2">`, "</cellXfs>", box+"</cellXfs>").Replace(parts[styles])
	parts[sheet] = strings.Replace(parts[sheet], `<c r="B2"`, `<c r="B2" s="1"`, 1)
	data := zipOf(t, parts, order)
	for _, c := range []struct {
		name string
		cmd  []string
		want string
	}{
		{"sort", []string{"sort", "BOOK", "Data!A1:D3", "W:desc"}, "B3"},
		{"move", []string{"move", "BOOK", "Data!B2", "Data!B8"}, "B8"},
		{"copy", []string{"copy", "BOOK", "Data!B2", "Data!B8"}, "B2 B8"},
		{"insert", []string{"rows", "insert", "BOOK", "Data!2"}, "B3"},
		{"delete", []string{"rows", "delete", "BOOK", "Data!2"}, ""},
		{"clear", []string{"clear", "BOOK", "Data!B2"}, "B2"},
		{"all", []string{"clear", "BOOK", "Data!B2", "--all"}, ""},
	} {
		t.Run(c.name, func(t *testing.T) {
			bothEditors(t, data, [][]string{c.cmd}, func(t *testing.T, said string, got map[string]string) {
				if !strings.Contains(got[styles], "xfComplement") {
					t.Error("lost the XF complement")
				}
				var cells []string
				for _, m := range regexp.MustCompile(`<c r="(B\d+)"[^>]* s="1"`).FindAllStringSubmatch(got[sheet], -1) {
					cells = append(cells, m[1])
				}
				if strings.Join(cells, " ") != c.want {
					t.Errorf("style moved to %v, want %q: %s", cells, c.want, said)
				}
			})
		})
	}
}
