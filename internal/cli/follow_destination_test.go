package cli

import (
	"encoding/xml"
	"fmt"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func destinationXML(t *testing.T, raw string) invElement {
	t.Helper()
	var root invElement
	if err := xml.Unmarshal([]byte(raw), &root); err != nil {
		t.Fatal(err)
	}
	return root
}

func destinationBool(t *testing.T, sheet invElement, ref string) invElement {
	t.Helper()
	for _, c := range sheet.all("c") {
		if c.attr("r") == ref && c.attr("t") == "b" && c.first("v").Text == "1" {
			return c
		}
	}
	t.Fatalf("missing TRUE at %s", ref)
	return invElement{}
}

// Check what arrived, not just what survived on the source. The button
// exists only in VML, beside drawings stored in a different part.
func TestFollowObjectDestinations(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	p, order := partsOf(t, inventoryBook(t))
	p[invVML] = strings.NewReplacer(`ObjectType="Checkbox"`, `ObjectType="Button"`,
		"12, 1, 1, 2, 12, 12, 1, 6", "7, 1, 2, 2, 7, 12, 2, 6").Replace(p[invVML])
	p[invSheet] = strings.ReplaceAll(p[invSheet], ">J7<", ">H7<")
	const g3 = `<xdr:twoCellAnchor editAs="twoCell"><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row>`
	p[invDraw] = strings.Replace(p[invDraw], g3, strings.Replace(g3, `"twoCell"`, `"absolute"`, 1), 1)
	// Excel gives each object a creation ID in addition to its shape ID.
	i := 0
	p[invDraw] = regexp.MustCompile(`</xdr:cNvPr>`).ReplaceAllStringFunc(p[invDraw], func(tag string) string {
		i++
		return fmt.Sprintf(`<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
			<a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{00000000-0008-0000-0000-%012d}"/></a:ext>
			<a:ext uri="urn:test"><other xmlns="urn:test"/></a:ext>
		</a:extLst>`, i) + tag
	})
	data := zipOf(t, p, order)
	for _, c := range []struct{ cmd, dst string }{
		{"copy", "Data!G12"},
		{"copy", "Away!G12"},
		{"move", "Away!G12"},
	} {
		t.Run(c.cmd+c.dst, func(t *testing.T) {
			bothEditors(t, data, [][]string{{c.cmd, "BOOK", "Data!G2:H7", c.dst}}, func(t *testing.T, said string, got map[string]string) {
				for _, want := range []string{"button at Data!H3", "fixed drawing at Data!G3"} {
					if !strings.Contains(said, want) {
						t.Errorf("missing %s: %s", want, said)
					}
				}
				part := invSheet
				if c.dst == "Away!G12" {
					part = "xl/worksheets/sheet3.xml"
				}
				cell := destinationBool(t, destinationXML(t, got[part]), "G14")
				xfs := destinationXML(t, got["xl/styles.xml"]).first("cellXfs").Children
				style, err := strconv.Atoi(cell.attr("s"))
				if err != nil || style < 0 || style >= len(xfs) || xfs[style].first("xfComplement").attr("i") != "0" {
					t.Errorf("missing cell check box at G14: %s", said)
				}
				if c.dst == "Away!G12" {
					spark := "sparkline at Data!H7"
					if c.cmd == "move" {
						spark = "sparkline Data!H7"
					}
					for _, want := range []string{"drawings at Data!G2, Data!H2", spark} {
						if !strings.Contains(said, want) {
							t.Errorf("missing %s: %s", want, said)
						}
					}
					return
				}
				at := map[string]invElement{}
				for _, a := range destinationXML(t, got[invDraw]).all("twoCellAnchor") {
					from := a.first("from")
					r, _ := strconv.Atoi(from.first("row").Text)
					col, _ := strconv.Atoi(from.first("col").Text)
					at[grid.CellName(r+1, col+1)] = a
				}
				for _, col := range []string{"G", "H"} {
					src, dst := at[col+"2"], at[col+"12"]
					id := dst.first("cNvPr").attr("id")
					if src.first("creationId").attr("id") == "" || dst.first("creationId").attr("id") != "" || id == "" || id == src.first("cNvPr").attr("id") {
						t.Errorf("wrong source or copy identity at column %s: %s", col, said)
					}
					if dst.first("other").XMLName.Space != "urn:test" {
						t.Errorf("lost the adjacent extension at %s12", col)
					}
				}
				if _, ok := at["G13"]; ok {
					t.Error("copied the fixed picture")
				}
				if id := at["G12"].first("blip").attr("embed"); id == "" || id != at["G2"].first("blip").attr("embed") || at["H12"].first("t").Text != "Caption" {
					t.Error("wrong picture or shape at destination")
				}
				if !strings.Contains(got[invSheet], ">H17<") {
					t.Error("sparkline missing at destination")
				}
			})
		})
	}
}

func TestBringCheckBoxWarning(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	from := filepath.Join(t.TempDir(), "source.xlsm")
	writeText(t, from, string(inventoryBook(t)))
	bothEditors(t, objectBook(t), [][]string{{"sheet", "copy", "BOOK", "Data", "Imported", "--from", from}}, func(t *testing.T, said string, got map[string]string) {
		if !strings.Contains(said, "in-cell check box at Data!G4") {
			t.Errorf("no warning about the missing check box: %s", said)
		}
		destinationBool(t, destinationXML(t, got["xl/worksheets/sheet3.xml"]), "G4")
	})
	bothEditors(t, objectBook(t), [][]string{{"sheet", "copy", "BOOK", "Away", "Imported", "--from", from}}, func(t *testing.T, said string, _ map[string]string) {
		if strings.Contains(said, "in-cell check box") {
			t.Errorf("warning about a check box on another sheet: %s", said)
		}
	})
}
