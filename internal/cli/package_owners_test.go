package cli

import (
	"bytes"
	"encoding/xml"
	"image"
	"image/png"
	"io"
	"path"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// Check from the XML, independently of the package reader. Include
// embedded drawings and external links, not just worksheet r:ids.
func checkOwners(t *testing.T, parts map[string]string) {
	t.Helper()
	for part, body := range parts {
		if !strings.HasSuffix(part, ".xml") {
			continue
		}
		rels := path.Join(path.Dir(part), "_rels", path.Base(part)+".rels")
		var list struct {
			Rel []struct {
				ID     string `xml:"Id,attr"`
				Target string `xml:"Target,attr"`
				Mode   string `xml:"TargetMode,attr"`
			} `xml:"Relationship"`
		}
		if s := parts[rels]; s != "" {
			if err := xml.Unmarshal([]byte(s), &list); err != nil {
				t.Fatal(err)
			}
		}
		ids := map[string]bool{}
		for _, r := range list.Rel {
			ids[r.ID] = true
			target, absolute := strings.CutPrefix(r.Target, "/")
			if !absolute {
				target = path.Join(path.Dir(part), target)
			}
			if _, ok := parts[target]; !ok && r.Mode != "External" {
				t.Errorf("%s: missing %s", rels, target)
			}
		}
		d := xml.NewDecoder(strings.NewReader(body))
		for {
			tok, err := d.Token()
			if err == io.EOF {
				break
			}
			if err != nil {
				t.Fatalf("%s: %v", part, err)
			}
			if el, ok := tok.(xml.StartElement); ok {
				for _, a := range el.Attr {
					if strings.HasSuffix(a.Name.Space, "/relationships") && a.Value != "" && !ids[a.Value] {
						t.Errorf("%s: missing %s", part, a.Value)
					}
				}
			}
		}
	}
}

func TestDeletedPartOwners(t *testing.T) {
	var imageData bytes.Buffer
	if err := png.Encode(&imageData, image.NewNRGBA(image.Rect(0, 0, 3, 5))); err != nil {
		t.Fatal(err)
	}
	for _, shared := range []bool{false, true} {
		file := followBook(t, func(f *excelize.File) error {
			if _, err := f.NewSheet("Private"); err != nil {
				return err
			}
			add := func(sheet string) error {
				return f.AddPictureFromBytes(sheet, "C2", &excelize.Picture{Extension: ".png", File: imageData.Bytes()})
			}
			if shared {
				if err := add("Data"); err != nil {
					return err
				}
			}
			return add("Private")
		})
		p, order := partsOf(t, mustRead(t, file))
		const rel = "xl/worksheets/_rels/sheet2.xml.rels"
		p[rel] = strings.Replace(p[rel], "</Relationships>", `<Relationship Id="extra" Type="urn:example:private" Target="../embeddings/owned.bin"/></Relationships>`, 1)
		const part = "xl/embeddings/owned.bin"
		const other = "xl/embeddings/unfamiliar.bin"
		p[part], p[other] = "DetachedPayload", "UnrelatedPayload"
		// Excelize already registered .bin for VBA with the picture.
		for _, name := range []string{part, other} {
			p["[Content_Types].xml"] = strings.Replace(p["[Content_Types].xml"], "</Types>", `<Override PartName="/`+name+`" ContentType="application/octet-stream"/></Types>`, 1)
		}
		orig := zipOf(t, p, append(order, part, other))
		for _, mode := range []string{"always", "never"} {
			t.Setenv("SHEETS_STREAM", mode)
			writeText(t, file, string(orig))
			if out, code := runCLI("", "sheet", "delete", file, "Private", "--force"); code != 0 {
				t.Fatal(out)
			}
			parts, _ := partsOf(t, mustRead(t, file))
			checkOwners(t, parts)
			found := false
			for k, s := range parts {
				if strings.Contains(s, "DetachedPayload") || strings.Contains(s, "owned.bin") {
					t.Errorf("deleted payload in %s", k)
				}
				if strings.Contains(s, imageData.String()) {
					found = true
				}
			}
			if shared != found || parts[other] != "UnrelatedPayload" {
				t.Errorf("%s: picture present %v, want %v, unrelated %q", mode, found, shared, parts[other])
			}
		}
	}
}

func TestExtensionOwnsCache(t *testing.T) {
	for _, group := range []string{"timelineCachePivotCaches", "pivotCaches"} {
		p, order := partsOf(t, pivotBook(t))
		const wb = "xl/workbook.xml"
		const rels = "xl/_rels/workbook.xml.rels"
		const part = "xl/pivotCache/pivotCacheDefinition91.xml"
		p[wb] = strings.Replace(p[wb], "</workbook>", `<extLst><ext xmlns:x="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" uri="{A2CB5862-8E78-49C6-8D9D-AF26E26ADB89}"><x:`+group+`><pivotCache cacheId="91" r:id="cache91"/></x:`+group+`></ext></extLst></workbook>`, 1)
		p[rels] = strings.Replace(p[rels], "</Relationships>", `<Relationship Id="cache91" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition91.xml"/></Relationships>`, 1)
		p["[Content_Types].xml"] = strings.Replace(p["[Content_Types].xml"], "</Types>", `<Override PartName="/`+part+`" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>`, 1)
		p[part] = p["xl/pivotCache/pivotCacheDefinition1.xml"]
		if p[part] == "" {
			t.Fatal("missing source cache")
		}
		orig := zipOf(t, p, append(order, part))
		for _, mode := range []string{"always", "never"} {
			t.Setenv("SHEETS_STREAM", mode)
			file := filepath.Join(t.TempDir(), "extension.xlsx")
			writeText(t, file, string(orig))
			if out, code := runCLI("", "set", file, "Data!J10", "1"); code != 0 {
				t.Fatal(out)
			}
			parts, _ := partsOf(t, mustRead(t, file))
			if parts[part] == "" || !strings.Contains(parts[wb], "cache91") {
				t.Errorf("%s: lost %s", mode, group)
			}
			checkOwners(t, parts)
		}
	}
}

func TestInheritedCleanupNotice(t *testing.T) {
	file := followBook(t, func(f *excelize.File) error { return nil })
	p, order := partsOf(t, mustRead(t, file))
	const sst = "xl/sharedStrings.xml"
	p[sst] = strings.Replace(p[sst], "</sst>", "<si><t>EarlierSecret</t></si></sst>", 1)
	const part = "xl/charts/old.xml"
	p[part] = "<obsolete>EarlierSecret</obsolete>"
	orig := zipOf(t, p, append(order, part))
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		for _, flag := range []string{"--json", "--json=false"} {
			writeText(t, file, string(orig))
			got, code := runCLI("", "set", file, "Data!C2", "19", flag)
			if code != 0 || !strings.Contains(got, "unused shared text") || !strings.Contains(got, "unreferenced workbook parts") || strings.Contains(got, "EarlierSecret") {
				t.Errorf("%s: %s", mode, got)
			}
			next, code := runCLI("", "set", file, "Data!C2", "22", flag)
			if code != 0 || strings.Contains(next, "unused shared text") || strings.Contains(next, "unreferenced workbook parts") {
				t.Errorf("already removed: %s", next)
			}
		}
	}
}
