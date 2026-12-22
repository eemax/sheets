package excel

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"regexp"
	"sort"
	"strings"
)

// Places lists what of a workbook, besides its cells' own formulas, names a
// cell, a range, a sheet or a name: a line each, by the part and the sheet
// that holds it, in the file's order. It reads the XML itself, so that a test
// can hold sheets to Excel without asking sheets.
func Places(data []byte) ([]string, error) {
	z, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	files := map[string][]byte{}
	for _, f := range z.File {
		r, err := f.Open()
		if err != nil {
			return nil, err
		}
		b, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			return nil, err
		}
		files[f.Name] = b
	}
	type rel struct {
		ID     string `xml:"Id,attr"`
		Type   string `xml:"Type,attr"`
		Target string `xml:"Target,attr"`
		Mode   string `xml:"TargetMode,attr"`
	}
	rels := func(part string) []rel {
		var x struct {
			R []rel `xml:"Relationship"`
		}
		xml.Unmarshal(files[path.Join(path.Dir(part), "_rels", path.Base(part)+".rels")], &x)
		for i, r := range x.R {
			if r.Mode == "External" || strings.HasPrefix(r.Target, "#") {
				continue
			}
			if strings.HasPrefix(r.Target, "/") {
				x.R[i].Target = r.Target[1:]
			} else {
				x.R[i].Target = path.Join(path.Dir(part), r.Target)
			}
		}
		return x.R
	}
	var book struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
			ID   string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"sheets>sheet"`
	}
	const wb = "xl/workbook.xml"
	if err := xml.Unmarshal(files[wb], &book); err != nil {
		return nil, err
	}
	var out []string
	seen := map[string]bool{}
	var walk func(home, part string)
	walk = func(home, part string) {
		if seen[part] || files[part] == nil {
			return
		}
		seen[part] = true
		ext := path.Ext(part)
		if ext != ".xml" && ext != ".vml" {
			return
		}
		out = append(out, placesIn(home, files[part])...)
		if part == wb {
			return
		}
		for _, r := range rels(part) {
			if strings.HasPrefix(r.Target, "#") {
				out = append(out, home+" drawing link "+r.Target)
				continue
			}
			walk(home, r.Target)
		}
	}
	walk("(workbook)", wb)
	for _, s := range book.Sheets {
		for _, r := range rels(wb) {
			if r.ID == s.ID {
				walk(s.Name, r.Target)
			}
		}
	}
	var rest []string
	for name := range files {
		if regexp.MustCompile(`^xl/(slicerCaches|pivotCache)/[^/]*Definition|^xl/slicerCaches/[^/]+$`).MatchString(name) && !seen[name] {
			rest = append(rest, name)
		}
	}
	sort.Strings(rest)
	for _, name := range rest {
		walk("(workbook)", name)
	}
	return out, nil
}

// The attributes that name a place, by element ("*": any), and the elements
// whose text does.
var (
	placeAttrs = map[string]string{
		"autoFilter": "ref", "filterColumn": "colId", "sortState": "ref", "sortCondition": "ref",
		"brk": "id", "protectedRange": "sqref", "ignoredError": "sqref", "cellWatch": "r", "scenarios": "sqref", "inputCells": "r",
		"conditionalFormatting": "sqref", "dataValidation": "sqref", "hyperlink": "ref location", "mergeCell": "ref",
		"location": "ref", "worksheetSource": "ref name sheet", "sp": "textlink", "controlPr": "linkedCell listFillRange", "formControlPr": "fmlaLink fmlaRange fmlaGroup fmlaTxbx",
		"table": "ref", "comment": "ref", "tableSlicerCache": "tableId column", "pivotTable": "tabId name", "cameraTool": "cellRange",
		"dataRef": "ref sheet name",
	}
	placeText = map[string]bool{"sqref": true, "calculatedColumnFormula": true, "totalsRowFormula": true, "FmlaLink": true, "FmlaRange": true, "FmlaGroup": true, "FmlaTxbx": true, "FmlaPict": true, "formula": true, "formula1": true, "formula2": true, "definedName": true}
)

func placesIn(home string, b []byte) []string {
	var out []string
	d := xml.NewDecoder(bytes.NewReader(b))
	d.Strict = false
	var stack []string
	text, anchor := "", []string{}
	attr := func(s xml.StartElement, name string) string {
		for _, a := range s.Attr {
			if a.Name.Local == name {
				return a.Value
			}
		}
		return ""
	}
	label := ""
	for {
		t, err := d.Token()
		if err != nil {
			return out
		}
		switch t := t.(type) {
		case xml.StartElement:
			n := t.Name.Local
			if n == "sheetData" {
				for {
					c, err := d.Token()
					if err != nil {
						return out
					}
					if e, ok := c.(xml.EndElement); ok && e.Name.Local == n {
						break
					}
					// Of the cells' formulas, what a what-if data table is about.
					if f, ok := c.(xml.StartElement); ok && f.Name.Local == "f" && attr(f, "t") == "dataTable" {
						for _, a := range []string{"ref", "r1", "r2", "del1", "del2"} {
							if v := attr(f, a); v != "" {
								out = append(out, home+" f "+a+" "+v)
							}
						}
					}
				}
				continue
			}
			stack, text = append(stack, n), ""
			switch n {
			case "twoCellAnchor", "oneCellAnchor", "anchor":
				anchor, label = nil, n+" "+attr(t, "editAs")
			case "definedName":
				label = attr(t, "name")
			case "cNvPr":
				if len(anchor) > 0 {
					out = append(out, fmt.Sprintf("%s anchor %s %q %s", home, strings.TrimSpace(label), attr(t, "name"), strings.Join(anchor, ",")))
					anchor = nil
				}
			}
			for _, a := range strings.Fields(placeAttrs[n]) {
				if v := attr(t, a); v != "" {
					out = append(out, home+" "+n+" "+a+" "+v)
				}
			}
		case xml.CharData:
			text += string(t)
		case xml.EndElement:
			n := t.Name.Local
			parent := ""
			if len(stack) > 1 {
				parent = stack[len(stack)-2]
			}
			if len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
			switch {
			case (n == "row" || n == "col") && (parent == "from" || parent == "to"):
				anchor = append(anchor, n[:1]+strings.TrimSpace(text))
			case n == "definedName":
				out = append(out, home+" name "+label+" "+text)
			case placeText[n] || n == "f":
				out = append(out, home+" "+parent+" "+n+" "+text)
			}
			text = ""
		}
	}
}
