package xlsx

import (
	"encoding/xml"
	"path"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// RenderDrawings locates the sparkline cells and shapes the renderer leaves
// out. Like Pictures, it looks only at the sheet being drawn. RenderRules
// already tells us whether we need to open the worksheet for sparklines.
func RenderDrawings(data []byte, sheet string, sparks bool) (cells []grid.Range, shapes []Drawn) {
	p, err := packageOf(data)
	if err != nil {
		return nil, nil
	}
	_, _, parts, err := p.workbookParts()
	part := parts[sheet]
	if err != nil || part == "" {
		return nil, nil
	}
	if sparks {
		b, _ := p.readSized(part)
		head, tail := outsideCells(b)
		var x struct {
			Locations []string `xml:"extLst>ext>sparklineGroups>sparklineGroup>sparklines>sparkline>sqref"`
		}
		if xml.Unmarshal(append(head, tail...), &x) == nil {
			for _, ref := range x.Locations {
				if at, err := firstRange(ref); err == nil {
					cells = append(cells, at)
				}
			}
		}
	}
	rels, _ := p.rels(relsOf(part), path.Dir(part))
	for _, rel := range rels {
		if strings.HasSuffix(rel.Type, "/drawing") || strings.HasSuffix(rel.Type, "/vmlDrawing") {
			shapes = append(shapes, p.renderShapes(rel.Target)...)
		}
	}
	return cells, shapes
}

// A shape in a group lies at the group's anchor. Read the text-box flag
// rather than guessing from a shape's name (which the author can change).
func (p *pkg) renderShapes(part string) (out []Drawn) {
	r, err := p.open(part)
	if err != nil {
		return nil
	}
	defer r.Close()
	d := xml.NewDecoder(r)
	var at Place
	for {
		tok, err := d.Token()
		if err != nil {
			return out
		}
		t, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		switch t.Name.Local {
		case "oneCellAnchor", "twoCellAnchor", "absoluteAnchor":
			at = Place{}
		case "from", "to":
			var m struct {
				Row int `xml:"row"`
				Col int `xml:"col"`
			}
			if d.DecodeElement(&m, &t) != nil {
				return out
			}
			if t.Name.Local == "from" {
				at.Row, at.Col = m.Row+1, m.Col+1
			} else {
				at.ToRow, at.ToCol = m.Row+1, m.Col+1
			}
		case "Fallback":
			if d.Skip() != nil {
				return out
			}
		case "ClientData":
			// VML uses the same part for buttons and notes.
			kind := attr(t, "ObjectType")
			if kind == "" || kind == "Note" || kind == "Pict" {
				continue
			}
			var form struct {
				Anchor string `xml:"Anchor"`
			}
			if d.DecodeElement(&form, &t) != nil {
				return out
			}
			item := Drawn{Kind: "form control"}
			if kind == "Button" {
				item.Kind = "button"
			}
			if a := strings.Split(form.Anchor, ","); len(a) == 8 {
				for i, pos := range []*int{&item.Col, &item.Row, &item.ToCol, &item.ToRow} {
					if v, err := strconv.Atoi(strings.TrimSpace(a[2*i])); err == nil {
						*pos = v + 1
					}
				}
			}
			out = append(out, item)
		case "sp", "cxnSp":
			var shape struct {
				Properties struct {
					Name   string `xml:"name,attr"`
					Hidden string `xml:"hidden,attr"`
				} `xml:"nvSpPr>cNvPr"`
				Flags struct {
					TextBox string `xml:"txBox,attr"`
				} `xml:"nvSpPr>cNvSpPr"`
			}
			if d.DecodeElement(&shape, &t) != nil {
				return out
			}
			if !truthy(shape.Properties.Hidden) {
				kind := "shape"
				if truthy(shape.Flags.TextBox) {
					kind = "text box"
				}
				out = append(out, Drawn{Place: at, Kind: kind, Name: shape.Properties.Name})
			}
		}
	}
}
