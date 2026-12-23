package excel

import (
	"encoding/xml"
	"fmt"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// node is any element, its attributes and children in order.
type node struct {
	XMLName  xml.Name
	Attrs    []xml.Attr `xml:",any,attr"`
	Children []node     `xml:",any"`
}

// says writes an element's name, attributes by name, and children.
func (n node) says() string {
	var at []string
	for _, a := range n.Attrs {
		if a.Name.Space == "" && a.Name.Local != "xmlns" { // not what programs mark for themselves (xr:uid)
			at = append(at, fmt.Sprintf(" %s=%q", a.Name.Local, a.Value))
		}
	}
	sort.Strings(at)
	s := n.XMLName.Local + strings.Join(at, "")
	if len(n.Children) == 0 {
		return s
	}
	var in []string
	for _, c := range n.Children {
		in = append(in, c.says())
	}
	return s + " (" + strings.Join(in, ", ") + ")"
}

// filtered lists what filters there are, a sheet's own and its tables', as the
// file has them, the hidden name a sheet's own goes by, whether the sheet says
// it is filtered, and the rows hidden.
func (b *Book) filtered() []string {
	var out []string
	var wb struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
			ID   string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"sheets>sheet"`
		Names []struct {
			Name   string `xml:"name,attr"`
			Sheet  int    `xml:"localSheetId,attr"`
			Hidden string `xml:"hidden,attr"`
			Text   string `xml:",chardata"`
		} `xml:"definedNames>definedName"`
	}
	_, top := b.rels("")
	main := top["officeDocument"][0]
	if xml.Unmarshal(b.files[main], &wb) != nil {
		return nil
	}
	parts, _ := b.rels(main)
	for i, s := range wb.Sheets {
		var ws struct {
			Pr struct {
				Mode string `xml:"filterMode,attr"`
			} `xml:"sheetPr"`
			Filter *node `xml:"autoFilter"`
			Sort   *node `xml:"sortState"`
		}
		xml.Unmarshal(b.files[parts[s.ID]], &ws)
		if ws.Pr.Mode == "1" || ws.Pr.Mode == "true" {
			out = append(out, "on "+s.Name+": in filter mode")
		}
		if ws.Filter != nil {
			out = append(out, "on "+s.Name+": "+ws.Filter.says())
		}
		if ws.Sort != nil {
			out = append(out, "on "+s.Name+": "+ws.Sort.says())
		}
		for _, n := range wb.Names {
			if n.Name == "_xlnm._FilterDatabase" && n.Sheet == i {
				out = append(out, "on "+s.Name+": filter name is "+quoted.ReplaceAllString(n.Text, "$1!")+map[bool]string{true: ", hidden"}[n.Hidden == "1" || n.Hidden == "true"])
			}
		}
		_, of := b.rels(parts[s.ID])
		for _, part := range of["table"] {
			var t struct {
				Name   string `xml:"displayName,attr"`
				Filter *node  `xml:"autoFilter"`
			}
			xml.Unmarshal(b.files[part], &t)
			if t.Filter != nil {
				out = append(out, "on "+s.Name+": table "+t.Name+" "+t.Filter.says())
			}
		}
		if sh := b.Sheet(s.Name); sh != nil {
			for _, l := range sh.Lines {
				if l.Hidden && !l.Cols {
					out = append(out, "on "+s.Name+": "+l.String())
				}
			}
		}
	}
	return out
}

// formats lists the number format of every cell that has one of its own.
func (b *Book) formats() []string {
	var out []string
	for _, s := range b.Sheets {
		for _, c := range s.Sorted() {
			if c.Format != "" && c.Format != "General" {
				out = append(out, fmt.Sprintf("on %s: %s shows as %s", s.Name, grid.CellName(c.Row, c.Col), c.Format))
			}
		}
	}
	return out
}
