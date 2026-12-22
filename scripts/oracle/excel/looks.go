package excel

import (
	"encoding/xml"
	"fmt"
	"strings"
)

// looks lists the cells of every sheet that have a border, empty ones too:
// each side's line, in the order left, right, top, bottom.
func (b *Book) looks() []string {
	var out []string
	var wb struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
			ID   string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"sheets>sheet"`
	}
	_, top := b.rels("")
	main := top["officeDocument"][0]
	if xml.Unmarshal(b.files[main], &wb) != nil {
		return nil
	}
	parts, byType := b.rels(main)
	type side struct {
		Style string `xml:"style,attr"`
	}
	var st struct {
		Borders []struct {
			Left   side `xml:"left"`
			Right  side `xml:"right"`
			Top    side `xml:"top"`
			Bottom side `xml:"bottom"`
		} `xml:"borders>border"`
		Xfs []struct {
			Border int `xml:"borderId,attr"`
		} `xml:"cellXfs>xf"`
	}
	for _, p := range byType["styles"] {
		xml.Unmarshal(b.files[p], &st)
	}
	for _, s := range wb.Sheets {
		var ws struct {
			Rows []struct {
				Cells []struct {
					At    string `xml:"r,attr"`
					Style int    `xml:"s,attr"`
				} `xml:"c"`
			} `xml:"sheetData>row"`
		}
		xml.Unmarshal(b.files[parts[s.ID]], &ws)
		for _, r := range ws.Rows {
			for _, c := range r.Cells {
				if c.Style >= len(st.Xfs) || st.Xfs[c.Style].Border >= len(st.Borders) {
					continue
				}
				d := st.Borders[st.Xfs[c.Style].Border]
				var sides []string
				for _, x := range []struct{ name, style string }{{"left", d.Left.Style}, {"right", d.Right.Style}, {"top", d.Top.Style}, {"bottom", d.Bottom.Style}} {
					if x.style != "" && x.style != "none" {
						sides = append(sides, x.name+" "+x.style)
					}
				}
				if len(sides) > 0 {
					out = append(out, fmt.Sprintf("on %s: %s has lines %s", s.Name, c.At, strings.Join(sides, ", ")))
				}
			}
		}
	}
	return out
}
