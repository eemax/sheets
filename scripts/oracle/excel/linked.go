package excel

import (
	"encoding/xml"
	"fmt"
	"sort"
	"strings"
)

// linked lists what reads cells from outside them and is easily left behind
// when they move: each sheet's sparklines, by their cell and what they draw,
// drawings by where they stand and the cell they show, the columns tables are
// filtered by, the rows hidden, and what names, rules and validations say.
func (b *Book) linked() []string {
	var out []string
	var wb struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
			ID   string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"sheets>sheet"`
		Names []struct {
			Name string `xml:"name,attr"`
			Text string `xml:",chardata"`
		} `xml:"definedNames>definedName"`
	}
	_, top := b.rels("")
	main := top["officeDocument"][0]
	if xml.Unmarshal(b.files[main], &wb) != nil {
		return nil
	}
	for _, n := range wb.Names {
		if !strings.HasPrefix(n.Name, "_xl") && !strings.HasPrefix(n.Name, "_sheets") {
			out = append(out, "name "+n.Name+" is "+n.Text)
		}
	}
	parts, _ := b.rels(main)
	for _, s := range wb.Sheets {
		var ws struct {
			Sparks []struct {
				F     string `xml:"f"`
				Sqref string `xml:"sqref"`
			} `xml:"extLst>ext>sparklineGroups>sparklineGroup>sparklines>sparkline"`
			Drawing *struct{} `xml:"drawing"`
			Rules   []struct {
				Sqref string   `xml:"sqref,attr"`
				F     []string `xml:"cfRule>formula"`
			} `xml:"conditionalFormatting"`
			Checks []struct {
				Sqref string `xml:"sqref,attr"`
				F     string `xml:"formula1"`
			} `xml:"dataValidations>dataValidation"`
			// Those that read another sheet, in Excel 2010's list.
			Rules14 []struct {
				Sqref string   `xml:"sqref"`
				F     []string `xml:"cfRule>f"`
			} `xml:"extLst>ext>conditionalFormattings>conditionalFormatting"`
			Checks14 []struct {
				Sqref string `xml:"sqref"`
				F     string `xml:"formula1>f"`
			} `xml:"extLst>ext>dataValidations>dataValidation"`
		}
		xml.Unmarshal(b.files[parts[s.ID]], &ws)
		for _, k := range ws.Sparks {
			out = append(out, fmt.Sprintf("on %s: sparkline %s draws %s", s.Name, k.Sqref, k.F))
		}
		for _, r := range ws.Rules {
			out = append(out, fmt.Sprintf("on %s: rule over %s says %s", s.Name, r.Sqref, strings.Join(r.F, "; ")))
		}
		for _, c := range ws.Checks {
			out = append(out, fmt.Sprintf("on %s: validation over %s says %s", s.Name, c.Sqref, c.F))
		}
		for _, r := range ws.Rules14 {
			out = append(out, fmt.Sprintf("on %s: rule over %s says %s", s.Name, r.Sqref, strings.Join(r.F, "; ")))
		}
		for _, c := range ws.Checks14 {
			out = append(out, fmt.Sprintf("on %s: validation over %s says %s", s.Name, c.Sqref, c.F))
		}
		_, of := b.rels(parts[s.ID])
		if ws.Drawing == nil {
			of["drawing"] = nil
		}
		for _, part := range of["drawing"] {
			type mark struct {
				Col int `xml:"col"`
				Row int `xml:"row"`
			}
			var d struct {
				A []struct {
					As   string `xml:"editAs,attr"`
					From mark   `xml:"from"`
					To   mark   `xml:"to"`
					Sp   *struct {
						Link string `xml:"textlink,attr"`
					} `xml:"sp"`
				} `xml:"twoCellAnchor"`
			}
			xml.Unmarshal(b.files[part], &d)
			for _, a := range d.A {
				if a.As == "absolute" {
					continue // it stays where it is drawn, whatever cells are there
				}
				l := fmt.Sprintf("on %s: drawn from row %d, column %d to row %d, column %d", s.Name, a.From.Row+1, a.From.Col+1, a.To.Row+1, a.To.Col+1)
				if a.As != "" && a.As != "twoCell" {
					l += ", " + a.As
				}
				if a.Sp != nil && a.Sp.Link != "" {
					l += ", shows " + a.Sp.Link
				}
				out = append(out, l)
			}
		}
		for _, part := range of["table"] {
			var t struct {
				Name   string `xml:"displayName,attr"`
				Filter []struct {
					Col int `xml:"colId,attr"`
				} `xml:"autoFilter>filterColumn"`
			}
			xml.Unmarshal(b.files[part], &t)
			for _, f := range t.Filter {
				out = append(out, fmt.Sprintf("on %s: table %s filtered by its column %d", s.Name, t.Name, f.Col+1))
			}
		}
		if sh := b.Sheet(s.Name); sh != nil {
			for _, l := range sh.Lines {
				if l.Hidden {
					out = append(out, "on "+s.Name+": "+l.String())
				}
			}
		}
	}
	for i, l := range out {
		out[i] = quoted.ReplaceAllString(l, "$1!") // quotes a name does not need, as Dump has it
	}
	sort.Strings(out)
	return out
}

// rules lists each sheet's conditional formats by their rank among its rules,
// which says which wins, the kind of each and what it says: "on Order: rule 2,
// expression over A2:E10 says $B2>2".
func (b *Book) rules() []string {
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
	parts, _ := b.rels(main)
	for _, s := range wb.Sheets {
		var ws struct {
			Rules []struct {
				Sqref string `xml:"sqref,attr"`
				Rule  []struct {
					Type     string   `xml:"type,attr"`
					Priority int      `xml:"priority,attr"`
					Stop     string   `xml:"stopIfTrue,attr"`
					F        []string `xml:"formula"`
				} `xml:"cfRule"`
			} `xml:"conditionalFormatting"`
		}
		xml.Unmarshal(b.files[parts[s.ID]], &ws)
		type rule struct {
			priority int
			says     string
		}
		var all []rule
		for _, el := range ws.Rules {
			areas := strings.Fields(el.Sqref)
			for _, r := range el.Rule {
				says := r.Type + " over " + strings.Join(areas, " ")
				if len(r.F) > 0 {
					says += " says " + strings.Join(r.F, "; ")
				}
				if r.Stop == "1" || r.Stop == "true" {
					says += ", and stops"
				}
				all = append(all, rule{r.Priority, says})
			}
		}
		sort.SliceStable(all, func(i, j int) bool { return all[i].priority < all[j].priority })
		for i, r := range all {
			out = append(out, fmt.Sprintf("on %s: rule %d, %s", s.Name, i+1, r.says))
		}
	}
	return out
}
