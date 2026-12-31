package xlsx

import (
	"encoding/xml"
	"io"
	"path"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
)

// PivotAge compares a worksheet source to the records from the last
// refresh. Reading the workbook itself never opens this second copy of
// its rows. A request to refresh on open is not evidence of a change.
func (st *State) PivotAge(cache string, sheet *grid.Sheet, cells grid.Range, date1904 bool) (stale bool, unknown string, err error) {
	data, _, err := st.side()
	if err != nil {
		return false, "", err
	}
	p, err := packageOf(data)
	if err != nil {
		return false, "", err
	}
	r, err := p.open(cache)
	if err != nil {
		return false, "cannot read the pivot cache", nil
	}
	defer r.Close()
	d := xml.NewDecoder(pivotReader{r})
	var id string
	var fields []pivotField
	for {
		tok, err := d.Token()
		if err != nil {
			return false, "cannot read the pivot cache fields", nil
		}
		if end, ok := tok.(xml.EndElement); ok && end.Name.Local == "cacheFields" {
			break
		}
		start, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		switch start.Name.Local {
		case "pivotCacheDefinition":
			if truthy(attr(start, "invalid")) {
				return true, "", nil
			}
			id = attr(start, "id")
		case "cacheField":
			work.Poll()
			var f pivotField
			if d.DecodeElement(&f, &start) != nil || f.Database != nil && !*f.Database {
				return false, "cannot compare a calculated or unreadable cache field", nil
			}
			if len(fields) >= cells.Cols() {
				return false, "cache fields do not match the source columns", nil
			}
			header := sheet.Get(cells.R1, cells.C1+len(fields))
			if header.Pending || header.Kind != grid.Text || header.Text != grid.UnescapedText(f.Name) {
				return false, "cannot match the cache fields to the source headings", nil
			}
			fields = append(fields, f)
		}
	}
	if len(fields) != cells.Cols() {
		return false, "cache fields do not match the source columns", nil
	}
	rels, _ := p.rels(relsOf(cache), path.Dir(cache))
	for _, rel := range rels {
		if strings.HasSuffix(rel.Type, "/pivotCacheRecords") && rel.TargetMode != "External" && (id == "" || id == rel.ID) {
			in, err := p.open(rel.Target)
			if err != nil {
				break
			}
			defer in.Close()
			stale, unknown = comparePivot(xml.NewDecoder(pivotReader{in}), fields, sheet, cells, date1904)
			return stale, unknown, nil
		}
	}
	return false, "no saved pivot records", nil
}

// One field's dictionary alone can include a million different values.
type pivotReader struct{ io.Reader }

func (r pivotReader) Read(b []byte) (int, error) {
	work.Poll()
	return r.Reader.Read(b)
}

type pivotField struct {
	Name     string `xml:"name,attr"`
	Database *bool  `xml:"databaseField,attr"`
	Items    struct {
		Values []pivotItem `xml:",any"`
	} `xml:"sharedItems"`
}

type pivotItem struct {
	XMLName xml.Name
	Value   *string `xml:"v,attr"`
}

// A record holds a value directly or the index of one of that column's
// shared items. A missing value (m) is not the number zero.
func (v pivotItem) cell(field pivotField, date1904 bool) (grid.Cell, bool) {
	if v.XMLName.Local == "x" && v.Value != nil {
		i, err := strconv.Atoi(*v.Value)
		if err != nil || i < 0 || i >= len(field.Items.Values) {
			return grid.Cell{}, false
		}
		v = field.Items.Values[i]
	}
	if v.XMLName.Local == "m" {
		return grid.Cell{}, true
	}
	if v.Value == nil {
		return grid.Cell{}, false
	}
	switch v.XMLName.Local {
	case "s":
		return keptCell("str", v.Value)
	case "d":
		n, ok := isoSerial(*v.Value, date1904)
		return grid.Cell{Kind: grid.Number, Num: n}, ok
	case "b":
		b, err := strconv.ParseBool(*v.Value)
		return grid.Cell{Kind: grid.Bool, Bool: b}, err == nil
	case "n", "e":
		return keptCell(v.XMLName.Local, v.Value)
	}
	return grid.Cell{}, false
}

// Read one record at a time, beginning below the source headings. Do
// not infer freshness from recordCount: editing one cell leaves it alone.
func comparePivot(d *xml.Decoder, fields []pivotField, sh *grid.Sheet, cells grid.Range, date1904 bool) (bool, string) {
	const unread = "cannot compare the saved pivot records"
	row := cells.R1
	blank := false
	for {
		tok, err := d.Token()
		if err != nil {
			return false, unread
		}
		switch x := tok.(type) {
		case xml.StartElement:
			if x.Name.Local != "r" {
				continue
			}
			work.Poll()
			row++
			if row > cells.R2 {
				return true, ""
			}
			var record struct {
				Values []pivotItem `xml:",any"`
			}
			if d.DecodeElement(&record, &x) != nil || len(record.Values) != len(fields) {
				return false, unread
			}
			blank = true
			for i, v := range record.Values {
				a, ok := v.cell(fields[i], date1904)
				b := sh.Get(row, cells.C1+i)
				if !ok || b.Pending {
					return false, unread
				}
				blank = blank && a.Kind == grid.Empty
				// A shared item can stand for several spellings of
				// the same label. Case alone does not split a group.
				if a.Kind != b.Kind || a.Num != b.Num || a.Bool != b.Bool ||
					a.Text != b.Text && (a.Kind != grid.Text || !strings.EqualFold(a.Text, b.Text)) {
					return true, ""
				}
			}
		case xml.EndElement:
			if x.Name.Local != "pivotCacheRecords" {
				continue
			}
			if row == cells.R2 || !blank || !cells.OpenDown() {
				return row != cells.R2, ""
			}
			// For whole columns, one blank record can stand for
			// the rest of the sheet. Check only occupied cells.
			cells.R1 = row + 1
			stale, unknown := false, ""
			sh.Each(cells, func(_, _ int, c *grid.Cell) {
				if c.Pending {
					unknown = unread
				} else if c.Kind != grid.Empty {
					stale = true
				}
			})
			if stale {
				return true, ""
			}
			return false, unknown
		}
	}
}
