package xlsx

import (
	"bytes"
	"encoding/xml"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// nothingBeside tells whether a sheet holds nothing outside the columns of a
// table: no cell, not an empty one with a look, no drawing, rule, or row with
// a height or look of its own. What it does not know is something. Where
// nothing names what is there either (sameDeleted), rows of the sheet move as
// the table's own cells would, without the full editor.
func (s *StreamEditor) nothingBeside(sheet string, all grid.Range) bool {
	name, err := s.sheetName(sheet)
	if err != nil {
		return false
	}
	inside := func(ref string) bool {
		rs := sqrefRanges(ref)
		return len(rs) > 0 && !slices.ContainsFunc(rs, func(r grid.Range) bool { return r.C1 < all.C1 || r.C2 > all.C2 })
	}
	for pos := range s.edits[strings.ToLower(name)] {
		if pos[1] < all.C1 || pos[1] > all.C2 {
			return false
		}
	}
	for _, t := range s.tablesNow(name) {
		if t.ref.C1 < all.C1 || t.ref.C2 > all.C2 {
			return false
		}
	}
	// Print areas and the like.
	if b, err := s.p.read(s.wbPath); err != nil || bytes.Contains(b, []byte("_xlnm.")) {
		return false
	}
	part, err := s.p.read(s.parts[name])
	if err != nil {
		return false
	}
	_, rest, ok := bytes.Cut(part, []byte("<sheetData"))
	cells, after, ok2 := bytes.Cut(rest, []byte("</sheetData>"))
	if !ok || !ok2 || bytes.Contains(cells, []byte("customHeight=")) || bytes.Contains(cells, []byte("customFormat=")) {
		return false
	}
	for {
		i := bytes.Index(cells, []byte("<c "))
		if i < 0 {
			break
		}
		cells = cells[i+2:]
		end := bytes.IndexByte(cells, '>')
		if end < 0 {
			return false
		}
		_, at, ok := bytes.Cut(cells[:end], []byte(" r=\""))
		if !ok {
			return false
		}
		col := 0
		for _, ch := range at {
			if ch < 'A' || ch > 'Z' {
				break
			}
			col = col*26 + int(ch-'A') + 1
		}
		if col < all.C1 || col > all.C2 {
			return false
		}
		cells = cells[end:]
	}
	// What follows the cells: parts of a sheet that stand nowhere, or that
	// say where.
	dec := xml.NewDecoder(bytes.NewReader(append([]byte("<worksheet>"), after...)))
	dec.Strict = false
	for depth := 0; ; {
		tok, err := dec.Token()
		if err != nil {
			return false
		}
		switch t := tok.(type) {
		case xml.StartElement:
			if depth++; depth == 1 || depth > 3 {
				continue
			}
			switch t.Name.Local {
			case "sheetCalcPr", "sheetProtection", "phoneticPr", "printOptions", "pageMargins", "pageSetup", "headerFooter",
				"oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter", "tableParts", "tablePart",
				"mergeCells", "hyperlinks", "dataValidations", "cfRule":
			case "conditionalFormatting", "dataValidation", "mergeCell", "hyperlink":
				ref := ""
				for _, a := range t.Attr {
					if a.Name.Local == "sqref" || a.Name.Local == "ref" {
						ref = a.Value
					}
				}
				if !inside(ref) {
					return false
				}
			default:
				return false
			}
		case xml.EndElement:
			if depth--; depth == 0 {
				return true
			}
		}
	}
}
