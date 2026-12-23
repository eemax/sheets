package xlsx

import (
	"archive/zip"
	"bytes"
	"html"
	"regexp"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Rows put in for a table, or taken out, may move as rows of the sheet only
// where nobody could tell. An empty cell beside the table is something when a
// formula reads it: a cell for a rate still to be filled in, say.

var (
	readText = regexp.MustCompile(`<(?:\w+:)?(f|formula|formula1|formula2|definedName|calculatedColumnFormula|totalsRowFormula|Fmla(?:Link|Range|Group|Txbx|Pict|Macro))\b[^>]*>([^<]+)</`)
	readAttr = regexp.MustCompile(`\s(?:location|textlink|fmla(?:Link|Range|Group|Txbx|Pict)|linkedCell|listFillRange)="([^"]+)"`)
	readRule = regexp.MustCompile(`<(?:\w+:)?cfvo\b[^>]*\sval="([^"]+)"`)
	readFrom = regexp.MustCompile(`<(?:\w+:)?(?:worksheetSource|rangeSet|dataRef)\b[^>]*>`)
)

// eachReading calls fn with the text of everything in a workbook that names
// cells, until it returns true: its formulas, and outside cells names, rules,
// charts, links, controls, tables and what pivot tables are made of. home is the sheet a
// reference without one is on; any says that rows are relative to cells the
// text does not tell, so that it may read any row. It returns true too where a
// part cannot be read.
func eachReading(wb *grid.Workbook, data []byte, fn func(home, f string, any bool) bool) bool {
	for _, s := range wb.Sheets {
		found := false
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			found = found || c.Formula != "" && fn(s.Name, c.Formula, false)
		})
		if found {
			return true
		}
	}
	if data == nil {
		return false
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return true
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, zf := range zr.File {
		p.files[strings.ToLower(zf.Name)] = zf
	}
	_, _, parts, err := p.workbookParts()
	if err != nil {
		return true
	}
	homes := p.partHomes(parts)
	sheets := map[string]bool{}
	for name, part := range parts {
		homes[strings.ToLower(part)], sheets[strings.ToLower(part)] = name, true
	}
	for low, zf := range p.files {
		if !strings.HasSuffix(low, ".xml") && !strings.HasSuffix(low, ".vml") || strings.HasPrefix(low, "docprops/") ||
			strings.HasSuffix(low, "/sharedstrings.xml") || strings.HasSuffix(low, "/styles.xml") || strings.Contains(low, "/theme/") ||
			strings.HasPrefix(low, "xl/pivotcache/pivotcacherecords") {
			continue
		}
		b, err := p.read(zf.Name)
		if err != nil {
			return true
		}
		if sheets[low] { // its cells are above
			if i := bytes.LastIndex(b, []byte("sheetData>")); i >= 0 {
				b = b[i:]
			}
		}
		home := homes[low]
		text := func(b []byte) string { return strings.TrimPrefix(html.UnescapeString(string(b)), "=") }
		for _, g := range readText.FindAllSubmatch(b, -1) {
			if f := text(g[2]); fn(home, f, formula.HasRelativeRefs(f)) {
				return true
			}
		}
		for _, g := range readRule.FindAllSubmatch(b, -1) {
			if f := text(g[1]); fn(home, f, formula.HasRelativeRefs(f)) {
				return true
			}
		}
		for _, g := range readAttr.FindAllSubmatch(b, -1) {
			if fn(home, strings.TrimPrefix(text(g[1]), "#"), false) {
				return true
			}
		}
		for _, tag := range readFrom.FindAll(b, -1) {
			ref, _ := attrOf(tag, "ref")
			on, _ := attrOf(tag, "sheet")
			if ref != "" && on != "" && fn(home, grid.QuoteSheet(html.UnescapeString(on))+"!"+ref, false) {
				return true
			}
		}
	}
	return false
}

// readsBeside tells whether a formula names cells of a sheet beside a table's
// columns, from row at on: whether it would read otherwise were those moved.
func readsBeside(home, f string, any bool, sheet string, all grid.Range, at int) bool {
	if any {
		at = 1
	}
	return all.C1 > 1 && formula.InsertCellsDown(f, home, sheet, 1, all.C1-1, at, 1) != f ||
		all.C2 < grid.MaxCols && formula.InsertCellsDown(f, home, sheet, all.C2+1, grid.MaxCols, at, 1) != f
}

// ReadsBeside tells whether anything in the workbook, as it was opened, names
// cells beside a table's columns from row at on, empty ones too. all is the
// table's range.
func (e *Editor) ReadsBeside(sheet string, all grid.Range, at int) bool {
	return eachReading(e.wb, e.data, func(home, f string, any bool) bool { return readsBeside(home, f, any, sheet, all, at) })
}

// ReadsBeside: see Editor.
func (a *Auto) ReadsBeside(sheet string, all grid.Range, at int) bool {
	if a.e != nil {
		return a.e.ReadsBeside(sheet, all, at)
	}
	return eachReading(a.s.wb, a.s.data, func(home, f string, any bool) bool { return readsBeside(home, f, any, sheet, all, at) })
}

// sameDeleted tells whether everything that names cells says the same after
// rows from..to of a sheet are deleted as after those of a table's columns are.
func (s *StreamEditor) sameDeleted(sheet string, all grid.Range, from, to int) bool {
	return len(s.ops) == 0 && len(s.edits) == 0 && !eachReading(s.wb, s.data, func(home, f string, any bool) bool {
		return any && readsBeside(home, f, true, sheet, all, from) ||
			formula.DeleteLines(f, home, sheet, false, from, to) != formula.DeleteCellsUp(f, home, sheet, all.C1, all.C2, from, to)
	})
}
