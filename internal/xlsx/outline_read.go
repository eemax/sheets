package xlsx

import (
	"bytes"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Lined is a sheet read for its lines alone: which are hidden, and how they are
// grouped. Filtered says that a filter may be what hides rows; which one, only the
// whole sheet tells (see ReadSheets).
type Lined struct {
	*grid.Sheet
	Filtered bool
}

// ReadLines reads whether the sheets of a workbook are hidden, and how their rows and
// columns are grouped and hidden, and nothing else of them: by sheet, lower-cased,
// those asked for.
func ReadLines(data []byte, want func(sheet string) bool) (map[string]Lined, error) {
	p, parts, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	wbPath, _, _, err := p.workbookParts()
	if err != nil {
		return nil, err
	}
	var wbx xWorkbook
	if err := p.decode(wbPath, &wbx); err != nil {
		return nil, err
	}
	away := map[string]bool{}
	for _, s := range wbx.Sheets {
		away[s.Name] = s.State == "hidden" || s.State == "veryHidden"
	}
	out := map[string]Lined{}
	for name, part := range parts {
		if !want(strings.ToLower(name)) {
			continue
		}
		b, err := p.read(part)
		if err != nil {
			return nil, err
		}
		s := &grid.Sheet{Name: name, Hidden: away[name]}
		out[strings.ToLower(name)] = Lined{Sheet: s, Filtered: bytes.Contains(b, []byte("filterColumn")) || bytes.Contains(b, []byte("filterMode")) ||
			slices.ContainsFunc(p.sheetParts(part).tables, func(t tablePart) bool { return t.choice })}
		if !bytes.Contains(b, []byte(`outlineLevel="`)) && !bytes.Contains(b, []byte(`hidden="`)) {
			continue
		}
		on := func(tag []byte, name string) bool { v := tagText(tag, name); return v == "1" || v == "true" }
		at := bytes.Index(b, []byte("<sheetData"))
		if at < 0 {
			continue
		}
		if i := bytes.Index(b[:at], []byte("<outlinePr")); i >= 0 {
			tag := b[i : i+bytes.IndexByte(b[i:], '>')+1]
			off := func(name string) bool { v := tagText(tag, name); return v == "0" || v == "false" }
			s.Outline.Above, s.Outline.Left = off(" summaryBelow"), off(" summaryRight")
		}
		for _, m := range colEl.FindAll(b[:at], -1) {
			lo, hi := tagNumber(m, " min"), min(tagNumber(m, " max"), grid.MaxCols)
			if lo < 1 || hi < lo {
				continue
			}
			s.Outline.Cols = grid.AddLevel(s.Outline.Cols, lo, hi, tagNumber(m, " outlineLevel"))
			if on(m, " hidden") {
				s.HiddenCols = grid.AddRun(s.HiddenCols, lo, hi)
			}
			for c := lo; c <= hi && on(m, " collapsed"); c++ {
				s.Outline.FoldedCols = append(s.Outline.FoldedCols, c)
			}
		}
		row := 0
		for rest := b[at:]; ; {
			i := bytes.Index(rest, []byte("<row"))
			if i < 0 {
				break
			}
			rest = rest[i:]
			end := bytes.IndexByte(rest, '>')
			if end < 0 {
				break
			}
			tag := rest[:end+1]
			rest = rest[end+1:]
			if tag[4] != ' ' && tag[4] != '>' && tag[4] != '/' {
				continue // <rowBreaks
			}
			if n := tagNumber(tag, " r"); n > 0 {
				row = n
			} else {
				row++
			}
			s.Outline.Rows = grid.AddLevel(s.Outline.Rows, row, row, tagNumber(tag, " outlineLevel"))
			if on(tag, " hidden") {
				s.HiddenRows = grid.AddRun(s.HiddenRows, row, row)
			}
			if on(tag, " collapsed") {
				s.Outline.FoldedRows = append(s.Outline.FoldedRows, row)
			}
		}
	}
	return out, nil
}
