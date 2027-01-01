package xlsx

import (
	"bytes"
	"fmt"
	"maps"
	"slices"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/style"
	"github.com/xuri/excelize/v2"
)

// ReadFile reads a file sheets works on: from disk, or from the batch
// holding it (see files.go).
func ReadFile(path string) ([]byte, error) {
	if st, ok := HeldState(path); ok && st != nil {
		return st.Data()
	}
	return readFile(path)
}

// Peek is ReadFile for who only looks into the file: it may be one a run has
// not put together yet (see loose.go), which is no file to keep.
func Peek(path string) ([]byte, error) { return readFile(path) }

// WriteFile replaces a file atomically, keeping its undo history (or
// hands it to the batch holding it).
func WriteFile(path string, data []byte) error { return writeAtomic(path, data) }

// FromWorkbook writes the values of a workbook (sheets, cells and number
// formats; no formulas, styles or anything else) as an xlsx package. It
// streams the rows, so large tables convert quickly.
func FromWorkbook(wb *grid.Workbook) ([]byte, error) {
	return FromWorkbookAs(wb, "")
}

// FromWorkbookAs is FromWorkbook for a destination whose extension tells
// which kind of workbook to make.
func FromWorkbookAs(wb *grid.Workbook, name string) ([]byte, error) {
	for _, s := range wb.Sheets {
		if err := CheckNewSheetName(s.Name); err != nil {
			return nil, err
		}
	}
	return valuePackage(wb, name)
}

// ValuePackage gives the editors a CSV file as a workbook in memory.
// Its sheet has the CSV file's name, even one like History that Excel
// reserves. Only a sheet going into a real workbook needs a new name.
func ValuePackage(wb *grid.Workbook) ([]byte, error) {
	return valuePackage(wb, "")
}

func valuePackage(wb *grid.Workbook, name string) ([]byte, error) {
	f := newExcelize(name)
	defer f.Close()
	if len(wb.Sheets) == 0 {
		return nil, fmt.Errorf("the workbook has no sheets")
	}
	styles := map[uint16]int{}
	styleOf := func(c *grid.Cell) (int, error) {
		if c.Kind != grid.Number || c.Fmt == 0 {
			return 0, nil
		}
		if id, ok := styles[c.Fmt]; ok {
			return id, nil
		}
		fm := wb.FormatOf(c)
		code := fm.Code
		if code == "" {
			code = style.NumFmt(fm, false)
		}
		if code == "" {
			styles[c.Fmt] = 0
			return 0, nil
		}
		id, err := newCellStyle(f, &excelize.Style{CustomNumFmt: &code})
		if err != nil {
			return 0, err
		}
		styles[c.Fmt] = id
		return id, nil
	}
	patches := map[string]map[string]string{} // by part, replacement XML after the opening cell attributes
	for i, s := range wb.Sheets {
		used := s.Used()
		if used.R2 > grid.MaxRows || used.C2 > grid.MaxCols {
			return nil, fmt.Errorf("%s has %d rows and %d columns, and an Excel sheet holds %d and %d at most: split it over sheets first",
				grid.QuoteSheet(s.Name), used.R2, used.C2, grid.MaxRows, grid.MaxCols)
		}
		var replace map[string]string
		if i == 0 {
			if err := f.SetSheetName(f.GetSheetName(0), s.Name); err != nil {
				return nil, fmt.Errorf("sheet name %q: %w", s.Name, err)
			}
		} else if _, err := f.NewSheet(s.Name); err != nil {
			return nil, fmt.Errorf("sheet name %q: %w", s.Name, err)
		}
		sw, err := f.NewStreamWriter(s.Name)
		if err != nil {
			return nil, err
		}
		// One row, filled again and again: the writer keeps nothing of it.
		var row []any
		var cells []excelize.Cell
		for r := 1; r <= used.R2 && !used.Empty(); r++ {
			n := s.RowLen(r)
			if n == 0 {
				continue
			}
			if len(cells) < n {
				row, cells = make([]any, n), make([]excelize.Cell, n)
			}
			for c := 1; c <= n; c++ {
				cell := s.At(r, c)
				if row[c-1] = nil; cell == nil || cell.IsEmpty() {
					continue
				}
				id, err := styleOf(cell)
				if err != nil {
					return nil, err
				}
				var v any
				switch cell.Kind {
				case grid.Number:
					v = cell.Num
				case grid.Bool:
					v = cell.Bool
				case grid.Error:
					if replace == nil {
						replace = map[string]string{}
					}
					v, replace[grid.CellName(r, c)] = cell.Text, ` t="e"><v>`+string(xmlEscape(cell.Text))+`</v></c>`
				default:
					// SetRow cuts long strings and replaces characters XML
					// cannot hold. Check before it sees them, whether the
					// workbook is for convert, sheet copy or a CSV edit.
					if err := checkText(cell.Text); err != nil {
						return nil, fmt.Errorf("%s!%s is longer than Excel allows: %w", grid.QuoteSheet(s.Name), grid.CellName(r, c), err)
					}
					if !utf8.ValidString(cell.Text) {
						return nil, fmt.Errorf("%s!%s has invalid UTF-8: convert the input to UTF-8", grid.QuoteSheet(s.Name), grid.CellName(r, c))
					}
					v = cell.Text
					// SetRow would escape a literal _xHHHH_ again or
					// truncate the expanded text. Substitute after streaming.
					if escaped := grid.EscapedText(cell.Text); escaped != cell.Text {
						if replace == nil {
							replace = map[string]string{}
						}
						replace[grid.CellName(r, c)] = ` t="inlineStr"><is><t xml:space="preserve">` + string(xmlEscape(escaped)) + `</t></is></c>`
						v = "text"
					}
				}
				cells[c-1] = excelize.Cell{StyleID: id, Value: v}
				row[c-1] = &cells[c-1]
			}
			if err := sw.SetRow(grid.CellName(r, 1), row[:n]); err != nil {
				return nil, err
			}
		}
		if err := sw.Flush(); err != nil {
			return nil, err
		}
		if replace != nil {
			patches[fmt.Sprintf("xl/worksheets/sheet%d.xml", i+1)] = replace
		}
	}
	if wb.Date1904 {
		on := true
		if err := f.SetWorkbookProps(&excelize.WorkbookPropsOptions{Date1904: &on}); err != nil {
			return nil, err
		}
	}
	if len(patches) > 0 {
		return withSpecialValues(f, patches)
	}
	buf, err := f.WriteToBuffer()
	if err != nil {
		return nil, err
	}
	return buf.Bytes(), nil
}

// withSpecialValues writes a workbook with errors and escaped text restored.
func withSpecialValues(f *excelize.File, patches map[string]map[string]string) ([]byte, error) {
	list, err := writeWorkbook(f)
	if err != nil {
		return nil, err
	}
	for i, zp := range list {
		if replace := patches[zp.name]; replace != nil {
			list[i].data = rewriteCells(zp.data, func(ref string) bool { return replace[ref] != "" }, func(m []byte, ref string) []byte {
				head := typeAttr.ReplaceAll(m[:bytes.IndexByte(m, '>')], nil)
				return append(head[:len(head):len(head)], replace[ref]...)
			})
		}
	}
	return zipped(list, pkgOf(list), false)
}

// OpenEditorData opens a workbook held in memory for editing; path is
// where Save writes it.
func OpenEditorData(path string, data []byte) (*Editor, error) {
	return openEditorOn(path, data, nil)
}

// openEditorOn is OpenEditorData for a file read already: read gives its
// workbook, which is the editor's from then on, and its layouts, nil where it
// must be read (again).
func openEditorOn(path string, data []byte, read func() (*grid.Workbook, map[string]*layout)) (*Editor, error) {
	if bytes.HasPrefix(data, oleMagic) {
		return nil, errCompound
	}
	e := &Editor{path: path, styles: map[string]int{}, unshare: map[string]bool{}, extent: map[string]grid.Range{}, patches: newPatches(), hasDrawings: map[string]bool{}}
	was := data
	var err error
	// The file of a held workbook has mostly been put right already: excelize
	// opens it while that is looked at.
	var early chan error
	if read != nil && held(path) != nil && len(data) < looseMost {
		e.wb, e.layouts = read()
		if early = make(chan error, 1); e.layouts != nil {
			fault.Go("opening the full editor", func() {
				var err error
				e.f, err = asFile(e.openExcelize(was))
				early <- err
			}, func(f *fault.Fault) { early <- f })
		} else {
			early = nil
		}
		read = nil
	}
	styled := withStyles(data)
	usual := usualSheets(styled)
	data, err = normalizeNotes(usual)
	if early != nil {
		errEarly := <-early
		if err == nil && sameBytes(was, data) {
			if errEarly != nil {
				return nil, fmt.Errorf("%s: %w", path, errEarly)
			}
		} else {
			if errEarly == nil {
				e.f.Close()
			}
			e.f, e.wb, e.layouts, e.patches = nil, nil, nil, newPatches()
		}
	}
	if err != nil {
		return nil, err
	}
	if !sameBytes(styled, usual) {
		// Removing prefixes can turn mismatched tags into a matching
		// pair. Judge the original before trusting the new spelling.
		if _, err := readForEdit(was); err != nil {
			return nil, fmt.Errorf("%s: %w", path, err)
		}
	}
	e.data = data
	if !sameBytes(was, data) {
		e.wb, e.layouts = nil, nil
	} else if read != nil {
		e.wb, e.layouts = read()
	}
	if e.layouts == nil {
		if e.wb, e.layouts, _, err = parse(data); err != nil {
			return nil, fmt.Errorf("%s: %w", path, err)
		}
	}
	if textsMissing(e.layouts) {
		far, err := farTexts(data)
		if err != nil {
			return nil, fmt.Errorf("%s: %w", path, err)
		}
		if far != nil {
			if e.f != nil {
				e.f.Close()
			}
			return openEditorOn(path, far, nil)
		}
	}
	if e.f == nil {
		if e.f, err = asFile(e.openExcelize(data)); err != nil {
			return nil, fmt.Errorf("%s: %w", path, err)
		}
	}
	e.follows(data)
	return e, nil
}

// follows notes what of the file as opened the edits have to look after.
func (e *Editor) follows(data []byte) {
	e.hiddenBefore = hiddenSheets(e.wb)
	e.patches.noteAdvanced(e.wb)
	e.startFollowing(data)
	for _, name := range slices.Sorted(maps.Keys(e.layouts)) {
		l := e.layouts[name]
		e.hasDrawings[name] = l.drawing
		for _, t := range l.tables {
			e.patches.tables = append(e.patches.tables, tableSource{sheet: name, tablePart: t})
		}
	}
}
