package book

import (
	"errors"
	"fmt"
	"io/fs"
	"path/filepath"
	"strings"

	"github.com/eemax/sheets/internal/delim"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
)

// A CSV file is a workbook of one sheet named after the file. Its values are
// edited as they are (xlsx.Values) and written back as the file's own dialect
// when saved; rows no edit changed stay as they were.

func openCSV(path string, data []byte, manner any) (*grid.Workbook, error) {
	f, err := delim.ParseAs(data, path, dialectOf(manner))
	if err != nil {
		return nil, err
	}
	wb := f.Workbook(delim.SheetName(path))
	wb.Path = path
	wb.Size = int64(len(data))
	wb.Told, wb.OpenQuote = f.Told(), f.Open
	return wb, nil
}

// dialectOf is what a version held in memory is known to be written in.
func dialectOf(manner any) *delim.Dialect {
	d, _ := manner.(*delim.Dialect)
	return d
}

// mannerOf is that of the version held under a path, if one is.
func mannerOf(path string) any {
	st, _ := xlsx.HeldState(path)
	return st.Manner()
}

// DialectOf is what the version of a CSV file held under a path is known to be
// written in, else nil.
func DialectOf(path string) *delim.Dialect { return dialectOf(mannerOf(path)) }

// errCSV refuses what a CSV file cannot hold.
func errCSV(path, what string) error {
	return fmt.Errorf("%s is a CSV file, which holds values only, not %s; convert it first: sheets convert %s %s.xlsx",
		path, what, path, strings.TrimSuffix(path, filepath.Ext(path)))
}

type csvEditor struct {
	*xlsx.Values
	path     string
	sheet    string
	orig     *delim.File // nil for a new file
	dialect  delim.Dialect
	created  bool
	warnings []string
}

func editCSV(path string, create bool) (Editor, error) {
	c := &csvEditor{path: path, sheet: delim.SheetName(path), dialect: delim.DefaultDialect(path)}
	data, err := xlsx.ReadFile(path)
	var wb *grid.Workbook
	switch {
	case err == nil:
		if c.orig, err = delim.ParseAs(data, path, dialectOf(mannerOf(path))); err != nil {
			return nil, err
		}
		if rows, cols := c.orig.Len(), c.orig.Cols(); rows > grid.MaxRows || cols > grid.MaxCols {
			return nil, fmt.Errorf("%s has %d rows and %d columns, and a sheet holds %d and %d at most: split it before editing it",
				path, rows, cols, grid.MaxRows, grid.MaxCols)
		}
		if c.orig.Open > 0 {
			return nil, fmt.Errorf("%s: %w", path, input.OpenQuote(c.orig.Open))
		}
		c.dialect = c.orig.Dialect
		wb = c.orig.Editing(c.sheet)
	case errors.Is(err, fs.ErrNotExist) && create:
		c.created = true
		wb = &grid.Workbook{Format: "csv", Formats: []grid.Format{{}}, Sheets: []*grid.Sheet{grid.NewSheet(c.sheet)}}
	default:
		return nil, err
	}
	if c.Values, err = xlsx.OpenValues(path, wb, c.created); err != nil {
		return nil, err
	}
	if c.orig != nil {
		// A sort that finds the rows already in order never calls Save.
		c.Values.Workbook().Told = c.orig.Told()
	}
	return c, nil
}

// HoldsValues is true: a CSV file holds no formulas.
func (c *csvEditor) HoldsValues() bool { return true }

// EnsureSheet accepts the file's one sheet.
func (c *csvEditor) EnsureSheet(name string) (string, bool, error) {
	if strings.EqualFold(name, c.sheet) {
		return c.sheet, false, nil
	}
	return "", false, fmt.Errorf("%s is a CSV file, which holds one sheet, %s: write to %s!A1, or just A1", c.path, grid.QuoteSheet(c.sheet), grid.QuoteSheet(c.sheet))
}

func (c *csvEditor) AddSheet(name, before, after string) error {
	return errCSV(c.path, "more sheets")
}
func (c *csvEditor) RenameSheet(from, to string) error { return errCSV(c.path, "sheet names") }
func (c *csvEditor) DeleteSheet(name string) error     { return errCSV(c.path, "more sheets") }
func (c *csvEditor) CopySheet(from, to string) ([]string, error) {
	return nil, errCSV(c.path, "more sheets")
}
func (c *csvEditor) BringSheet(other xlsx.Other, sheet, to string) ([]string, error) {
	return nil, errCSV(c.path, "more sheets")
}
func (c *csvEditor) MoveSheet(name, before, after string, first, last bool) error {
	return errCSV(c.path, "more sheets")
}
func (c *csvEditor) AddTableColumn(table, name, before, formula string) (TableColumn, error) {
	return TableColumn{}, errCSV(c.path, "Excel tables")
}
func (c *csvEditor) DeleteTableColumn(table, name string) (TableColumn, error) {
	return TableColumn{}, errCSV(c.path, "Excel tables")
}
func (c *csvEditor) AddTable(sheet string, r grid.Range, o TableOptions) (TableChange, error) {
	return TableChange{}, errCSV(c.path, "Excel tables")
}
func (c *csvEditor) Filter(sheet string, o FilterOptions) (FilterResult, error) {
	return FilterResult{}, errCSV(c.path, "filters (sheets query reads the rows that match)")
}
func (c *csvEditor) ResizeTable(table string, r grid.Range) (TableChange, error) {
	return TableChange{}, errCSV(c.path, "Excel tables")
}
func (c *csvEditor) RenameTable(table, to string) (TableChange, error) {
	return TableChange{}, errCSV(c.path, "Excel tables")
}
func (c *csvEditor) SetTotals(table string, on bool, fns []ColumnTotal) (TableChange, error) {
	return TableChange{}, errCSV(c.path, "Excel tables")
}
func (c *csvEditor) SetTableStyle(table, style string) (TableChange, error) {
	return TableChange{}, errCSV(c.path, "Excel tables")
}
func (c *csvEditor) RemoveTable(table string) (TableChange, error) {
	return TableChange{}, errCSV(c.path, "Excel tables")
}
func (c *csvEditor) Group(sheet string, cols bool, from, to int, before *bool) (GroupResult, error) {
	return GroupResult{}, errCSV(c.path, "groups of rows or columns")
}
func (c *csvEditor) Ungroup(sheet string, cols bool, from, to int) (GroupResult, error) {
	return GroupResult{}, errCSV(c.path, "groups of rows or columns")
}
func (c *csvEditor) Fold(sheet string, cols bool, from, to int, fold bool) (GroupResult, error) {
	return GroupResult{}, errCSV(c.path, "groups of rows or columns")
}

// ClearRange clears values; formats, notes and links a CSV file has none of.
func (c *csvEditor) ClearRange(sheet string, r grid.Range, w ClearWhat) (RangeResult, error) {
	if !w.Contents {
		return RangeResult{}, errCSV(c.path, "formatting, notes or links")
	}
	res, err := c.Values.ClearRange(sheet, r, w)
	if err == nil && res.Cells == 0 && r.OpenDown() && r.OpenRight() && c.orig != nil && c.orig.Cols() == 0 && c.orig.Len() > 0 {
		// Even a file of nothing but empty fields has records to
		// remove. Do not report a no-op and skip the save.
		res.To = grid.QuoteSheet(sheet)
		res.Cells = c.orig.FieldCount()
		res.Notes = append(res.Notes, "removed the CSV records, whose fields were all empty")
	}
	return res, err
}

// CopyRange copies values.
func (c *csvEditor) CopyRange(from string, src grid.Range, to string, at grid.Range, o CopyOptions) (RangeResult, error) {
	if o.Formats {
		return RangeResult{}, errCSV(c.path, "formatting")
	}
	return c.Values.CopyRange(from, src, to, at, o)
}

func (c *csvEditor) SetVisible(name string, visible bool) error {
	return errCSV(c.path, "hidden sheets")
}
func (c *csvEditor) AddChart(spec ChartSpec) error { return errCSV(c.path, "charts") }
func (c *csvEditor) Spans(_ string, row, col, _, _ int) grid.Range {
	return grid.Range{R1: row, C1: col, R2: row, C2: col}
}
func (c *csvEditor) Style(sheet string, r grid.Range, l *Look) (StyleResult, error) {
	return StyleResult{}, errCSV(c.path, "styling")
}
func (c *csvEditor) Cond(sheet string, r grid.Range, rule []string) (string, error) {
	return "", errCSV(c.path, "conditional formats")
}
func (c *csvEditor) Validate(sheet string, r grid.Range, rule ValidationRule) (string, error) {
	return "", errCSV(c.path, "data validation")
}
func (c *csvEditor) View(sheet string, o ViewOptions) error { return errCSV(c.path, "view settings") }
func (c *csvEditor) SetNote(sheet string, row, col int, text, author string) error {
	return errCSV(c.path, "notes")
}
func (c *csvEditor) SetLink(sheet string, row, col int, l *grid.Link, text string) error {
	return errCSV(c.path, "hyperlinks")
}

func (c *csvEditor) SetName(name, sheet, ref, comment string) (NameChange, error) {
	return NameChange{}, errCSV(c.path, "names")
}
func (c *csvEditor) RenameName(name, sheet, to string) (NameChange, error) {
	return NameChange{}, errCSV(c.path, "names")
}
func (c *csvEditor) DeleteName(name, sheet string) (NameChange, error) {
	return NameChange{}, errCSV(c.path, "names")
}
func (c *csvEditor) NameUses(name, sheet string) ([]NameUse, error) {
	return nil, errCSV(c.path, "names")
}

// Save writes the sheet's values in the file's dialect. A formula is
// saved as its result: a CSV file holds no formulas.
func (c *csvEditor) Save(dryRun bool) error {
	wb, err := c.Values.Result()
	if err != nil {
		return err
	}
	s := wb.Sheet(c.sheet)
	if s == nil {
		return fmt.Errorf("internal error: the sheet of %s went missing", c.path)
	}
	used := s.Used()
	rows, cols := 0, 0
	if !used.Empty() {
		rows, cols = used.R2, used.C2
	}
	var formulas, unknown []string
	s.Each(used, func(r, col int, cell *grid.Cell) {
		if cell.Formula != "" {
			formulas = append(formulas, grid.CellName(r, col))
			if v := wb.Value(s, r, col); v.Pending {
				unknown = append(unknown, grid.CellName(r, col)+" (="+cell.Formula+")")
			}
		}
	})
	value := func(r, col int) (grid.Cell, grid.Format, error) {
		cell := s.At(r, col)
		if cell == nil || cell.IsEmpty() || cell.Pending {
			return grid.Cell{}, grid.Format{}, nil
		}
		return *cell, wb.FormatOf(cell), nil
	}
	out, told, err := delim.Encode(rows, cols, value, c.dialect, c.origin(), wb.Date1904)
	if err != nil {
		return fmt.Errorf("%s: %w", c.path, err)
	}
	if len(unknown) > 0 {
		list := unknown
		if len(list) > 5 {
			list = append(list[:5:5], fmt.Sprintf("and %d more", len(unknown)-5))
		}
		return fmt.Errorf("%s is a CSV file, which holds values, and the sheets calculator cannot compute %s; nothing was saved (write the values, or convert to .xlsx)", c.path, strings.Join(list, ", "))
	}
	if c.orig != nil {
		// track sees the values editor's workbook, not the CSV file it came from.
		c.Values.Workbook().Told = c.orig.Told()
	}
	c.warnings = told
	if len(formulas) > 0 {
		list := formulas
		if len(list) > 5 {
			list = append(list[:5:5], fmt.Sprintf("and %d more", len(formulas)-5))
		}
		c.warnings = append(c.warnings, fmt.Sprintf("%s is a CSV file, which holds values: %s saved as %s, not as %s (convert the file to .xlsx to keep formulas)",
			c.path, strings.Join(list, ", "), map[bool]string{true: "its result", false: "their results"}[len(formulas) == 1], map[bool]string{true: "a formula", false: "formulas"}[len(formulas) == 1]))
	}
	if dryRun {
		return nil
	}
	if err := xlsx.WriteFile(c.path, out); err != nil {
		return err
	}
	xlsx.SetManner(c.path, &c.dialect)
	return nil
}

// origin is the file as it was, and where the edits put its rows and columns.
func (c *csvEditor) origin() *delim.Origin {
	if c.orig == nil {
		return nil
	}
	if c.Values.Cleared() {
		return &delim.Origin{File: c.orig, Cleared: true}
	}
	t := c.orig.Trail()
	for _, ef := range c.Values.Effects() {
		for _, w := range ef.Went {
			whole := w.R1 == 0 && w.C1 == 0
			switch {
			case w.Sorted && w.First == 1 && w.Last == grid.MaxCols:
				t.Sorted(w.Src.R1, w.Rows)
			case !w.Sorted && !w.Put && w.N != 0 && whole:
				t.Lines(w.Cols, w.At, w.N)
			}
		}
	}
	return &delim.Origin{File: c.orig, Rows: t.Rows, Cols: t.Cols}
}

func (c *csvEditor) Warnings() []string {
	return append(append([]string{}, c.Values.Warnings()...), c.warnings...)
}
