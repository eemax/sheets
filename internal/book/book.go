// Package book picks the implementation for a file's format. Commands use
// it instead of a format package directly, so adding a format (csv, ods)
// means adding a case here.
package book

import (
	"fmt"
	"path/filepath"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
)

// Editor changes a workbook: cells, rows and columns, and sheets.
// ValuesOnly is an editor of a file that holds values only (CSV): a
// formula written to it is a way to compute the values it stores.
type ValuesOnly interface {
	HoldsValues() bool
	// EvalAt computes a formula as if it were typed into a cell, over the
	// file as it stands: its value, and those it spills beside it.
	EvalAt(sheet string, row, col int, text string) (v [][]grid.Cell, why string, ok bool)
}

type Editor interface {
	Workbook() *grid.Workbook
	Created() bool
	EnsureSheet(name string) (string, bool, error)
	Set(sheet string, row, col int, v input.Value) error
	// SetLike is Set for a formula filled down from row from, entered as
	// that one is (as an array formula, say).
	SetLike(sheet string, row, col, from int, v input.Value) error
	Clear(sheet string) error
	Evaluate(sheet string, row, col int) (v grid.Cell, note string, ok bool)

	InsertRows(sheet string, at, n int) error
	DeleteRows(sheet string, from, to int) error
	InsertCols(sheet string, at, n int) error
	DeleteCols(sheet string, from, to int) error
	// InsertTableRows and DeleteTableRows put rows in, or take them out, in
	// the columns of a table alone (all is its range): what stands beside
	// it stays. A *xlsx.Refused changed nothing.
	ReadsBeside(sheet string, all grid.Range, at int) bool
	InsertTableRows(sheet string, all grid.Range, at, n int) error
	DeleteTableRows(sheet string, all grid.Range, from, to int) error
	// AddTableColumn adds a column to an Excel table, before another (""
	// at its end), its formula filled down; DeleteTableColumn removes one.
	AddTableColumn(table, name, before, formula string) (TableColumn, error)
	DeleteTableColumn(table, name string) (TableColumn, error)

	// AddTable makes an Excel table of a range; the rest change one, by its
	// name, and RemoveTable turns it back into a range. They work on a
	// workbook as saved, before anything else is changed.
	AddTable(sheet string, r grid.Range, o TableOptions) (TableChange, error)
	ResizeTable(table string, r grid.Range) (TableChange, error)
	RenameTable(table, to string) (TableChange, error)
	SetTotals(table string, on bool, fns []ColumnTotal) (TableChange, error)
	SetTableStyle(table, style string) (TableChange, error)
	RemoveTable(table string) (TableChange, error)

	// Group puts rows (or columns) in a group, one level deeper than each
	// is; before, when given, says whether groups are summed up above
	// (left of) them or below (right). Ungroup takes them one group up,
	// and Fold hides the groups they are in, or shows them.
	Group(sheet string, cols bool, from, to int, before *bool) (GroupResult, error)
	Ungroup(sheet string, cols bool, from, to int) (GroupResult, error)
	Fold(sheet string, cols bool, from, to int, fold bool) (GroupResult, error)

	AddSheet(name, before, after string) error
	RenameSheet(from, to string) error
	DeleteSheet(name string) error
	CopySheet(from, to string) (notes []string, err error)
	// BringSheet copies a sheet of another workbook, under its own name for to "".
	BringSheet(other xlsx.Other, sheet, to string) (notes []string, err error)
	MoveSheet(name, before, after string, first, last bool) error
	SetVisible(name string, visible bool) error
	// References lists formulas and names elsewhere that refer to a sheet.
	References(sheet string) []string
	// SheetList is the current sheet order, hidden sheets marked.
	SheetList() []string

	AddChart(spec ChartSpec) error
	// Spans gives the cells a drawing lies on, its corner in a cell and so many pixels large.
	Spans(sheet string, row, col, width, height int) grid.Range
	// ExtendTable grows the charts and Excel table of the table whose data
	// is body by n rows written right below it.
	ExtendTable(sheet string, body grid.Range, n int)

	// Style lays a look over a range and records it, so fmt keeps it.
	Style(sheet string, r grid.Range, l *Look) (StyleResult, error)
	// Records lists the recorded styling; Unrecord removes entries.
	Records() []Record
	Unrecord(seqs []int) error
	Cond(sheet string, r grid.Range, rule []string) (string, error)
	CondFormats(sheet string) ([]CondFormat, error)
	// ClearCond takes cells out of the conditional formats on them.
	ClearCond(sheet string, r *grid.Range) (CondCleared, error)
	Validate(sheet string, r grid.Range, rule ValidationRule) (string, error)
	Validations(sheet string) ([]Validation, error)
	ClearValidation(sheet string, r *grid.Range) (int, error)
	View(sheet string, o ViewOptions) error
	ViewOf(sheet string) (ViewState, error)
	// Looks describes cell styles in blocks, as style properties.
	Looks(sheet string, r grid.Range) ([]LookRun, error)

	// Range operations, on a workbook as opened.
	ClearRange(sheet string, r grid.Range, w ClearWhat) (RangeResult, error)
	CopyRange(from string, src grid.Range, to string, at grid.Range, o CopyOptions) (RangeResult, error)
	// Fill continues the cells of start, down or right, as Excel's fill handle.
	Fill(sheet string, start grid.Range, o FillOptions) (FillResult, error)
	MoveRange(from string, src grid.Range, to string, at grid.Range) (RangeResult, error)
	// Filter sets, changes, clears or takes off a filter, and hides rows by it.
	Filter(sheet string, o FilterOptions) (FilterResult, error)
	SortRange(sheet string, r grid.Range, keys []SortKey) (SortResult, error)
	// Replace runs fn over cell values (and formulas, when set); sheet ""
	// means every sheet.
	Replace(sheet string, r *grid.Range, fn func(string) (string, bool), formulas bool) ([]Replacement, []string, error)
	// SetNote puts a note on a cell; empty text removes it.
	SetNote(sheet string, row, col int, text, author string) error
	// SetLink puts a hyperlink on a cell; nil removes it.
	SetLink(sheet string, row, col int, l *grid.Link, text string) error

	// SetName names what ref says (Rates!$B$2), or points the name there at
	// it; sheet makes it that sheet's own ("": the workbook's).
	SetName(name, sheet, ref, comment string) (NameChange, error)
	// RenameName renames a name and its uses, on a workbook as opened.
	RenameName(name, sheet, to string) (NameChange, error)
	DeleteName(name, sheet string) (NameChange, error)
	// NameUses lists what uses a name.
	NameUses(name, sheet string) ([]NameUse, error)

	// Save writes the file; with dryRun it only works out the outcome.
	Save(dryRun bool) error
	Close() error
	// Warnings lists problems noticed while editing that did not stop it.
	Warnings() []string
}

// Tracked is an editor that tells what its session did, for the change
// report every changing command prints: the file before and after, and
// what each part of the session wrote, recomputed and moved (see
// xlsx.Effects).
type Tracked interface {
	Before() []byte
	After() []byte
	Effects() []xlsx.Effects
}

type (
	ChartSpec     = xlsx.ChartSpec
	SeriesSpec    = xlsx.SeriesSpec
	FormatOptions = xlsx.FormatOptions
	Override      = xlsx.Override
	FormatResult  = xlsx.FormatResult

	Look           = xlsx.Look
	StyleResult    = xlsx.StyleResult
	Record         = xlsx.Record
	CondFormat     = xlsx.CondFormat
	CondCleared    = xlsx.CondCleared
	ValidationRule = xlsx.ValidationRule
	Validation     = xlsx.Validation
	ViewOptions    = xlsx.ViewOptions
	ViewState      = xlsx.ViewState
	LookRun        = xlsx.LookRun

	ClearWhat     = xlsx.ClearWhat
	CopyOptions   = xlsx.CopyOptions
	RangeResult   = xlsx.RangeResult
	FillOptions   = xlsx.FillOptions
	FilterOptions = xlsx.FilterOptions
	FilterChoice  = xlsx.FilterChoice
	FilterResult  = xlsx.FilterResult
	FilterColumn  = xlsx.FilterColumn
	FillResult    = xlsx.FillResult
	FillLine      = xlsx.FillLine
	SortKey       = xlsx.SortKey
	SortResult    = xlsx.SortResult
	Replacement   = xlsx.Replacement
	TableColumn   = xlsx.TableColumn
	GroupResult   = xlsx.GroupResult
	MovedCells    = xlsx.MovedCells

	TableOptions = xlsx.TableOptions
	TableChange  = xlsx.TableChange
	ColumnTotal  = xlsx.ColumnTotal

	NameChange = xlsx.NameChange
	NameUse    = xlsx.NameUse
)

// ParseLook reads style properties (see xlsx.ParseLook).
func ParseLook(ws []string) (Look, error) { return xlsx.ParseLook(ws) }

// CheckLook refuses properties of which some would do nothing.
func CheckLook(ws []string) error { return xlsx.CheckLook(ws) }

// ParseColor reads a colour: #RRGGBB or a name.
func ParseColor(s string) (string, error) { return xlsx.ParseColor(s) }

// ColorNames lists the colour names ParseColor knows.
func ColorNames() []string { return xlsx.ColorNames() }

// FormatOf names the format of a file by its extension: xlsx or csv.
func FormatOf(path string) (string, error) {
	switch strings.ToLower(filepath.Ext(path)) {
	case ".xls":
		return "", fmt.Errorf("%s: legacy .xls file. Save it as an unencrypted .xlsx in Excel", path)
	case ".xlsx", ".xlsm", ".xltx", ".xltm":
		return "xlsx", nil
	case ".csv", ".tsv":
		return "csv", nil
	}
	return "", fmt.Errorf("%s: unsupported file type %q (supported: .xlsx, .xlsm, .csv, .tsv)", path, filepath.Ext(path))
}

func format(path string) (string, error) { return FormatOf(path) }

// Open reads a workbook.
func Open(path string) (*grid.Workbook, error) {
	kind, err := format(path)
	if err != nil {
		return nil, err
	}
	if kind == "csv" {
		data, err := xlsx.ReadFile(path)
		if err != nil {
			return nil, err
		}
		return openCSV(path, data, mannerOf(path))
	}
	return xlsx.Read(path)
}

// OpenBytes reads a workbook held in memory; name gives its format.
func OpenBytes(name string, data []byte) (*grid.Workbook, error) {
	return OpenKnown(name, data, nil)
}

// OpenKnown is OpenBytes of a version whose manner is known (see
// xlsx.State.Manner).
func OpenKnown(name string, data []byte, manner any) (*grid.Workbook, error) {
	kind, err := format(name)
	if err != nil {
		return nil, err
	}
	if kind == "csv" {
		return openCSV(name, data, manner)
	}
	wb, err := xlsx.ReadBytes(data)
	if err != nil {
		return nil, err
	}
	wb.Path = name
	wb.Size = int64(len(data))
	return wb, nil
}

// Edit opens a workbook for changes, creating it when missing and create is
// set.
func Edit(path string, create bool) (Editor, error) {
	kind, err := format(path)
	if err != nil {
		return nil, err
	}
	if kind == "csv" {
		return editCSV(path, create)
	}
	// A workbook streams its edits (see xlsx.Auto).
	if from := xlsx.StreamFrom(); from >= 0 {
		if st, ok := xlsx.HeldState(path); ok && st != nil {
			return xlsx.OpenState(path, st)
		}
		if data, err := xlsx.ReadFile(path); err == nil && int64(len(data)) >= from {
			return xlsx.OpenAuto(path, data)
		}
	}
	return xlsx.OpenEditor(path, create)
}

// Format applies the house style in place.
func Format(path string, opts FormatOptions) (*FormatResult, error) {
	kind, err := format(path)
	if err != nil {
		return nil, err
	}
	if kind == "csv" {
		return nil, errCSV(path, "formatting")
	}
	return xlsx.Format(path, opts)
}

// Check reports whether Format would leave the file unchanged.
func Check(path string, opts FormatOptions) (bool, *FormatResult, error) {
	kind, err := format(path)
	if err != nil {
		return false, nil, err
	}
	if kind == "csv" {
		return false, nil, errCSV(path, "formatting")
	}
	return xlsx.Check(path, opts)
}

var (
	_ Tracked = (*xlsx.Editor)(nil)
	_ Tracked = (*xlsx.Auto)(nil)
	_ Tracked = (*csvEditor)(nil)
)
