package cli

import (
	"bytes"
	"fmt"
	"math"
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"text/tabwriter"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/diff"
	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/lint"
	"github.com/eemax/sheets/internal/xlsx"
)

// check --against: what changed from one version of a workbook to another,
// whoever wrote either. Inputs and formulas that changed; computed values
// that moved, each traced to its cause upstream (through what each formula
// reads); values that moved with no cause, flagged; features lost; values
// sheets cannot know; and check's own findings on the new version. Rows
// moved, as by a sort, are moved rows, not changes.

// againstResult is what check --against reports.
type againstResult struct {
	File    string `json:"file"`
	Against string `json:"against"`
	// ValuesOnly: a CSV file is one of the two, so only values are
	// compared (no formulas, causes or features).
	ValuesOnly   bool           `json:"values_only,omitempty"`
	Summary      againstSummary `json:"summary"`
	Changed      []changedCell  `json:"changed"`
	Moved        []movedValue   `json:"moved"`
	Unexplained  []movedValue   `json:"unexplained"`
	FeaturesLost []lostFeature  `json:"features_lost"`
	// FeaturesChanged are validations and conditional formats edited on
	// the cells they cover, and drawings that read other cells or no longer
	// stand over theirs: not lost.
	FeaturesChanged []changedFeature `json:"features_changed"`
	// Fewer is what neither list looks at (merged cells, protection, macros
	// and the like), counted: the kinds the new version has less of.
	Fewer    []xlsx.Fewer   `json:"fewer,omitempty"`
	Unknown  []unknownValue `json:"unknown"`
	Findings []checkFinding `json:"findings"`
	// NotCompared are the cells whose lines could not be paired: what changed
	// in them is not known.
	NotCompared []notCompared `json:"not_compared,omitempty"`
	// Rounded are computed values that differ past their 15th digit alone,
	// sheet by sheet: not counted as moved.
	Rounded   []diff.Rounded   `json:"rounded,omitempty"`
	MovedRows []movedRows      `json:"moved_rows"`
	Structure []structureEntry `json:"structure"`
	// Formats are the new cells whose number format is not their column's,
	// and new rows that look like the header.
	Formats  *changeFormats `json:"formats,omitempty"`
	Errors   int            `json:"errors"`
	Warnings int            `json:"warnings"`
	Notes    int            `json:"notes"`
	// Fails says why the command exits 1; empty when it exits 0.
	Fails []string `json:"fails"`
	// Receipt is what --receipt wrote.
	Receipt *receiptInfo `json:"receipt,omitempty"`
	// sides are the two versions (earlier, then the file checked), and
	// renamed the sheets renamed (old name lower-cased, new name; "" for
	// a sheet removed), for the receipt.
	sides   [2]*sideOf
	renamed map[string]string
}

type againstSummary struct {
	Inputs          int `json:"inputs_changed"`
	Formulas        int `json:"formulas_changed"`
	Flagged         int `json:"flagged"`
	Moved           int `json:"moved"`
	Unexplained     int `json:"unexplained"`
	FeaturesLost    int `json:"features_lost"`
	FeaturesChanged int `json:"features_changed"`
	Unknown         int `json:"unknown"`
	MovedRows       int `json:"moved_rows"`
	// OnlyOld and OnlyNew are rows that only one version has, and ColsOld and ColsNew
	// columns, of sheets where both versions have such: whether one became the other
	// cannot be told, so neither what changed in them.
	OnlyOld int `json:"rows_only_in_old,omitempty"`
	OnlyNew int `json:"rows_only_in_new,omitempty"`
	ColsOld int `json:"columns_only_in_old,omitempty"`
	ColsNew int `json:"columns_only_in_new,omitempty"`
	// NewUnlike are new cells whose number format is not their column's.
	NewUnlike int `json:"new_cells_unlike_column"`
}

// notCompared is what of a sheet could not be compared.
type notCompared struct {
	Sheet string `json:"sheet"`
	diff.Gap
}

// changedCell is an input or formula that changed.
type changedCell struct {
	Cell string `json:"cell"`          // Sheet!A1, in the new version
	Was  string `json:"was,omitempty"` // where it was, when elsewhere
	// Kind: input (a value typed in), formula (a formula changed, added
	// or removed), or value (a CSV file's cell).
	Kind   string `json:"kind"`
	Before string `json:"before"` // "" when empty; formulas start with =, text is quoted
	After  string `json:"after"`
	// Flag says why a change looks like a mistake: one row of a formula
	// column unlike the rows around it.
	Flag string `json:"flag,omitempty"`
}

// movedValue is a computed value that moved, with its cause: an input or
// formula change, rows or columns added, removed or moved, a name changed.
type movedValue struct {
	Cell   string `json:"cell"`
	Was    string `json:"was,omitempty"`
	Before string `json:"before"`
	After  string `json:"after"`
	Cause  string `json:"cause,omitempty"`
	// Note says where a value came from when sheets computed it (the file
	// stores none, or one marked as out of date).
	Note string `json:"note,omitempty"`
	// Held, for a value unexplained, are the cells that read it and hold
	// what they held (the sheets calculator getting otherwise from them
	// now): they did not follow it. What it moved lists it as its cause.
	Held []string `json:"held,omitempty"`
	// rowsOnly: only a reordering moved it. Long lists of these can be
	// counted in text without burying what an input or formula moved.
	rowsOnly bool
}

type moveCause struct {
	label    string
	rowsOnly bool
}

// unknownValue is a value sheets cannot compare: unknown on one side, or
// moved with a cause sheets cannot trace.
type unknownValue struct {
	Cell   string `json:"cell"`
	Was    string `json:"was,omitempty"` // where it was, when not the same place
	Before string `json:"before"`
	After  string `json:"after"`
	Why    string `json:"why"`
}

type lostFeature struct {
	Kind  string `json:"kind"` // chart, validation, conditional_format, shape, picture, name, table
	Where string `json:"where"`
	What  string `json:"what,omitempty"`
}

type movedRows struct {
	Sheet string `json:"sheet"`
	From  int    `json:"from"` // the first row's number in the old version
	To    int    `json:"to"`   // and in the new one
	Rows  int    `json:"rows"`
	// Columns are the columns that moved, as A:D, when a sort of a range
	// left the cells beside it where they were; "" for whole rows.
	Columns string `json:"columns,omitempty"`
	// WasColumns are the columns they were in, when cells were cut and
	// pasted into other columns (Columns are where they are now).
	WasColumns   string `json:"was_columns,omitempty"`
	c1, c2       int
	wasC1, wasC2 int
}

// structureEntry is a sheet added, removed or renamed, rows or columns
// added or removed, a name added or changed.
type structureEntry struct {
	Change string `json:"change"`
	Where  string `json:"where"`
	// Holds is what the lines hold: each of them where only the old version has some and
	// only the new one others, else the first.
	Holds []lineHeld `json:"holds,omitempty"`
}

// lineHeld is a row, or a column by its first cells, and what it holds.
type lineHeld struct {
	At    string `json:"at"`
	Holds string `json:"holds"`
}

// onlyOne counts the rows and columns of a sheet that only one version has, where both have
// such, and tells whether they do, of rows and of columns.
func (r *report) onlyOne(j *job, alone []aloneRow) (rows, cols bool) {
	held := func(s *grid.Sheet, lines, but []int, w *grid.Workbook) (n int) {
		for _, l := range lines {
			if !slices.Contains(but, l) && diff.RowText(w, s, l, 1, s.RowLen(l)) != "" {
				n++
			}
		}
		return n
	}
	s := &r.out.Summary
	gone, come := held(j.sa, j.rowsRemoved, j.typedOld, r.A.wb), held(j.sb, j.rowsAdded, j.typed, r.B.wb)
	for _, a := range alone { // a row of a table beside others is one too
		if a.added {
			come++
		} else {
			gone++
		}
	}
	if gone > 0 && come > 0 {
		s.OnlyOld, s.OnlyNew, rows = s.OnlyOld+gone, s.OnlyNew+come, true
	}
	if gone, come := len(j.colsRemoved), len(j.colsAdded); gone > 0 && come > 0 {
		s.ColsOld, s.ColsNew, cols = s.ColsOld+gone, s.ColsNew+come, true
	}
	return rows, cols
}

// linesHeld is what the lines from..to hold: all of them, or the first alone.
func linesHeld(w *grid.Workbook, s *grid.Sheet, from, to int, cols, all bool) (out []lineHeld) {
	for l := from; l <= to && (all || l == from); l++ {
		text := ""
		if cols {
			text = diff.ColumnText(w, s, l)
		} else {
			text = diff.RowText(w, s, l, 1, s.RowLen(l))
		}
		if text != "" {
			out = append(out, lineHeld{lineRange(s.Name, l, l, cols), text})
		}
	}
	return out
}

// apart says of which lines a count of changes is, "" for all.
func (s againstSummary) apart() string {
	switch {
	case s.OnlyOld > 0 && s.ColsOld > 0:
		return " in the rows and columns both have"
	case s.OnlyOld > 0:
		return " in the rows both have"
	case s.ColsOld > 0:
		return " in the columns both have"
	}
	return ""
}

// onlyIn says how many lines only one version has.
func (s againstSummary) onlyIn() (out []string) {
	if s.OnlyOld > 0 {
		out = append(out, countOf(s.OnlyOld, "row")+" only in the old and "+grid.FormatNumber(float64(s.OnlyNew))+" only in the new")
	}
	if s.ColsOld > 0 {
		out = append(out, countOf(s.ColsOld, "column")+" only in the old and "+grid.FormatNumber(float64(s.ColsNew))+" only in the new")
	}
	return out
}

// againstListed bounds the entries text output lists per section; --json
// lists them all.
const againstListed = 10

// causeListed bounds the cells changed a moved value names as its cause (then
// "and more"), in text and --json alike.
const causeListed = 5

// againstWidth bounds what text output shows of a value or formula,
// againstNote of a cause, flag or reason, and againstFinding of the check's
// own findings, which end with what to do (as sheets diff cuts values);
// --json gives them whole.
const (
	againstWidth   = 120
	againstNote    = 240
	againstFinding = 400
)

// clip cuts a value or formula for text output; clipNote a cause, flag or
// reason.
func clip(s string) string     { return grid.Truncate(s, againstWidth) }
func clipNote(s string) string { return grid.Truncate(s, againstNote) }

// change shows a value or formula before and after, each cut; from where they
// differ, when the cut would show the same of both.
func change(before, after string) string {
	before, after = grid.CutApart(before, after, againstWidth)
	return orEmpty(before) + " → " + orEmpty(after)
}

// cellAt names a cell: Sheet!A1.
func cellAt(sheet string, row, col int) string {
	return grid.QuoteSheet(sheet) + "!" + grid.CellName(row, col)
}

// valueOf is a cell's value as a reader sees it, and whether sheets knows
// it.
type valueOf struct {
	text string
	cell grid.Cell
	// num is a number as the 1900 date system counts it: a date in a 1904
	// workbook is 1,462 days earlier by its serial, which says nothing of
	// the date.
	num   float64
	known bool
	// mac tells that the workbook counts dates from 1904; format is the
	// cell's number format.
	mac    bool
	format grid.Format
}

// epochDays are the days between the 1900 and the 1904 date systems.
const epochDays = 1462

// value reads a cell's value, computing a formula's when the file holds
// none.
func value(wb *grid.Workbook, s *grid.Sheet, row, col int) valueOf {
	c := wb.Value(s, row, col)
	if c == nil {
		return valueOf{known: true}
	}
	if c.Pending {
		return valueOf{text: "?"}
	}
	return valueFrom(wb, c)
}

// bare reads a cell's value as value does, without the text it shows: what
// a total over many cells counts (a number, its kind, whether it is known).
func bare(wb *grid.Workbook, s *grid.Sheet, row, col int) valueOf {
	c := wb.Value(s, row, col)
	if c == nil {
		return valueOf{known: true}
	}
	if c.Pending {
		return valueOf{}
	}
	return numbered(wb, c, valueOf{cell: *c, num: c.Num, known: true})
}

// valueFrom reads a cell that holds a value.
func valueFrom(wb *grid.Workbook, c *grid.Cell) valueOf {
	return numbered(wb, c, valueOf{text: valueText(wb, c), cell: *c, num: c.Num, known: true})
}

// numbered completes a value with how its workbook counts dates.
func numbered(wb *grid.Workbook, c *grid.Cell, v valueOf) valueOf {
	v.mac = wb.Date1904
	if c.Kind == grid.Number {
		v.format = wb.FormatOf(c)
		if v.mac && (v.format.Kind == grid.Date || v.format.Kind == grid.DateTime) {
			v.num += epochDays
		}
	}
	return v
}

func valueText(wb *grid.Workbook, c *grid.Cell) string {
	if c.Kind == grid.Empty {
		return ""
	}
	v := grid.Display(c, wb.FormatOf(c), wb.Date1904)
	if c.Kind == grid.Text {
		return strconv.Quote(v)
	}
	return v
}

// sameResults tells whether two known computed values are the same,
// numbers to Excel's 15 significant digits: what its calculator and ours,
// or two producers writing one result, may differ in is the digits past
// them. A result under 1e-15 is as good as zero: what cancellation leaves
// of a sum or a difference.
func sameResults(a, b valueOf) bool { return sameValues(a, b, false) }

// sameInputs tells whether two known typed values (a number, text, a CSV
// file's cell) are the same, exactly: a barcode, an order number or an
// amount in the millions differs in digits a tolerance would take for
// rounding. Numbers compare as the files store them; across the two date
// systems, as the days they count to 15 digits.
func sameInputs(a, b valueOf) bool { return sameValues(a, b, true) }

func sameValues(a, b valueOf, exact bool) bool {
	x, y := a.cell, b.cell
	if x.Kind != y.Kind {
		return false
	}
	switch x.Kind {
	case grid.Number:
		if a.mac == b.mac {
			return x.Num == y.Num || !exact && grid.SameButRounding(x.Num, y.Num)
		}
		if exact && a.num == x.Num && b.num == y.Num {
			return x.Num == y.Num // no date
		}
		return grid.SameButRounding(a.num, b.num)
	case grid.Picture:
		id, _ := x.PictureInfo()
		return id != "" && x.Text == y.Text
	case grid.Text, grid.Error:
		return x.Text == y.Text
	case grid.Bool:
		return x.Bool == y.Bool
	}
	return true
}

// textsApart shows two values that differ so that they can be told apart: when
// both read the same, a number with all that its format hides (the time of a
// date, digits past the 15th).
func textsApart(a, b valueOf) (string, string) {
	if a.text == b.text && a.known && b.known && a.cell.Kind == grid.Number && b.cell.Kind == grid.Number {
		return grid.NumbersApart(a.cell.Num, a.format, a.mac, b.cell.Num, b.format, b.mac)
	}
	return a.text, b.text
}

// arrays finds the array formulas whose results hold cells, sheet by
// sheet.
type arrays map[*grid.Sheet][]grid.Range

// anchor gives the cell of the array formula whose result holds a cell,
// when that is another cell.
func (x arrays) anchor(s *grid.Sheet, row, col int) (int, int, bool) {
	rgs, ok := x[s]
	if !ok {
		for _, rg := range append(append([]grid.Range{}, s.Spills...), s.Arrays...) {
			if rg.Rows()*rg.Cols() > 1 {
				rgs = append(rgs, rg)
			}
		}
		x[s] = rgs
	}
	for _, rg := range rgs {
		if rg.Contains(row, col) && (rg.R1 != row || rg.C1 != col) {
			return rg.R1, rg.C1, true
		}
	}
	return 0, 0, false
}

// sideOf is one version: its file, workbook as fixed (results sheets can
// compute stored), and why results are unknown.
type sideOf struct {
	tabs   []formula.Table       // see tables
	dims   map[string]grid.Range // declared ranges, by sheet name
	path   string
	data   []byte
	wb     *grid.Workbook
	asRead *grid.Workbook    // before fixing formula results, for comparing pivot sources
	why    map[string]string // by cellAt, lower-cased
	stored map[string]string // results sheets computed: by cellAt, lower-cased, a note
	// differ are the results the file stores that the sheets calculator,
	// from what each formula reads as stored, gets otherwise (check keeps
	// Excel's): by cellAt, lower-cased.
	differ map[string]xlsx.Difference
	csv    bool
	// fixed is the file with the results sheets computes stored (nil when
	// that changes nothing), which the receipt's pictures are drawn from.
	fixed []byte
}

func (x *sideOf) unknownWhy(sheet string, row, col int) string {
	if w := x.why[strings.ToLower(cellAt(sheet, row, col))]; w != "" {
		return w
	}
	return "the sheets calculator cannot compute it"
}

// computed tells whether a cell holds a computed value: a formula, or
// part of an array formula's result.
func (x arrays) computed(s *grid.Sheet, row, col int) bool {
	if c := s.At(row, col); c != nil && c.Formula != "" {
		return true
	}
	_, _, ok := x.anchor(s, row, col)
	return ok
}

// readSide reads one version for --against.
func (a *app) readSide(path string, cr *xlsx.CheckResult) (*sideOf, error) {
	x := &sideOf{path: path, why: map[string]string{}, stored: map[string]string{}, differ: map[string]xlsx.Difference{}}
	kind, err := book.FormatOf(path)
	if err != nil {
		return nil, err
	}
	if kind == "csv" {
		x.csv = true
		x.wb, err = a.open(path)
		return x, err
	}
	if x.data, err = xlsx.Peek(path); err != nil {
		return nil, err
	}
	if cr == nil {
		// Compared as check compares, so a result it stores that the sheets
		// calculator disagrees with is known for what it is.
		if cr, err = xlsx.CheckResults(path, x.data, checkTime); err != nil {
			return nil, err
		}
	}
	if err := xlsx.Damage(cr.Before); err != nil {
		return nil, fmt.Errorf("cannot compare %s: %w", path, err)
	}
	for _, d := range cr.Differ {
		x.differ[strings.ToLower(cellAt(d.Sheet, d.Row, d.Col))] = d
	}
	x.wb = cr.After
	if slices.ContainsFunc(cr.Before.Sheets, func(s *grid.Sheet) bool { return len(s.Pivots) > 0 }) {
		x.asRead = cr.Before
	}
	for _, u := range cr.Unknown {
		x.why[strings.ToLower(cellAt(u.Sheet, u.Row, u.Col))] = u.Why
	}
	if cr.FixError != "" {
		x.wb = cr.Before // values computed as read
	} else {
		x.fixed = cr.Data
	}
	for _, c := range cr.Changes {
		switch c.Kind {
		case "stored":
			x.stored[strings.ToLower(cellAt(c.Sheet, c.Row, c.Col))] = "the file stores no result"
		case "replaced":
			x.stored[strings.ToLower(cellAt(c.Sheet, c.Row, c.Col))] = "the file's result, marked as out of date, is " + showCell(c.Before)
		}
	}
	return x, nil
}

// against reports what changed from before to path. res is check's report
// on path, cr its results (nil for a CSV file).
func (a *app) against(path, before string, res *checkResult, cr *xlsx.CheckResult) (*againstResult, error) {
	out := &againstResult{File: path, Against: before, Findings: res.Findings,
		Changed: []changedCell{}, Moved: []movedValue{}, Unexplained: []movedValue{}, FeaturesLost: []lostFeature{}, FeaturesChanged: []changedFeature{},
		Unknown: []unknownValue{}, MovedRows: []movedRows{}, Structure: []structureEntry{}}
	B, err := a.readSide(path, cr)
	if err != nil {
		return nil, err
	}
	A, err := a.readSide(before, nil)
	if err != nil {
		return nil, err
	}
	out.ValuesOnly = A.csv || B.csv
	r := &report{out: out, A: A, B: B, arrays: arrays{}}
	if !out.ValuesOnly {
		if r.fa, A.dims, err = xlsx.FeaturesAndDimensions(A.data); err != nil {
			return nil, fmt.Errorf("%s: %w", before, err)
		}
		if r.fb, B.dims, err = xlsx.FeaturesAndDimensions(B.data); err != nil {
			return nil, fmt.Errorf("%s: %w", path, err)
		}
	}
	r.tableColumns()
	r.compare()
	if !out.ValuesOnly {
		if out.Formats, err = r.formats(); err != nil {
			return nil, err
		}
		if out.Formats != nil {
			out.Summary.NewUnlike = out.Formats.Cells
		}
	}
	rangeReads.Store(int64(r.reads))
	out.sides, out.renamed = [2]*sideOf{A, B}, r.renamed
	if !out.ValuesOnly {
		r.sortedFeatures()
		out.FeaturesLost, out.FeaturesChanged = compareFeatures(r.fa, r.fb, r.renamed, r.tables, r.featureShift())
		if r.te != nil {
			r.te.asBefore(r.fa, out.FeaturesLost, out.FeaturesChanged)
		}
		l, c := pivotChanges(A.asRead, B.asRead, r.renamed)
		if len(l) > 0 {
			out.FeaturesLost = append(l, out.FeaturesLost...)
		}
		if len(c) > 0 {
			out.FeaturesChanged = append(c, out.FeaturesChanged...)
		}
		if out.Fewer, err = fewerOf(A.data, B.data, r.renamed); err != nil {
			return nil, err
		}
	}
	s := &out.Summary
	for _, c := range out.Changed {
		if c.Kind == "formula" {
			s.Formulas++
		} else {
			s.Inputs++
		}
		if c.Flag != "" {
			s.Flagged++
		}
	}
	s.Moved, s.Unexplained, s.FeaturesLost, s.Unknown = len(out.Moved), len(out.Unexplained), len(out.FeaturesLost), len(out.Unknown)
	s.FeaturesChanged = len(out.FeaturesChanged)
	for _, m := range out.MovedRows {
		s.MovedRows += m.Rows
	}
	return out, nil
}

// formats lists what is new in the sheets both versions have, and looks
// unlike what is around it.
func (r *report) formats() (*changeFormats, error) {
	var looks []xlsx.NewLook
	order := map[string]int{}
	for i, sb := range r.B.wb.Sheets {
		order[strings.ToLower(sb.Name)] = i
	}
	for _, sa := range r.A.wb.Sheets {
		m := r.lines[strings.ToLower(sa.Name)]
		if m == nil {
			continue
		}
		sb := r.B.wb.Sheet(m.sheet)
		if sb == nil || sb.Used().Empty() {
			continue
		}
		u := sb.Used()
		held := make([][]uint64, u.R2+1) // the cells of sb that sa held, a bit for each
		rows := make([]bool, u.R2+1)
		sa.Each(sa.Used(), func(row, col int, c *grid.Cell) {
			if c.IsEmpty() {
				return
			}
			to, at := m.rowOf(row, col), m.col[col]
			if m.pastedAt(row, col) {
				at = col + m.pasteDC
			}
			if to < 1 || to > u.R2 || at < 1 || at > u.C2 {
				return
			}
			rows[to] = true
			if held[to] == nil {
				held[to] = make([]uint64, u.C2/64+1)
			}
			held[to][at/64] |= 1 << (at % 64)
		})
		had := func(row, col int) bool { return held[row] != nil && held[row][col/64]&(1<<(col%64)) != 0 }
		more, err := xlsx.LooksAgainst(r.B.data, r.B.wb, sb, had, func(row int) bool { return rows[row] })
		if err != nil {
			return nil, err
		}
		looks = append(looks, more...)
	}
	return groupLooks(looks, order, r.B.path, againstListed), nil
}

// rangeReads is how many cells the last check --against read one by one to
// tell what a total over them gives (for a test: a column of running totals
// must read each cell once, not once for each total).
var rangeReads atomic.Int64

// report works out an againstResult.
type report struct {
	out  *againstResult
	A, B *sideOf
	// renamed maps each old sheet (lower-cased) to its new name; a sheet
	// removed maps to "".
	renamed map[string]string

	sources []xlsx.Source
	causes  []string
	// cells is how many of the sources come first as cells changed (inputs
	// and formulas).
	cells int
	// lineSources are rows, columns and sheets added or moved, which come
	// after the cells changed.
	lineSources []xlsx.Source
	lineCauses  []string
	// lineAdded says which of the lineSources are rows or columns added, and
	// on which sheet (as now named), by their index.
	lineAdded map[int]addedLines
	// candidates are computed values that moved, to trace; held those that
	// did not, whose results the sheets calculator disagrees with.
	candidates []candidate
	held       []heldValue
	// heldAt are the formulas (as now placed) whose values held: what they read
	// may have changed, but nothing downstream moved because of them, so the
	// tracing stops there.
	heldAt map[xlsx.At]bool
	// unknownSrc are formulas whose values are unknown, and why.
	unknownSrc []xlsx.Source
	unknownWhy []string
	// formulaSrc are formulas that are causes themselves (rows removed
	// across their references, a name they use changed).
	formulaSrc map[xlsx.At]string
	// edits are the lines added and removed on each sheet (new names), and
	// renames the sheets renamed (old name lower-cased, new name).
	edits   []lineEdit
	renames [][2]string
	arrays  arrays
	// fa and fb are the features each version carries; tables the Excel
	// tables renamed (old name lower-cased to new), tableRenames the same in
	// order.
	fa, fb       []xlsx.Feature
	tables       map[string]string
	tableRenames [][2]string
	// anyLines: some sheet had lines added or removed; anyCut: cells cut and
	// pasted.
	anyLines, anyCut bool
	// removedSheets are the sheets removed, as the old version names them;
	// removedRefs find what DeleteLines leaves of a reference to each.
	removedSheets []string
	removedRefs   []*regexp.Regexp
	// lines pairs each old sheet's rows and columns with the new version's
	// (by the old name, lower-cased); cur is the sheet being compared.
	lines map[string]*lineMap
	cur   *lineMap
	// trA and trB follow what each version's formulas read (trA once asked
	// for); resultOK remembers resultHolds by cell.
	trA, trB *xlsx.Tracer
	resultOK map[xlsx.At]bool
	// totals are the running totals of each column of the new version that a
	// total over it was asked of (see readRange), used each sheet's used range.
	totals map[totalsKey]*colTotals
	used   map[*grid.Sheet]grid.Range
	// reads counts the cells read one by one to tell what a total over them
	// should give (readRange).
	reads int
	// notTyped are the sheets (old names, lower-cased) whose last rows are not
	// taken as removed with cells typed in where they were (typedRemoved);
	// toldCleared those whose last rows removed alone, or a row removed beside a
	// sort, are told cleared where they were. Each is set from its own evidence.
	notTyped, toldCleared map[string]bool
	// inReach is what the cells changed reach (inputReach); lineTouch the
	// lines added and removed that formulas read, by where the formula is now
	// (linesTouching).
	inReach   map[xlsx.At]xlsx.Reach
	lineTouch map[xlsx.At][]lineKey
	// moved are the formulas (as now placed) whose values moved with no cause
	// of their own; addReach those of them that rows or columns added reach,
	// by the lines (readsMovedBy).
	moved    rowsIndex
	addReach map[addedLines]rowsIndex
	// te are the columns added to Excel tables and removed from them, which A
	// and fa have made (tableColumns); nil for none.
	te *tableEdits
}

// rowsIndex is cells of a workbook by sheet (lower-cased) and column, their
// rows in order.
type rowsIndex map[string]map[int][]int

func (x rowsIndex) add(at xlsx.At) {
	k := strings.ToLower(at.Sheet)
	if x[k] == nil {
		x[k] = map[int][]int{}
	}
	x[k][at.Col] = append(x[k][at.Col], at.Row)
}

func (x rowsIndex) sort() {
	for _, byCol := range x {
		for _, rows := range byCol {
			sort.Ints(rows)
		}
	}
}

// within tells whether a cell of the index lies in an area of a sheet, but
// those skip tells of.
func (x rowsIndex) within(sheet string, a engine.Area, skip func(row, col int) bool) bool {
	for col, rows := range x[strings.ToLower(sheet)] {
		if col < a.C1 || col > a.C2 {
			continue
		}
		for i := sort.SearchInts(rows, a.R1); i < len(rows) && rows[i] <= a.R2; i++ {
			if !skip(rows[i], col) {
				return true
			}
		}
	}
	return false
}

// lineKey is a kind of lines changed: the rows (or columns) removed from a
// sheet (as the old version names it) or added to it (as now).
type lineKey struct {
	removed bool
	sheet   string // lower-cased
	cols    bool
}

// inputReach is the cells changed that reach each formula (the first few),
// through formulas whose values moved.
func (r *report) inputReach() map[xlsx.At]xlsx.Reach {
	if r.inReach == nil {
		r.inReach = map[xlsx.At]xlsx.Reach{}
		if r.cells > 0 {
			r.inReach = r.tracerB().SpreadAllUnless(r.sources[:r.cells], causeListed, func(at xlsx.At) bool { return r.heldAt[at] })
		}
	}
	return r.inReach
}

// linesTouching tells, for each formula of the new version (by where it is),
// the lines added and removed that it reads directly: the removed ones by the
// old formula, as the old version had it.
func (r *report) linesTouching() map[xlsx.At][]lineKey {
	if r.lineTouch != nil {
		return r.lineTouch
	}
	r.lineTouch = map[xlsx.At][]lineKey{}
	for _, e := range r.edits {
		old := e.sheet
		for was, now := range r.renamed {
			if sa := r.A.wb.Sheet(was); sa != nil && strings.EqualFold(now, e.sheet) {
				old = sa.Name
				break
			}
		}
		for _, cols := range []bool{false, true} {
			gone, added := e.rowsRemoved, e.rowsAdded
			if cols {
				gone, added = e.colsRemoved, e.colsAdded
			}
			key := lineKey{true, strings.ToLower(old), cols}
			for at := range r.tracerA().Touching(old, gone, cols) {
				if m := r.lines[strings.ToLower(at.Sheet)]; m != nil && m.rowOf(at.Row, at.Col) > 0 && m.col[at.Col] > 0 {
					here := xlsx.At{Sheet: m.sheet, Row: m.rowOf(at.Row, at.Col), Col: m.col[at.Col]}
					r.lineTouch[here] = append(r.lineTouch[here], key)
				}
			}
			key = lineKey{false, strings.ToLower(e.sheet), cols}
			for at := range r.tracerB().Touching(e.sheet, added, cols) {
				r.lineTouch[at] = append(r.lineTouch[at], key)
			}
		}
	}
	return r.lineTouch
}

// alongside tells whether something else than the lines of a kind changed
// what a value reads: a cell changed that reaches it, or lines of another
// kind that it reads. The value's net move is then no telling of what these
// lines did to it.
func (r *report) alongside(c *candidate, own lineKey) bool {
	if c.cause != "" || r.out.ValuesOnly {
		return false
	}
	if _, ok := r.inputReach()[c.at]; ok {
		return true
	}
	for _, k := range r.linesTouching()[c.at] {
		if k != own {
			return true
		}
	}
	return false
}

// tracerA follows what the old version's formulas read.
func (r *report) tracerA() *xlsx.Tracer {
	if r.trA == nil {
		r.trA = xlsx.NewTracer(r.A.wb)
	}
	return r.trA
}

// tracerB follows what the new version's formulas read.
func (r *report) tracerB() *xlsx.Tracer {
	if r.trB == nil {
		r.trB = xlsx.NewTracer(r.B.wb)
	}
	return r.trB
}

// lineMap gives the new number of each row and column kept, and its sheet's
// new name.
type lineMap struct {
	sheet    string
	row, col map[int]int
	// moved are the old rows a sort moved: a formula in one moved with it,
	// its references rewritten as for a copy.
	moved map[int]bool
	// blocks are columns whose rows a sort moved on its own.
	blocks []blockMap
	// replaced is job.replaced.
	replaced int
	// pasted are the old rows cut and pasted (job.pasted), in the columns
	// pasteC1 to pasteC2 (0 for whole rows).
	pasted           map[int]bool
	pasteC1, pasteC2 int
	// pasteDC is how many columns right the cells cut and pasted went; cells
	// is the block of them when it is among others that stayed (as numbered
	// before).
	pasteDC int
	cells   grid.Range
}

// pastedAt tells whether an old cell was cut and pasted elsewhere.
func (m *lineMap) pastedAt(row, col int) bool {
	if m.cells.R1 > 0 {
		return m.cells.Contains(row, col)
	}
	return m.pasted[row]
}

// blockMap is lineMap's for the columns of a block (diff.Block): the old
// columns, the new number of each row kept there, the rows a sort moved,
// and the new columns it spans.
type blockMap struct {
	cols   map[int]bool
	row    map[int]int
	moved  map[int]bool
	c1, c2 int
}

// block gives the block an old column is in, or nil.
func (m *lineMap) block(col int) *blockMap {
	for i := range m.blocks {
		if m.blocks[i].cols[col] {
			return &m.blocks[i]
		}
	}
	return nil
}

// rowOf gives the new number of an old cell's row (0: removed).
func (m *lineMap) rowOf(row, col int) int {
	if b := m.block(col); b != nil {
		return b.row[row]
	}
	return m.row[row]
}

// movedAt tells whether a sort moved an old cell's row.
func (m *lineMap) movedAt(row, col int) bool {
	if b := m.block(col); b != nil {
		return b.moved[row]
	}
	return m.moved[row]
}

// removal is rows or columns removed from a sheet, as runs numbered as
// before, each with its label.
type removal struct {
	sheet  string // as the old version names it
	cols   bool
	runs   [][2]int
	labels []string
}

// lineEdit is the rows and columns added (numbered as now) and removed
// (numbered as before) on a sheet, as runs.
type lineEdit struct {
	sheet                  string
	rowsRemoved, rowsAdded [][2]int
	colsRemoved, colsAdded [][2]int
	// colsMoved are columns taken out and put in elsewhere, one after the
	// other, each numbered as the columns kept stand when it goes: from, to.
	colsMoved [][2]int
	// movedOld and movedNew span the rows a sort moved (as numbered before
	// and now; zero when none moved), with the rows removed or added joining
	// them. Where rows were added or removed within them cannot be told: the
	// sort took them elsewhere.
	movedOld, movedNew [2]int
	// cut is cells cut and pasted on the sheet (job.cut).
	cut []formula.Move
}

// After comparing a result, tracing needs its displayed text and the
// numbers for totals. A sort can move every result, so don't carry two
// whole cells and their formats along for each of them.
type tracedValue struct {
	text     string
	kind     grid.Kind
	num, raw float64 // the common epoch and the file's
}

func (v valueOf) traced() tracedValue {
	return tracedValue{text: v.text, kind: v.cell.Kind, num: v.num, raw: v.cell.Num}
}

type candidate struct {
	at     xlsx.At
	before tracedValue
	after  tracedValue
	was    string
	note   string
	// via is where an array formula now is whose result held the cell
	// before and no longer does (a spill that shrank): what moved it moved
	// the cell.
	via *xlsx.At
	// old is where it was in the old version (report.A).
	old xlsx.At
	// cause is the cell's own change, when it is a formula changed.
	cause string
	// shift is a formula that a sort or lines added or removed moved, or
	// whose references Excel rewrote for them: what moved it, when nothing
	// else did, moved its value (ROW(), an implicit intersection).
	shift *shiftOf
}

// heldValue is a computed value that did not move, whose result the new
// version stores and the sheets calculator gets otherwise (calc): where it
// was (cellAt, lower-cased), and its value.
type heldValue struct {
	at          xlsx.At
	old         string
	was         string // as given for a changed place, else empty
	value, calc valueOf
	from        xlsx.At // where it was, in report.A
}

// shiftOf is where a formula was, and its text before and now.
type shiftOf struct {
	sheet    string // the old version's name
	row, col int
	old, now string
}

// addedLines is a source that is rows (or columns, with cols) added to a sheet.
type addedLines struct {
	sheet string
	cols  bool
}

// cause adds a change whose cells others follow: a cell's own (an input
// or formula), which is the nearer cause, or rows and columns added,
// removed or moved (structural).
func (r *report) cause(sheet string, rg grid.Range, label string) {
	r.sources = append(r.sources, xlsx.Source{Sheet: sheet, Range: rg})
	r.causes = append(r.causes, label)
}

// added adds rows or columns added as a cause.
func (r *report) added(sheet string, rg grid.Range, label string, cols bool) {
	if r.lineAdded == nil {
		r.lineAdded = map[int]addedLines{}
	}
	r.lineAdded[len(r.lineSources)] = addedLines{sheet: sheet, cols: cols}
	r.structural(sheet, rg, label)
}

func (r *report) structural(sheet string, rg grid.Range, label string) {
	r.lineSources = append(r.lineSources, xlsx.Source{Sheet: sheet, Range: rg, Readers: true})
	r.lineCauses = append(r.lineCauses, label)
}

// heldNumber notes rows that moved yet kept their numbers: the rows around
// them moved, or rows were added or removed above them.
func heldNumber(m movedRows) string {
	if m.From == m.To && m.c1 == m.wasC1 {
		return " (its number held; the rows around it moved)"
	}
	return ""
}

func lineRange(sheet string, from, to int, cols bool) string {
	q := grid.QuoteSheet(sheet) + "!"
	if cols {
		if from == to {
			return q + grid.ColName(from)
		}
		return q + grid.ColName(from) + ":" + grid.ColName(to)
	}
	if from == to {
		return q + strconv.Itoa(from)
	}
	return q + strconv.Itoa(from) + ":" + strconv.Itoa(to)
}

// pairReplaced pairs, in order, the rows removed and added in the same
// place: a row whose every value changed is changed, not replaced, unless
// typed says of the pair (the old row, the new, and whether no row kept
// follows them) that the new row is cells typed in where the old row was
// removed (typed rows are left unpaired: removed, and the cells typed in).
// Where a sort moved the rows (sorted) a place says nothing: rows that share too
// little to be known again are the ones removed and the ones added.
func pairReplaced(rows []diff.Pair, sorted bool, typed func(o, n int, last bool) bool) []diff.Pair {
	var out []diff.Pair
	for i := 0; i < len(rows); {
		if rows[i].Old != 0 && rows[i].New != 0 {
			out = append(out, rows[i])
			i++
			continue
		}
		var olds, news []int
		for ; i < len(rows) && (rows[i].Old == 0 || rows[i].New == 0); i++ {
			if rows[i].New == 0 {
				olds = append(olds, rows[i].Old)
			} else {
				news = append(news, rows[i].New)
			}
		}
		n := min(len(olds), len(news))
		for k := 0; k < n; k++ {
			if typed != nil && typed(olds[k], news[k], i >= len(rows)) || sorted {
				out = append(out, diff.Pair{Old: olds[k]}, diff.Pair{New: news[k]})
				continue
			}
			out = append(out, diff.Pair{Old: olds[k], New: news[k]})
		}
		for _, o := range olds[n:] {
			out = append(out, diff.Pair{Old: o})
		}
		for _, w := range news[n:] {
			out = append(out, diff.Pair{New: w})
		}
	}
	return out
}

// alikeKey is what a cell holds as rows are compared for being alike: its
// value, or its formula by its pattern (relative to the cell); "" for none.
func alikeKey(wb *grid.Workbook, s *grid.Sheet, row, col int) string {
	c := s.At(row, col)
	if c == nil || c.IsEmpty() {
		return ""
	}
	if c.Formula != "" {
		k := formula.PatternKey(folded(c.Formula), row, col)
		return "=" + k
	}
	return value(wb, s, row, col).text
}

// alikeLimit bounds the rows pairAlike compares, each with each.
const alikeLimit = 500

// reseatReach is how many rows removed or added beside a row changed reseat
// looks at, each way.
const reseatReach = 32

// reseat pairs a row changed with the row removed (or added) beside it that
// differs from it in the fewest cells, when the alignment paired it with
// another that differs in more: the alignment pairs a row with the first of
// the rows removed that is mostly alike, or in order, and formulas of one
// pattern make any row alike (a row deleted, then a cell set in the row that
// moved up into its place: the row deleted is the one removed, not the one
// the cell is in, nor, when a blank row follows, the blank one). A row
// removed counts as one change, so the story with the fewest cells changed
// is the one told. It gives the rows with those pairs.
func (r *report) reseat(sa, sb *grid.Sheet, rows []diff.Pair, cols [][2]int) []diff.Pair {
	differ := func(o, n int) int {
		k := 0
		for _, c := range cols {
			x, y := alikeKey(r.A.wb, sa, o, c[0]), alikeKey(r.B.wb, sb, n, c[1])
			if x != y {
				k++
			}
		}
		return k
	}
	// Rows that hold an array formula's result (spilled) are not rows typed
	// in: a result that shrank moves what is below it up (pairSpilled).
	results := func(s *grid.Sheet) func(row int) bool {
		var rgs []grid.Range
		for _, rg := range append(append([]grid.Range{}, s.Spills...), s.Arrays...) {
			if rg.Rows()*rg.Cols() > 1 {
				rgs = append(rgs, rg)
			}
		}
		return func(row int) bool {
			for _, rg := range rgs {
				if row >= rg.R1 && row <= rg.R2 {
					return true
				}
			}
			return false
		}
	}
	spillA, spillB := results(sa), results(sb)
	ok := func(q diff.Pair) bool { return q.Old == 0 || !spillA(q.Old) && (q.New == 0 || !spillB(q.New)) }
	cur, copied := rows, false
	for i := range cur {
		q := cur[i]
		if q.Old == 0 || q.New == 0 || !ok(q) {
			continue
		}
		if i+1 >= len(cur) || cur[i+1].Old != 0 && cur[i+1].New != 0 {
			if i == 0 || cur[i-1].Old != 0 && cur[i-1].New != 0 {
				continue // no row removed or added beside it
			}
		}
		best, fewest := -1, differ(q.Old, q.New)
		// The rows removed or added beside it (both ways), each a candidate
		// to take its place when it differs in fewer cells.
		for _, step := range []int{1, -1} {
			for k, n := i+step, 0; k >= 0 && k < len(cur) && n < reseatReach; k, n = k+step, n+1 {
				o := cur[k]
				if o.Old != 0 && o.New != 0 {
					break
				}
				if o.Old != 0 && spillA(o.Old) || o.New != 0 && spillB(o.New) {
					continue
				}
				d := 0
				if o.New == 0 {
					d = differ(o.Old, q.New)
				} else {
					d = differ(q.Old, o.New)
				}
				if d < fewest {
					best, fewest = k, d
				}
			}
		}
		if best < 0 {
			continue
		}
		if !copied {
			cur, copied = append([]diff.Pair{}, rows...), true
		}
		if cur[best].New == 0 {
			cur[best].New, cur[i].New = q.New, 0
		} else {
			cur[best].Old, cur[i].Old = q.Old, 0
		}
	}
	return cur
}

// pairAlike pairs the rows removed with the rows added that are mostly
// alike (at least half their cells the same, formulas by their pattern):
// rows a sort moved and an edit changed. It gives the rows, with those
// pairs.
func (r *report) pairAlike(sa, sb *grid.Sheet, rows []diff.Pair, cols [][2]int) []diff.Pair {
	var olds, news []int
	for _, q := range rows {
		switch {
		case q.New == 0:
			olds = append(olds, q.Old)
		case q.Old == 0:
			news = append(news, q.New)
		}
	}
	if len(olds) == 0 || len(news) == 0 || len(olds)*len(news) > alikeLimit*alikeLimit {
		return rows
	}
	keys := func(wb *grid.Workbook, s *grid.Sheet, rows []int, pick int) map[int][]string {
		out := make(map[int][]string, len(rows))
		for _, row := range rows {
			ks := make([]string, len(cols))
			for i, c := range cols {
				ks[i] = alikeKey(wb, s, row, c[pick])
			}
			out[row] = ks
		}
		return out
	}
	ka, kb := keys(r.A.wb, sa, olds, 0), keys(r.B.wb, sb, news, 1)
	taken := map[int]bool{}
	paired := map[int]int{} // new row → old row
	for _, nr := range news {
		best, score := 0, 0
		for _, or := range olds {
			if taken[or] {
				continue
			}
			same, used := 0, 0
			for i := range cols {
				x, y := ka[or][i], kb[nr][i]
				if x == "" && y == "" {
					continue
				}
				used++
				if x == y {
					same++
				}
			}
			if used > 0 && same*2 >= used && same > score {
				best, score = or, same
			}
		}
		if best > 0 {
			taken[best], paired[nr] = true, best
		}
	}
	if len(paired) == 0 {
		return rows
	}
	var out []diff.Pair
	for _, q := range rows {
		switch {
		case q.New == 0 && taken[q.Old]:
			continue
		case q.Old == 0 && paired[q.New] > 0:
			out = append(out, diff.Pair{Old: paired[q.New], New: q.New})
			continue
		}
		out = append(out, q)
	}
	return out
}

// boolCalls finds TRUE() and FALSE(), which LibreOffice writes for every
// TRUE and FALSE typed in a formula (Excel reads them as the same).
var boolCalls = regexp.MustCompile(`(^|[^` + formula.NameChars + `])(TRUE|FALSE)\(\)`)

// quotedSheet finds a sheet's name in quotes it needs not (LibreOffice
// writes 'Data'!B2 as Data!B2); bareSheet tells a name that needs none: not
// one that reads as a cell or a row and column.
var (
	quotedSheet = regexp.MustCompile(`'([A-Za-z_\x{80}-\x{10FFFF}][` + formula.NameChars + `]*)'!`)
	cellLike    = regexp.MustCompile(`^(?i)([A-Z]{1,3}[0-9]+|R[0-9]*C[0-9]*|R[0-9]*|C[0-9]*|TRUE|FALSE)$`)
)

// boolTyped tells whether a cell holds TRUE or FALSE typed in and another a
// formula that is that value alone (=TRUE(), as LibreOffice writes typed
// booleans).
func boolTyped(v, f *grid.Cell) bool {
	if v == nil || f == nil || v.Formula != "" || v.Kind != grid.Bool || f.Formula == "" {
		return false
	}
	return folded(f.Formula) == map[bool]string{true: "TRUE", false: "FALSE"}[v.Bool]
}

// folded is a formula as Excel compares it: letters outside text in double
// quotes in one case (function names, references, sheet names), and TRUE()
// and FALSE() as TRUE and FALSE.
func folded(f string) string {
	if !strings.ContainsAny(f, `"'`) && !strings.Contains(f, "()") {
		return strings.ToUpper(f)
	}
	var b, seg strings.Builder // seg is a stretch outside quotes
	flush := func() {
		t := boolCalls.ReplaceAllString(seg.String(), "${1}${2}")
		if strings.Contains(t, "'") {
			t = quotedSheet.ReplaceAllStringFunc(t, func(m string) string {
				if name := m[1 : len(m)-2]; !cellLike.MatchString(name) {
					return name + "!"
				}
				return m
			})
		}
		b.WriteString(t)
		seg.Reset()
	}
	in := false
	for _, r := range f {
		switch {
		case r == '"':
			if !in {
				flush()
			}
			in = !in
			b.WriteRune(r)
		case in:
			b.WriteRune(r)
		default:
			seg.WriteRune([]rune(strings.ToUpper(string(r)))[0])
		}
	}
	flush()
	return b.String()
}

// spillOnly tells whether a row (of a sheet that uses u) holds, apart from
// empty cells, nothing but the cells of array formulas' results (not the
// formulas themselves): a row a result grew into or shrank out of.
func (r *report) spillOnly(s *grid.Sheet, u grid.Range, row int) bool {
	n := 0
	for c := u.C1; c <= min(u.C2, s.RowLen(row)); c++ {
		cell := s.At(row, c)
		if cell == nil || cell.IsEmpty() {
			continue
		}
		if cell.Formula != "" {
			return false
		}
		if _, _, ok := r.arrays.anchor(s, row, c); !ok {
			return false
		}
		n++
	}
	return n > 0
}

// rowEmpty tells whether a row of a sheet that uses u holds nothing.
func rowEmpty(s *grid.Sheet, u grid.Range, row int) bool {
	if row < u.R1 || row > u.R2 {
		return true
	}
	for c := u.C1; c <= min(u.C2, s.RowLen(row)); c++ {
		if cell := s.At(row, c); cell != nil && !cell.IsEmpty() {
			return false
		}
	}
	return true
}

// pairSpilled pairs, in place, the rows added or removed that hold only an
// array formula's results where the other version has nothing: a result
// that grew or shrank at the bottom of a sheet, not rows added or removed.
func (r *report) pairSpilled(sa, sb *grid.Sheet, rows []diff.Pair) []diff.Pair {
	if len(sa.Spills)+len(sa.Arrays)+len(sb.Spills)+len(sb.Arrays) == 0 {
		return rows // nothing spills: Used scans a sheet, so not for each row
	}
	ua, ub := sa.Used(), sb.Used()
	oldTaken, newTaken := map[int]bool{}, map[int]bool{}
	for _, q := range rows {
		if q.Old > 0 {
			oldTaken[q.Old] = true
		}
		if q.New > 0 {
			newTaken[q.New] = true
		}
	}
	out := make([]diff.Pair, 0, len(rows))
	for _, q := range rows {
		switch {
		case q.New == 0 && !newTaken[q.Old] && rowEmpty(sb, ub, q.Old) && r.spillOnly(sa, ua, q.Old):
			newTaken[q.Old] = true
			q.New = q.Old
		case q.Old == 0 && !oldTaken[q.New] && rowEmpty(sa, ua, q.New) && r.spillOnly(sb, ub, q.New):
			oldTaken[q.New] = true
			q.Old = q.New
		}
		out = append(out, q)
	}
	return out
}

// resultPair is an array formula in both versions whose result spans
// several cells in either: its formula's cell before and now, and the
// larger of the results' extents.
type resultPair struct {
	ra, ca, rb, cb int
	rows, cols     int
}

// multi gives a sheet's array formulas' results over several cells, by
// their formula's cell.
func multi(s *grid.Sheet) map[[2]int]grid.Range {
	out := map[[2]int]grid.Range{}
	for _, rg := range append(append([]grid.Range{}, s.Spills...), s.Arrays...) {
		if rg.Rows()*rg.Cols() > 1 {
			k := [2]int{rg.R1, rg.C1}
			if o, ok := out[k]; !ok || rg.Rows()*rg.Cols() > o.Rows()*o.Cols() {
				out[k] = rg
			}
		}
	}
	return out
}

// results pairs a sheet's array formulas over several cells by their
// formula's cell (paired as its row and column are), so their results
// compare cell by cell from there: a FILTER that lost a row, a SORT sorted
// again, rows inserted or deleted through a SEQUENCE. It gives the pairs,
// and the cells of the results they compare, before and now.
func (r *report) results(j *job, m *lineMap) ([]resultPair, map[[2]int]bool, map[[2]int]bool) {
	ma, mb := multi(j.sa), multi(j.sb)
	if len(ma)+len(mb) == 0 {
		return nil, nil, nil
	}
	formulaAt := func(s *grid.Sheet, row, col int) bool {
		c := s.At(row, col)
		return c != nil && c.Formula != ""
	}
	// Each new cell's old one, for the formulas only the new version
	// spills (the lines' maps the other way, made once).
	var colInv, rowInv map[int]int
	blockInv := map[int]map[int]int{}
	oldOf := func(row, col int) (int, int) {
		if colInv == nil {
			colInv, rowInv = map[int]int{}, map[int]int{}
			for o, n := range m.col {
				colInv[n] = o
			}
			for o, n := range m.row {
				rowInv[n] = o
			}
		}
		oc := colInv[col]
		if oc == 0 {
			return 0, 0
		}
		inv := rowInv
		if b := m.block(oc); b != nil {
			if inv = blockInv[b.c1]; inv == nil {
				inv = map[int]int{}
				for o, n := range b.row {
					inv[n] = o
				}
				blockInv[b.c1] = inv
			}
		}
		return inv[row], oc
	}
	var out []resultPair
	seen := map[[2]int]bool{} // new cells
	add := func(ra, ca, rb, cb int) {
		if seen[[2]int{rb, cb}] || !formulaAt(j.sa, ra, ca) || !formulaAt(j.sb, rb, cb) {
			return
		}
		seen[[2]int{rb, cb}] = true
		p := resultPair{ra: ra, ca: ca, rb: rb, cb: cb, rows: 1, cols: 1}
		if rg, ok := ma[[2]int{ra, ca}]; ok {
			p.rows, p.cols = max(p.rows, rg.Rows()), max(p.cols, rg.Cols())
		}
		if rg, ok := mb[[2]int{rb, cb}]; ok {
			p.rows, p.cols = max(p.rows, rg.Rows()), max(p.cols, rg.Cols())
		}
		out = append(out, p)
	}
	for k := range ma {
		if rb, cb := m.rowOf(k[0], k[1]), m.col[k[1]]; rb > 0 && cb > 0 {
			add(k[0], k[1], rb, cb)
		}
	}
	for k := range mb {
		if !seen[k] {
			if ra, ca := oldOf(k[0], k[1]); ra > 0 {
				add(ra, ca, k[0], k[1])
			}
		}
	}
	sort.Slice(out, func(x, y int) bool {
		if out[x].rb != out[y].rb {
			return out[x].rb < out[y].rb
		}
		return out[x].cb < out[y].cb
	})
	oldIn, newIn := map[[2]int]bool{}, map[[2]int]bool{}
	for _, p := range out {
		for dr := 0; dr < p.rows; dr++ {
			for dc := 0; dc < p.cols; dc++ {
				if dr > 0 || dc > 0 {
					oldIn[[2]int{p.ra + dr, p.ca + dc}] = true
					newIn[[2]int{p.rb + dr, p.cb + dc}] = true
				}
			}
		}
	}
	return out, oldIn, newIn
}

// empty tells whether a cell holds nothing.
func empty(s *grid.Sheet, row, col int) bool {
	c := s.At(row, col)
	return c == nil || c.IsEmpty()
}

// pasted pairs again rows cut and pasted where nothing was (sheets move,
// Excel's cut and paste): a run of rows that pairs in order elsewhere,
// leaving nothing where it was and finding nothing where it went, while the
// rows around it stayed (a total reading it, its formula rewritten to follow
// it). Pairing rows as they align, such a sheet has rows added where the run
// was and removed where the total was. The run pairs as it moved, every
// other row in place, when each row paired otherwise than before holds what
// it held, its formulas as Excel rewrites them for the move; it gives the
// rows, and records the run in j.
func (r *report) pasted(j *job, rows []diff.Pair) []diff.Pair {
	sa, sb := j.sa, j.sb
	added := false
	for _, q := range rows {
		added = added || q.Old == 0 || q.New == 0
	}
	if !added {
		return rows
	}
	// The one run of rows with something in them paired in order elsewhere.
	ua, ub := sa.Used(), sb.Used()
	var paired []diff.Pair
	for _, q := range rows {
		if q.Old > 0 && q.New > 0 && q.Old != q.New && !rowEmpty(sa, ua, q.Old) {
			paired = append(paired, q)
		}
	}
	if len(paired) == 0 {
		return rows
	}
	sort.Slice(paired, func(x, y int) bool { return paired[x].Old < paired[y].Old })
	o1, d := paired[0].Old, paired[0].New-paired[0].Old
	for k, q := range paired {
		if q.Old != o1+k || q.New-q.Old != d {
			return rows // more than one run
		}
	}
	o2 := o1 + len(paired) - 1
	inSrc := func(row int) bool { return row >= o1 && row <= o2 }
	inDst := func(row int) bool { return row >= o1+d && row <= o2+d }
	// The columns it spans, and where it was and went empty there.
	c1, c2 := 0, 0
	for row := o1; row <= o2; row++ {
		for c := ua.C1; c <= min(ua.C2, sa.RowLen(row)); c++ {
			if !empty(sa, row, c) {
				if c1 == 0 || c < c1 {
					c1 = c
				}
				c2 = max(c2, c)
			}
		}
	}
	cols := func(s *grid.Sheet, row int) bool {
		for c := c1; c <= min(c2, s.RowLen(row)); c++ {
			if !empty(s, row, c) {
				return false
			}
		}
		return true
	}
	var vacated, filled []int // new rows it left, old rows it took
	for row := o1; row <= o2; row++ {
		if !inDst(row) {
			if !cols(sb, row) {
				return rows
			}
			vacated = append(vacated, row)
		}
		if !inSrc(row + d) {
			if !cols(sa, row+d) {
				return rows
			}
			filled = append(filled, row+d)
		}
	}
	// Every other row in place; the rows it left and took pair, empty.
	was := make(map[int]int, len(rows)) // old row → new, as aligned
	for _, q := range rows {
		if q.Old > 0 {
			was[q.Old] = q.New
		}
	}
	move := formula.Move{From: sb.Name, Src: grid.Range{R1: o1, C1: c1, R2: o2, C2: c2}, To: sb.Name, DR: d}
	n := max(ua.R2, ub.R2, o2+d)
	out := make([]diff.Pair, 0, n)
	other := map[int]int{}
	for k, row := range filled {
		other[row] = vacated[k]
	}
	// A row with something in it that it passed, which stayed: else rows
	// added or removed above it moved it, as aligned.
	stayed := false
	for row := min(o1, o1+d); row <= max(o2, o2+d) && !stayed; row++ {
		stayed = !inSrc(row) && !rowEmpty(sa, ua, row)
	}
	if !stayed {
		return rows
	}
	for row := 1; row <= n; row++ {
		q := diff.Pair{Old: row, New: row}
		switch {
		case inSrc(row):
			q.New = row + d
		case other[row] > 0:
			q.New = other[row]
		}
		if was[row] != q.New && !r.holds(sa, q.Old, sb, q.New, j.held(), move) {
			return rows
		}
		out = append(out, q)
	}
	sort.Slice(out, func(x, y int) bool { return out[x].New < out[y].New })
	j.pasted = []diff.Moved{{From: o1, To: o1 + d, Rows: o2 - o1 + 1}}
	j.cut = []formula.Move{move}
	if c1 > max(ua.C1, ub.C1, 1) || c2 < max(ua.C2, ub.C2) {
		j.pasteC1, j.pasteC2 = c1, c2 // the columns of the rows, not whole rows
	}
	return out
}

// holds tells whether a row holds what it held, its formulas as Excel
// rewrites them for a move, or as they were.
func (r *report) holds(sa *grid.Sheet, ra int, sb *grid.Sheet, rb int, cols [][2]int, m formula.Move) bool {
	for _, c := range cols {
		if !r.holdsCell(sa, ra, c[0], sb, rb, c[1], m) {
			return false
		}
	}
	return true
}

// holdsCell tells whether a cell holds what another held, a formula as
// Excel rewrites it for a move, or as it was.
func (r *report) holdsCell(sa *grid.Sheet, ra, ca int, sb *grid.Sheet, rb, cb int, m formula.Move) bool {
	x, y := sa.At(ra, ca), sb.At(rb, cb)
	xe, ye := x == nil || x.IsEmpty(), y == nil || y.IsEmpty()
	switch {
	case xe && ye:
	case xe != ye:
		return false
	case x.Formula != "" && y.Formula != "":
		// As Excel rewrites it, or as it was (openpyxl's move_range: the
		// check of its formula flags that).
		f := formula.MoveRefs(r.renamedIn(x.Formula), sb.Name, sb.Name, m)
		pa := formula.PatternKey(folded(f), rb, cb)
		pb := formula.PatternKey(folded(y.Formula), rb, cb)
		if pa != pb && folded(x.Formula) != folded(y.Formula) {
			return false
		}
	case x.Formula != "" || y.Formula != "":
		return false
	case !sameResults(value(r.A.wb, sa, ra, ca), value(r.B.wb, sb, rb, cb)):
		return false
	}
	return true
}

// cutCells finds cells cut and pasted among others that stayed (sheets move,
// Excel's cut and paste of a block beside a table, or below it): cells that
// vacated one rectangle of the sheet and filled another of the same size,
// each holding what it held, formulas as Excel rewrites them for the move,
// while the cells around stayed where they were (a few may have changed).
// Pairing rows as they align, such a sheet has cells emptied where the block
// was and rows added where it went, or the rows of the block taken for a
// sort. It records the block in j, and pairs the rows and columns as they
// are numbered.
func (r *report) cutCells(j *job) bool {
	sa, sb := j.sa, j.sb
	ua, ub := sa.Used(), sb.Used()
	if ua.R2 == 0 || ub.R2 == 0 {
		return false
	}
	// The cells that went empty, and those that were filled.
	var src, dst grid.Range
	grow := func(rg *grid.Range, row, col int) {
		if rg.R1 == 0 {
			*rg = grid.Range{R1: row, C1: col, R2: row, C2: col}
			return
		}
		rg.R1, rg.C1, rg.R2, rg.C2 = min(rg.R1, row), min(rg.C1, col), max(rg.R2, row), max(rg.C2, col)
	}
	sa.Each(ua, func(row, col int, _ *grid.Cell) {
		if empty(sb, row, col) {
			grow(&src, row, col)
		}
	})
	sb.Each(ub, func(row, col int, _ *grid.Cell) {
		if empty(sa, row, col) {
			grow(&dst, row, col)
		}
	})
	if src.R1 == 0 || dst.R1 == 0 || src.Rows() != dst.Rows() || src.Cols() != dst.Cols() {
		return false
	}
	dr, dc := dst.R1-src.R1, dst.C1-src.C1
	if src.R1 <= dst.R2 && dst.R1 <= src.R2 && src.C1 <= dst.C2 && dst.C1 <= src.C2 {
		return false // the two overlap: not told from cells changed
	}
	move := formula.Move{From: sb.Name, Src: src, To: sb.Name, DR: dr, DC: dc}
	for row := src.R1; row <= src.R2; row++ {
		for col := src.C1; col <= src.C2; col++ {
			if !empty(sb, row, col) || !empty(sa, row+dr, col+dc) || !r.holdsCell(sa, row, col, sb, row+dr, col+dc, move) {
				return false
			}
		}
	}
	// The cells around stayed: a sort moves the cells of many rows, and a
	// few others changed is a block cut among edits.
	others := 0
	changed := map[[2]int]bool{} // where they are
	sa.Each(ua, func(row, col int, x *grid.Cell) {
		if others > cutOthers || src.Contains(row, col) || dst.Contains(row, col) {
			return
		}
		if _, _, ok := r.arrays.anchor(sa, row, col); ok {
			return // part of an array formula's result: computed, and moved with what it reads
		}
		y := sb.At(row, col)
		if y == nil || y.IsEmpty() {
			others = cutOthers + 1
			return
		}
		same := x.Formula == y.Formula && (x.Formula != "" || x.Kind == y.Kind && x.Num == y.Num && x.Text == y.Text && x.Bool == y.Bool)
		if !same && x.Formula != "" && y.Formula != "" {
			f := formula.MoveRefs(r.renamedIn(x.Formula), sb.Name, sb.Name, move)
			same = folded(f) == folded(y.Formula)
		}
		if !same {
			others++
			changed[[2]int{row, col}] = true
		}
	})
	if others > cutOthers {
		return false
	}
	// Straight down or up, a cut leaves the other cells of the rows it left and
	// went to, and of its columns, as they were; a sort of some columns that
	// carried a blank cell does not (the rows the blank left and went to hold
	// other labels, and the column's cells between them are others).
	if dc == 0 {
		for at := range changed {
			if at[0] >= src.R1 && at[0] <= src.R2 || at[0] >= dst.R1 && at[0] <= dst.R2 || at[1] >= src.C1 && at[1] <= src.C2 {
				return false
			}
		}
	}
	// Moved straight down or up with nothing else in the rows it spans or
	// below (or straight across, in the columns): that is as well rows (or
	// columns) added or removed above it, which move all there is.
	if dc == 0 || dr == 0 {
		lo := map[bool]int{true: min(src.R1, dst.R1), false: min(src.C1, dst.C1)}[dc == 0]
		beyond := func(s *grid.Sheet, u grid.Range, block grid.Range) bool {
			found := false
			s.Each(u, func(row, col int, _ *grid.Cell) {
				if found || block.Contains(row, col) {
					return
				}
				found = dc == 0 && row >= lo || dc != 0 && col >= lo
			})
			return found
		}
		if !beyond(sa, ua, src) && !beyond(sb, ub, dst) {
			return false
		}
	}
	n := max(ua.R2, ub.R2)
	j.rows = make([]diff.Pair, 0, n)
	for row := 1; row <= n; row++ {
		j.rows = append(j.rows, diff.Pair{Old: row, New: row})
	}
	j.cols, j.colsAdded, j.colsRemoved, j.moved, j.blocks, j.heldCols = nil, nil, nil, nil, nil, nil
	j.colsMoved, j.crowded = nil, false
	for col := 1; col <= max(ua.C2, ub.C2); col++ {
		j.cols = append(j.cols, [2]int{col, col})
	}
	j.pasted = []diff.Moved{{From: src.R1, To: dst.R1, Rows: src.Rows()}}
	if dc != 0 || src.C1 > min(ua.C1, ub.C1) || src.C2 < max(ua.C2, ub.C2) {
		j.pasteC1, j.pasteC2, j.pasteDC = dst.C1, dst.C2, dc // the cells, not whole rows
	}
	j.cut = []formula.Move{move}
	j.cells = &cellCut{src: src, dst: dst, dr: dr, dc: dc}
	return true
}

// cutOthers is how many cells beside a block cut and pasted may have changed
// (edits made with it) for it still to be the block that moved.
const cutOthers = 5

// cellCut is a block of cells cut and pasted among others that stayed (the
// cells compare through it, not as the rows pair): where it was and went, and
// how far.
type cellCut struct {
	src, dst grid.Range // as numbered before and now
	dr, dc   int
}

// runs joins line numbers into runs.
func runs(lines []int) [][2]int {
	sort.Ints(lines)
	var out [][2]int
	for _, n := range lines {
		if k := len(out) - 1; k >= 0 && out[k][1] == n-1 {
			out[k][1] = n
			continue
		}
		out = append(out, [2]int{n, n})
	}
	return out
}

// job is a sheet in both versions, paired: what compare works through.
type job struct {
	sa, sb *grid.Sheet
	// rows pair the sheet's rows; cols are the columns compared through
	// them (those of blocks aside).
	rows                                           []diff.Pair
	cols                                           [][2]int
	rowsAdded, rowsRemoved, colsAdded, colsRemoved []int
	// colsMoved are the columns that moved among the others; crowded is
	// diff.SheetPair's.
	colsMoved []diff.ColsMoved
	crowded   bool
	// typed are the rows (as numbered now) whose cells were typed in where
	// a row was removed: no row added, their cells changed from empty;
	// typedOld the rows removed (as numbered before) whose places they took.
	// cleared are the last rows removed with none added or typed in (as
	// numbered before): taken as removed, though cells cleared where they were
	// look the same.
	typed, typedOld, cleared []int
	// replaced is an Excel table's last row (as numbered before) whose every
	// value is another or gone: cleared and typed over, or deleted and a new one
	// typed below the table, which took it in. The files are the same, and
	// the formulas gone with the old record are no slip in a column of them.
	replaced int
	// blanked is the row removed that a sort left cleared where it is (see
	// clearedSorted): the old row, and the new one it was cleared in. It is
	// outside rows, which the rows moved are told from, and compared with them.
	// clearedAt are the rows added (as numbered now) that cleared stands for the
	// place of: a blank row among the rows kept.
	blanked   []diff.Pair
	clearedAt []int
	moved     []diff.Moved
	blocks    []blockJob
	// pasted is rows cut and pasted where nothing was (sheets move, Excel's
	// cut and paste), the rows around them where they were: the run, the
	// columns it spans (0 for whole rows), and the move as formulas follow
	// it (on the sheet as now named).
	pasted           []diff.Moved
	pasteC1, pasteC2 int
	// pasteDC is how many columns right the cells went (negative: left), and
	// cells the block, when it is cells cut and pasted among others that
	// stayed rather than rows.
	pasteDC int
	cells   *cellCut
	cut     []formula.Move
	// heldCols are the columns of cols that hold a cell on either side, as
	// worked out for heldOf of them (held).
	heldCols [][2]int
	heldOf   int
}

// blockJob is columns whose rows a sort moved on its own (diff.Block): its
// column pairs, how its rows pair, the rows moved, and the new columns it
// spans.
type blockJob struct {
	cols   [][2]int
	rows   []diff.Pair
	moved  []diff.Moved
	c1, c2 int
}

// held gives the columns compared that hold a cell on either side (see
// diff.Columns): the cells of the others are empty on both.
func (j *job) held() [][2]int {
	if j.heldCols == nil || j.heldOf != len(j.cols) { // cols set again (cutCells) clears it
		ha, hb := diff.Columns(j.sa), diff.Columns(j.sb)
		j.heldCols = [][2]int{}
		for _, c := range j.cols {
			if ha[c[0]] || hb[c[1]] {
				j.heldCols = append(j.heldCols, c)
			}
		}
		j.heldOf = len(j.cols)
	}
	return j.heldCols
}

// lineCount counts the lines a job has added and removed.
func (j *job) lineCount() int {
	return len(j.rowsAdded) + len(j.rowsRemoved) + len(j.colsAdded) + len(j.colsRemoved)
}

// rowBlank tells whether a row of a sheet holds nothing in some columns
// (pick: which of each pair).
func rowBlank(s *grid.Sheet, row int, cols [][2]int, pick int) bool {
	for _, c := range cols {
		if cell := s.At(row, c[pick]); cell != nil && !cell.IsEmpty() {
			return false
		}
	}
	return true
}

// prepare works out a sheet's job from its alignment: rows replaced and
// rows a sort moved and changed paired, the lines added and removed.
func (r *report) prepare(p diff.SheetPair) *job {
	sa, sb := p.Old, p.New
	j := &job{sa: sa, sb: sb, colsMoved: p.ColsMoved, crowded: p.Crowded}
	inBlock := map[int]bool{}
	for _, b := range p.Blocks {
		for _, c := range b.Cols {
			inBlock[c.Old] = true
		}
	}
	for _, c := range p.Cols {
		switch {
		case c.Old == 0:
			j.colsAdded = append(j.colsAdded, c.New)
		case c.New == 0:
			j.colsRemoved = append(j.colsRemoved, c.Old)
		case !inBlock[c.Old]:
			j.cols = append(j.cols, [2]int{c.Old, c.New})
		}
	}
	sort.Slice(j.cols, func(x, y int) bool { return j.cols[x][1] < j.cols[y][1] }) // those that moved come last
	// A row removed and a row added in the same place at the end are the row
	// removed and cells typed in where it was, when the new row holds none of
	// what the old one did and the old one held a cell it does not (a row
	// deleted, then a cell set in the row now at that index, with nothing to
	// move up into its place): one row removed and the cells typed in, not every
	// cell of the row changed. The values alike are the row's cells cleared and
	// typed over where they are, so the rows stay removed only when what reads
	// them shows it (typedRemoved; notTyped names the sheets where nothing does):
	// no count of the cells cleared stands for that, in a table of two columns
	// there is one.
	typed, typedFrom := map[int]bool{}, map[int]bool{}
	p.Rows = pairReplaced(p.Rows, len(p.Moved) > 0, func(o, n int, last bool) bool {
		if !last || len(p.Blocks) > 0 {
			return false
		}
		if r.notTyped[strings.ToLower(sa.Name)] {
			if r.typedOver(j, o, n) && slices.ContainsFunc(sb.Tables, func(t grid.NamedTable) bool { return n == t.Range.R2 && n > t.Range.R1 }) {
				j.replaced = o
			}
			return false
		}
		if r.typedOver(j, o, n) {
			typed[n], typedFrom[o] = true, true
			return true
		}
		return false
	})
	// The last rows removed, with none added or typed in beside them, are
	// rows cleared where they were when what reads them shows it
	// (typedRemoved): their cells changed, the values cleared named.
	p.Rows, j.cleared = r.pairCleared(p, j, typed, typedFrom)
	if len(p.Moved) == 0 && len(p.Blocks) == 0 {
		p.Rows = r.reseat(sa, sb, p.Rows, j.held())
	}
	if len(p.Moved) > 0 {
		// Rows sorted and changed too: alike, they moved. Of all the rows
		// paired now, those whose rank among them changed are the rows
		// moved.
		p.Rows = r.pairAlike(sa, sb, p.Rows, j.held())
		ua, ub := sa.Used(), sb.Used()
		p.Moved = diff.MovedRows(p.Rows, func(q diff.Pair) bool { return rowEmpty(sa, ua, q.Old) && rowEmpty(sb, ub, q.New) })
	} else if len(p.Blocks) == 0 {
		// Rows that swapped places, one of them changed (a sort of two rows,
		// then an edit): nothing else paired out of order, so the rows the
		// edit changed align as one removed and another added. Alike, they
		// moved, when that moves no more rows than they are: a row removed
		// and an alike one added far from it, the rows between moving up,
		// were removed and added.
		if rows := r.pairAlike(sa, sb, p.Rows, j.held()); len(rows) < len(p.Rows) {
			ua, ub := sa.Used(), sb.Used()
			moved := diff.MovedRows(rows, func(q diff.Pair) bool { return rowEmpty(sa, ua, q.Old) && rowEmpty(sb, ub, q.New) })
			n := 0
			for _, m := range moved {
				n += m.Rows
			}
			if n > 0 && n <= 2*(len(p.Rows)-len(rows)) {
				p.Rows, p.Moved = rows, moved
			}
		}
	}
	p.Rows = r.pairSpilled(sa, sb, p.Rows)
	if len(p.Blocks) == 0 && len(j.colsAdded)+len(j.colsRemoved)+len(j.colsMoved) == 0 {
		if p.Rows = r.pasted(j, p.Rows); len(j.pasted) > 0 {
			p.Moved = nil // the rows cut and pasted, not sorted
		}
	}
	if len(j.pasted) == 0 && len(p.Moved) == 0 && r.cutCells(j) {
		return j // its rows and columns pair as numbered: nothing added or removed
	}
	j.rows, j.moved = p.Rows, p.Moved
	for _, b := range p.Blocks {
		bj := blockJob{}
		for _, c := range b.Cols {
			bj.cols = append(bj.cols, [2]int{c.Old, c.New})
			if bj.c1 == 0 || c.New < bj.c1 {
				bj.c1 = c.New
			}
			bj.c2 = max(bj.c2, c.New)
		}
		bj.rows = r.pairAlike(sa, sb, pairReplaced(b.Rows, len(b.Moved) > 0, nil), bj.cols)
		bj.moved = diff.MovedRows(bj.rows, func(q diff.Pair) bool {
			return rowBlank(sa, q.Old, bj.cols, 0) && rowBlank(sb, q.New, bj.cols, 1)
		})
		j.blocks = append(j.blocks, bj)
	}
	for _, q := range j.rows {
		switch {
		case q.Old == 0 && typed[q.New]:
			j.typed = append(j.typed, q.New)
		case q.Old == 0:
			j.rowsAdded = append(j.rowsAdded, q.New)
		case q.New == 0:
			j.rowsRemoved = append(j.rowsRemoved, q.Old)
			if typedFrom[q.Old] {
				j.typedOld = append(j.typedOld, q.Old)
			}
		}
	}
	return j
}

// typedOver tells whether a new row (n) holds cells where an old one (o) held
// others, none the same: the cells typed in where the row was removed, or the
// row's cells cleared and typed over where they are (typedRemoved tells which).
func (r *report) typedOver(j *job, o, n int) bool {
	held, cleared, same := 0, 0, 0
	for _, c := range j.held() {
		x, y := alikeKey(r.A.wb, j.sa, o, c[0]), alikeKey(r.B.wb, j.sb, n, c[1])
		switch {
		case y != "":
			held++
			if x == y {
				same++
			}
		case x != "":
			cleared++
		}
	}
	return held > 0 && same == 0 && cleared >= 1
}

// pairCleared finds the last rows of a sheet removed with none kept, added or
// typed in after them (and no block beside them; a sort is clearedSorted's),
// which hold something: they are given, numbered as before, to be told removed
// or cleared where they were (typedRemoved). Where something shows they were
// cleared (toldCleared names the sheets), they are paired with the rows they
// were cleared in, numbered as they would be with them kept, and none is given.
func (r *report) pairCleared(p diff.SheetPair, j *job, typed, typedFrom map[int]bool) ([]diff.Pair, []int) {
	rows := p.Rows
	if len(p.Blocks) > 0 || r.out.ValuesOnly {
		return rows, nil
	}
	if len(p.Moved) > 0 {
		return r.clearedSorted(p, j, typed, typedFrom)
	}
	tail := len(rows)
	for tail > 0 && rows[tail-1].New == 0 && rows[tail-1].Old != 0 && !typedFrom[rows[tail-1].Old] {
		tail--
	}
	if tail == len(rows) {
		return rows, nil
	}
	// A row kept right before them numbers them as they would be (rows added
	// or typed in between would number them twice).
	kept := tail - 1
	if kept < 0 || rows[kept].Old == 0 || rows[kept].New == 0 {
		return rows, nil
	}
	var olds []int
	for _, q := range rows[tail:] {
		held := false
		for _, c := range j.held() {
			held = held || alikeKey(r.A.wb, p.Old, q.Old, c[0]) != ""
		}
		if !held {
			return rows, nil
		}
		olds = append(olds, q.Old)
	}
	if !r.toldCleared[strings.ToLower(p.Old.Name)] {
		return rows, olds
	}
	out := append([]diff.Pair{}, rows[:tail]...)
	for _, o := range olds {
		out = append(out, diff.Pair{Old: o, New: rows[kept].New + o - rows[kept].Old})
	}
	return out, nil
}

// clearedSorted is pairCleared for a sheet whose rows a sort moved: the rows
// removed are not the last, and where they would be cleared is not told by the
// rows kept around them. It tells of a single row removed that holds something
// (with no other added), when the new version has, in the span of the rows
// paired, one row that none is paired with: the blank one it was cleared in (a
// table sorted and its last record cleared, or a record cleared and the table
// sorted, the blank going last), or the one with cells typed in where it was
// removed, as prepare takes a row removed and one added in the same place at the
// end (typedOver). They are given to be told removed or cleared (typedRemoved)
// as pairCleared's are; where something shows it was cleared (toldCleared, or
// notTyped for one with cells typed in), the old row is j.blanked, outside the
// rows moved, compared with the new one, and none is given. More than one row removed, or a blank row more than one, would
// number them by a guess: they stay removed.
func (r *report) clearedSorted(p diff.SheetPair, j *job, typed, typedFrom map[int]bool) ([]diff.Pair, []int) {
	rows := p.Rows
	gone, put, lo, hi := -1, -1, 0, 0
	paired := map[int]bool{}
	for i, q := range rows {
		switch {
		case q.Old == 0:
			if put >= 0 {
				return rows, nil
			}
			put = i
		case q.New == 0:
			if gone >= 0 || typedFrom[q.Old] {
				return rows, nil
			}
			gone = i
		default:
			paired[q.New] = true
			if lo == 0 || q.New < lo {
				lo = q.New
			}
			hi = max(hi, q.New)
		}
	}
	if gone < 0 {
		return rows, nil
	}
	o, held := rows[gone].Old, false
	for _, c := range j.held() {
		held = held || alikeKey(r.A.wb, p.Old, o, c[0]) != ""
	}
	if !held {
		return rows, nil
	}
	n := 0
	if put >= 0 {
		// A row added with cells typed in; or a blank one, the row cleared in
		// among the rows kept (a total row below the table).
		if n = rows[put].New; n < lo || n > hi+1 || !r.typedOver(j, o, n) && !rowBlank(p.New, n, j.held(), 1) {
			return rows, nil
		}
	} else {
		// Among the rows paired (a total row below the table is one), or, with
		// none there, the one after them.
		var at []int
		for k := lo; k <= hi; k++ {
			if !paired[k] && rowBlank(p.New, k, j.held(), 1) {
				at = append(at, k)
			}
		}
		if len(at) == 0 && rowBlank(p.New, hi+1, j.held(), 1) {
			at = append(at, hi+1)
		}
		if len(at) != 1 {
			return rows, nil
		}
		n = at[0]
	}
	name, blank := strings.ToLower(p.Old.Name), put < 0 || rowBlank(p.New, n, j.held(), 1)
	if blank && !r.toldCleared[name] || !blank && !r.notTyped[name] {
		switch {
		case put < 0:
		case blank:
			j.clearedAt = []int{n}
		default:
			typed[n], typedFrom[o] = true, true
			return rows, nil
		}
		return rows, []int{o}
	}
	j.blanked = []diff.Pair{{Old: o, New: n}}
	var out []diff.Pair
	for i, q := range rows {
		if i != gone && i != put {
			out = append(out, q)
		}
	}
	return out, nil
}

// typedRemoved tells whether something shows that the rows prepare took as
// removed were removed (the first result) or were cleared where they are (the
// second): rows with cells typed in where they were (job.typed), or the last
// rows with nothing in their place (job.cleared). Their values alike cannot
// tell: a formula, a defined name, an Excel table or a chart's series of the
// old version that reads the sheet from the first of them down reads now as
// Excel rewrites it for their removal, or as it would with the rows kept. With nothing to show
// it (a CSV file, rows nothing reads) neither is, and the rows with cells typed
// in were not removed (their cells changed where they are, and the values
// cleared are among the changes), while the last rows with none were.
func (r *report) typedRemoved(j *job, jobs []*job) (bool, bool) {
	typedOld := append(append([]int{}, j.typedOld...), j.cleared...)
	if len(typedOld) == 0 || r.out.ValuesOnly {
		return false, false
	}
	told := r.edits
	defer r.setEdits(told)
	// The other story's edits: the rows typed over kept, the rest as told.
	kept := append([]lineEdit{}, told...)
	other := *j
	gone := map[int]bool{}
	for _, o := range typedOld {
		gone[o] = true
	}
	other.rowsRemoved, other.rowsAdded = nil, nil
	for _, o := range j.rowsRemoved {
		if !gone[o] {
			other.rowsRemoved = append(other.rowsRemoved, o)
		}
	}
	for _, n := range j.rowsAdded {
		if !slices.Contains(j.clearedAt, n) {
			other.rowsAdded = append(other.rowsAdded, n)
		}
	}
	for i := range kept {
		if kept[i].sheet == j.sb.Name {
			kept[i] = other.edit()
		}
	}
	// What may tell: each one's old text, the sheet it is on as now named (""
	// for a name), and what the new version holds in its place.
	type probe struct {
		text, home, now string
		table           bool // an Excel table's range
	}
	var probes []probe
	type movedBlock struct{ cols, rows map[int]bool }
	type placed struct {
		sb       *grid.Sheet
		row, col map[int]int
		// moved are the old rows a sort moved (of the whole rows, and of each
		// block's columns): a sort writes the formulas of the rows it moves again
		// for their new place, so what such a formula holds now tells nothing of
		// the rows removed or kept.
		moved  map[int]bool
		blocks []movedBlock
	}
	places := map[string]*placed{}
	for _, k := range jobs {
		if k == nil {
			continue
		}
		pl := &placed{sb: k.sb, row: map[int]int{}, col: map[int]int{}, moved: map[int]bool{}}
		for _, q := range k.rows {
			if q.Old > 0 && q.New > 0 {
				pl.row[q.Old] = q.New
			}
		}
		for _, c := range k.cols {
			pl.col[c[0]] = c[1]
		}
		for _, m := range k.moved {
			for i := 0; i < m.Rows; i++ {
				pl.moved[m.From+i] = true
			}
		}
		for _, b := range k.blocks {
			mb := movedBlock{cols: map[int]bool{}, rows: map[int]bool{}}
			for _, c := range b.cols {
				mb.cols[c[0]] = true
			}
			for _, m := range b.moved {
				for i := 0; i < m.Rows; i++ {
					mb.rows[m.From+i] = true
				}
			}
			pl.blocks = append(pl.blocks, mb)
		}
		places[strings.ToLower(k.sa.Name)] = pl
	}
	sorted := func(pl *placed, row, col int) bool {
		if pl.moved[row] {
			return true
		}
		for _, b := range pl.blocks {
			if b.cols[col] && b.rows[row] {
				return true
			}
		}
		return false
	}
	lo := slices.Min(typedOld)
	for at := range r.tracerA().Touching(j.sa.Name, [][2]int{{lo, grid.MaxRows}}, false) {
		pl := places[strings.ToLower(at.Sheet)]
		if pl == nil || sorted(pl, at.Row, at.Col) {
			continue
		}
		c, d := r.A.wb.Sheet(at.Sheet).At(at.Row, at.Col), pl.sb.At(pl.row[at.Row], pl.col[at.Col])
		if c != nil && c.Formula != "" && d != nil && d.Formula != "" {
			probes = append(probes, probe{text: c.Formula, home: pl.sb.Name, now: d.Formula})
		}
	}
	names := map[string]string{}
	for _, n := range r.B.wb.Names {
		names[strings.ToLower(n.Scope+"!"+n.Name)] = n.Ref
	}
	for _, n := range r.A.wb.Names {
		if now, ok := names[strings.ToLower(r.renamed[strings.ToLower(n.Scope)]+"!"+n.Name)]; ok {
			probes = append(probes, probe{text: n.Ref, now: now})
		}
	}
	for _, f := range r.fa {
		if f.Kind != xlsx.FeatureTable {
			continue
		}
		name := strings.ToLower(f.What)
		if to, ok := r.tables[name]; ok {
			name = strings.ToLower(to)
		}
		for _, g := range r.fb {
			if g.Kind == xlsx.FeatureTable && strings.ToLower(g.What) == name {
				probes = append(probes, probe{f.Where, r.renamed[strings.ToLower(f.Sheet)], g.Where, true})
			}
		}
	}
	// A chart's series: the charts of each version on a sheet (as now named),
	// of a type and with as many series, paired in their order; where there
	// are not as many of them in both, which is which cannot be told.
	type chartKey struct {
		sheet, typ string
		cs         bool
		n          int
	}
	charts := map[chartKey][2][]xlsx.Feature{}
	for v, fs := range [][]xlsx.Feature{r.fa, r.fb} {
		for _, f := range fs {
			if f.Kind != xlsx.FeatureChart || len(f.Series) == 0 {
				continue
			}
			on := f.Sheet
			if to, ok := r.renamed[strings.ToLower(f.Sheet)]; v == 0 && ok {
				if on = to; to == "" {
					continue // its sheet was removed
				}
			}
			k := chartKey{strings.ToLower(on), f.Type, f.Chartsheet, len(f.Series)}
			both := charts[k]
			both[v] = append(both[v], f)
			charts[k] = both
		}
	}
	for k, both := range charts {
		if len(both[0]) != len(both[1]) {
			continue
		}
		home := both[1][0].Sheet
		if k.cs {
			home = "" // a chart sheet has no cells: its series name their sheet
		}
		for i, f := range both[0] {
			for s, ref := range f.Series {
				probes = append(probes, probe{text: ref, home: home, now: both[1][i].Series[s]})
			}
		}
	}
	rewrite := func(p probe) string { return folded(r.shifted(r.renamedIn(p.text), p.home, false, "")) }
	ifRemoved := make([]string, len(probes))
	for i, p := range probes {
		ifRemoved[i] = rewrite(p)
	}
	r.setEdits(kept)
	shown := 0
	for i, p := range probes {
		ifKept := rewrite(p)
		if ifKept == ifRemoved[i] {
			continue // the rows' removal does not move it
		}
		switch folded(p.now) {
		case ifRemoved[i]:
			shown++
		case ifKept:
			// An Excel table takes back a row typed right below it, and what
			// reads all of a column of it follows: as they were before, they
			// tell neither story.
			if len(j.typed) > 0 && (p.table && r.tookIn(j, p.now) || r.regrown(ifRemoved[i], p.now, p.home)) {
				continue
			}
			return false, true
		}
	}
	return shown > 0, false
}

// tookIn tells whether an Excel table's range (as now) ends in the rows of a
// job with cells typed in where others were removed: typed right below it, they
// are taken in.
func (r *report) tookIn(j *job, where string) bool {
	rg, err := grid.ParseRange(strings.ReplaceAll(where, "$", ""))
	return err == nil && rg.R1 < slices.Min(j.typed) && slices.Contains(j.typed, rg.R2)
}

// edit gives the lines a job added and removed, with the span of the rows
// a sort moved.
func (j *job) edit() lineEdit {
	var spanOld, spanNew [2]int
	for _, m := range j.moved {
		spanOld, spanNew = widen(spanOld, m.From, m.From+m.Rows-1), widen(spanNew, m.To, m.To+m.Rows-1)
	}
	for _, b := range j.blocks {
		for _, m := range b.moved {
			spanOld, spanNew = widen(spanOld, m.From, m.From+m.Rows-1), widen(spanNew, m.To, m.To+m.Rows-1)
		}
	}
	spanOld, spanNew = spanWith(spanOld, j.rowsRemoved), spanWith(spanNew, j.rowsAdded)
	return lineEdit{sheet: j.sb.Name, rowsRemoved: runs(j.rowsRemoved), rowsAdded: runs(j.rowsAdded),
		colsRemoved: runs(j.colsRemoved), colsAdded: runs(j.colsAdded), colsMoved: j.columnMoves(), movedOld: spanOld, movedNew: spanNew, cut: j.cut}
}

// columnMoves gives the columns that moved as steps, each a column taken out
// and put in elsewhere, numbered as they stand then: after the columns removed
// went, before those added came.
func (j *job) columnMoves() [][2]int {
	if len(j.colsMoved) == 0 {
		return nil
	}
	var pairs [][2]int
	pairs = append(pairs, j.cols...)
	for _, b := range j.blocks {
		pairs = append(pairs, b.cols...)
	}
	sort.Slice(pairs, func(x, y int) bool { return pairs[x][1] < pairs[y][1] })
	order := make([]int, len(pairs)) // the old columns, as they stand
	for i, p := range pairs {
		order[i] = p[0]
	}
	sort.Ints(order)
	moved := map[int]bool{}
	for _, m := range j.colsMoved {
		for k := 0; k < m.Cols; k++ {
			moved[m.From+k] = true
		}
	}
	var steps [][2]int
	for i, p := range pairs {
		if !moved[p[0]] {
			continue
		}
		// Next to the column on its left, which is in its place by now.
		from := slices.Index(order, p[0])
		order = slices.Delete(order, from, from+1)
		to := 0
		if i > 0 {
			to = slices.Index(order, pairs[i-1][0]) + 1
		}
		order = slices.Insert(order, to, p[0])
		if from != to {
			steps = append(steps, [2]int{from + 1, to + 1})
		}
	}
	return steps
}

// movedRange names rows that moved: whole rows, or the columns c1..c2 of
// them (c1 0 for whole rows).
func movedRange(sheet string, from, to, c1, c2 int) string {
	if c1 == 0 {
		return lineRange(sheet, from, to, false)
	}
	return grid.QuoteSheet(sheet) + "!" + grid.Range{R1: from, C1: c1, R2: to, C2: c2}.String()
}

// record reports a job's structure (rows and columns added, removed or
// moved) and adds it to the causes, giving what it removed.
func (r *report) record(j *job) []removal {
	A, out := r.A, r.out
	sa, sb := j.sa, j.sb
	var removals []removal
	removalOf := func(removed []int, byCol bool) removal {
		g := removal{sheet: sa.Name, cols: byCol, runs: runs(removed)}
		for _, run := range g.runs {
			g.labels = append(g.labels, lineRange(sa.Name, run[0], run[1], byCol)+" in "+A.path)
		}
		return g
	}
	alone := j.aloneInBlocks()
	eachRow, eachCol := r.onlyOne(j, alone)
	for _, run := range runs(j.rowsAdded) {
		w := lineRange(sb.Name, run[0], run[1], false)
		out.Structure = append(out.Structure, structureEntry{map[bool]string{true: "row added", false: "rows added"}[run[0] == run[1]], w, linesHeld(r.B.wb, sb, run[0], run[1], false, eachRow)})
		r.added(sb.Name, grid.Range{R1: run[0], C1: 1, R2: run[1], C2: grid.MaxCols}, "rows added: "+w, false)
	}
	for _, run := range runs(j.rowsRemoved) {
		out.Structure = append(out.Structure, structureEntry{map[bool]string{true: "row removed", false: "rows removed"}[run[0] == run[1]], lineRange(sa.Name, run[0], run[1], false) + " in " + A.path, linesHeld(A.wb, sa, run[0], run[1], false, eachRow)})
	}
	for _, run := range runs(j.colsAdded) {
		w := lineRange(sb.Name, run[0], run[1], true)
		out.Structure = append(out.Structure, structureEntry{map[bool]string{true: "column added", false: "columns added"}[run[0] == run[1]], w, linesHeld(r.B.wb, sb, run[0], run[1], true, eachCol)})
		r.added(sb.Name, grid.Range{R1: 1, C1: run[0], R2: grid.MaxRows, C2: run[1]}, "columns added: "+w, true)
	}
	for _, run := range runs(j.colsRemoved) {
		out.Structure = append(out.Structure, structureEntry{map[bool]string{true: "column removed", false: "columns removed"}[run[0] == run[1]], lineRange(sa.Name, run[0], run[1], true) + " in " + A.path, linesHeld(A.wb, sa, run[0], run[1], true, eachCol)})
	}
	for _, m := range j.colsMoved {
		w := lineRange(sb.Name, m.To, m.To+m.Cols-1, true)
		_, was, _ := strings.Cut(lineRange("X", m.From, m.From+m.Cols-1, true), "!")
		out.Structure = append(out.Structure, structureEntry{Change: map[bool]string{true: "column moved", false: "columns moved"}[m.Cols == 1], Where: w + ", was " + was + " in " + A.path})
		// What reads the columns between by their place reads others now.
		r.structural(sb.Name, grid.Range{R1: 1, C1: min(m.From, m.To), R2: grid.MaxRows, C2: min(max(m.From, m.To)+m.Cols-1, grid.MaxCols)}, "columns moved: "+w+" (was "+was+")")
	}
	r.blockRows(j, alone)
	if len(j.rowsRemoved) > 0 {
		removals = append(removals, removalOf(j.rowsRemoved, false))
	}
	if len(j.colsRemoved) > 0 {
		removals = append(removals, removalOf(j.colsRemoved, true))
	}
	// where gives the row number now at the place an old row was at, as the
	// rows added above it and removed above it put it (the row that stood there
	// may have gone elsewhere: it is the place that counts).
	added, removed := append([]int{}, j.rowsAdded...), append([]int{}, j.rowsRemoved...)
	sort.Ints(added)
	sort.Ints(removed)
	where := func(old int) int {
		n := old - sort.SearchInts(removed, old)
		for _, a := range added {
			if a > n {
				break
			}
			n++
		}
		return n
	}
	// Rows moved, whole or in a block of columns, as causes: what reads
	// them by position, and what a sort spans (every cell there may hold
	// another row's now). A formula reading the whole span as a set (a
	// total over the rows sorted) does not follow: the rows moved among
	// themselves.
	moves := func(ms []diff.Moved, rows []diff.Pair, c1, c2, dc int, pasted bool) {
		// The spans the rows moved within, as numbered now (formulas read them
		// so): from where they were to where they went, every row between them
		// holding another's now. Rows added above or removed inside the sorted
		// rows number the old places otherwise than the old version did, so they
		// are placed by where(). Each separate run of rows moved is a span of its
		// own (two tables on a sheet sorted apart: a total over one is no total
		// over the rows between them); moves whose spans share a row are one.
		type extent struct{ lo, hi int }
		var spans []extent
		for _, m := range ms {
			spans = append(spans, extent{min(m.To, where(m.From)), max(m.To+m.Rows-1, where(m.From+m.Rows-1))})
		}
		if len(spans) == 0 {
			return
		}
		// A row paired with another number than the lines added and removed
		// give it kept its rank but was displaced by the rows that moved (a
		// sort that moved some rows and left others that shifted, beyond the
		// span of those that moved): it holds another's place now too.
		for _, q := range rows {
			if q.Old > 0 && q.New > 0 && q.New != where(q.Old) {
				spans = append(spans, extent{min(q.New, where(q.Old)), max(q.New, where(q.Old))})
			}
		}
		sort.Slice(spans, func(a, b int) bool { return spans[a].lo < spans[b].lo })
		merged := []extent{spans[0]}
		for _, sp := range spans[1:] {
			if last := &merged[len(merged)-1]; sp.lo <= last.hi {
				last.hi = max(last.hi, sp.hi)
			} else {
				merged = append(merged, sp)
			}
		}
		ranged := func(sp extent) grid.Range {
			return grid.Range{R1: sp.lo, C1: max(min(c1, c1-dc), 1), R2: sp.hi, C2: map[bool]int{true: grid.MaxCols, false: max(c2, c2-dc)}[c1 == 0]}
		}
		// spanOf gives the span of the run of rows moved that holds a row (as now
		// numbered).
		spanOf := func(row int) grid.Range {
			i := sort.Search(len(merged), func(i int) bool { return merged[i].hi >= row })
			if i < len(merged) && merged[i].lo <= row {
				return ranged(merged[i])
			}
			return grid.Range{}
		}
		carried := make([]grid.Range, 0, len(ms))
		out.MovedRows = slices.Grow(out.MovedRows, len(ms))
		r.lineSources = slices.Grow(r.lineSources, len(ms)+len(merged))
		r.lineCauses = slices.Grow(r.lineCauses, len(ms)+len(merged))
		for _, m := range ms {
			carried = append(carried, grid.Range{R1: m.To, C1: max(c1, 1), R2: m.To + m.Rows - 1, C2: map[bool]int{true: grid.MaxCols, false: c2}[c1 == 0]})
		}
		// The formulas in the rows that moved moved with them; those the span
		// takes in besides read rows that held (what moved them is told by
		// the rows they read).
		moved := func(rg, span grid.Range, label string, carried []grid.Range) {
			r.lineSources = append(r.lineSources, xlsx.Source{Sheet: sb.Name, Range: rg, Readers: true, Reordered: span, Across: dc != 0, Carried: carried})
			r.lineCauses = append(r.lineCauses, label)
		}
		cols, wasCols := "", ""
		if c1 > 0 {
			cols = grid.ColName(c1) + ":" + grid.ColName(c2)
			if dc != 0 {
				wasCols = grid.ColName(c1-dc) + ":" + grid.ColName(c2-dc)
			}
		}
		for _, m := range ms {
			out.MovedRows = append(out.MovedRows, movedRows{Sheet: sb.Name, From: m.From, To: m.To, Rows: m.Rows, Columns: cols, WasColumns: wasCols,
				c1: c1, c2: c2, wasC1: c1 - dc, wasC2: c2 - dc})
			was := ""
			if m.From != m.To || dc != 0 {
				was = " (were " + movedRange(sa.Name, m.From, m.From+m.Rows-1, c1-dc, c2-dc) + ")"
			}
			moved(grid.Range{R1: m.To, C1: max(c1, 1), R2: m.To + m.Rows - 1, C2: map[bool]int{true: grid.MaxCols, false: c2}[c1 == 0]},
				spanOf(min(m.To, where(m.From))), "rows moved: "+movedRange(sb.Name, m.To, m.To+m.Rows-1, c1, c2)+was, carried)
		}
		// A sort's span holds the rows that stayed too, whose formulas read their
		// own row: none of them follows the span. Cells cut and pasted leave
		// the rows between where they were, a total among them reading cells the
		// move emptied: only the cells that arrived are carried.
		for _, sp := range merged {
			rg := ranged(sp)
			spanCarried := []grid.Range{rg}
			if pasted {
				spanCarried = carried
			}
			moved(rg, rg, "rows moved: "+movedRange(sb.Name, sp.lo, sp.hi, min(c1, c1-dc), max(c2, c2-dc)), spanCarried)
		}
	}
	moves(j.moved, j.rows, 0, 0, 0, false)
	for _, b := range j.blocks {
		moves(b.moved, b.rows, b.c1, b.c2, 0, false)
	}
	moves(j.pasted, nil, j.pasteC1, j.pasteC2, j.pasteDC, true)
	return removals
}

// aloneRow is a row that only one version has in columns whose rows moved on their own.
type aloneRow struct {
	added  bool
	row    int
	c1, c2 int // as its version has them
}

// aloneInBlocks finds the rows that only one version has in columns whose rows moved on their
// own, where the rest of the sheet has the row in both.
func (j *job) aloneInBlocks() (out []aloneRow) {
	gone, come := map[int]bool{}, map[int]bool{}
	for _, n := range j.rowsRemoved {
		gone[n] = true
	}
	for _, n := range j.rowsAdded {
		come[n] = true
	}
	for _, b := range j.blocks {
		o1, o2 := b.cols[0][0], b.cols[0][0]
		for _, c := range b.cols {
			o1, o2 = min(o1, c[0]), max(o2, c[0])
		}
		for _, q := range b.rows {
			switch {
			case q.New == 0 && !gone[q.Old] && !rowBlank(j.sa, q.Old, b.cols, 0):
				out = append(out, aloneRow{row: q.Old, c1: o1, c2: o2})
			case q.Old == 0 && !come[q.New] && !rowBlank(j.sb, q.New, b.cols, 1):
				out = append(out, aloneRow{added: true, row: q.New, c1: b.c1, c2: b.c2})
			}
		}
	}
	return out
}

// blockRows tells of the rows aloneInBlocks finds, with what each holds.
func (r *report) blockRows(j *job, alone []aloneRow) {
	for _, a := range alone {
		w, s, change, in := r.A.wb, j.sa, "row removed", " in "+r.A.path
		if a.added {
			w, s, change, in = r.B.wb, j.sb, "row added", ""
		}
		at := movedRange(s.Name, a.row, a.row, a.c1, a.c2)
		e := structureEntry{Change: change, Where: at + in}
		if text := diff.RowText(w, s, a.row, a.c1, a.c2); text != "" {
			e.Holds = []lineHeld{{at, text}}
		}
		r.out.Structure = append(r.out.Structure, e)
	}
}

// notCompared notes what of a sheet its pairing leaves without comparison.
func (r *report) notCompared(j *job) {
	p := diff.SheetPair{Old: j.sa, New: j.sb, Crowded: j.crowded, Blocks: make([]diff.Block, len(j.blocks))}
	for _, q := range j.rows {
		if q.Old == 0 && slices.Contains(j.typed, q.New) || q.New == 0 && slices.Contains(j.typedOld, q.Old) {
			continue // compared, cell by cell
		}
		p.Rows = append(p.Rows, q)
	}
	for _, c := range j.cols {
		p.Cols = append(p.Cols, diff.Pair{Old: c[0], New: c[1]})
	}
	for _, b := range j.blocks {
		for _, c := range b.cols {
			p.Cols = append(p.Cols, diff.Pair{Old: c[0], New: c[1]})
		}
	}
	for _, c := range j.colsRemoved {
		p.Cols = append(p.Cols, diff.Pair{Old: c})
	}
	for _, c := range j.colsAdded {
		p.Cols = append(p.Cols, diff.Pair{New: c})
	}
	for _, g := range diff.NotCompared(p) {
		r.out.NotCompared = append(r.out.NotCompared, notCompared{j.sb.Name, g})
	}
}

// readsOthers tells whether a sheet's formulas name one of the sheets
// (lower-cased) other than its own.
func readsOthers(s *grid.Sheet, sheets map[string]bool) bool {
	found := false
	s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
		if found || c.Formula == "" {
			return
		}
		lf := strings.ToLower(c.Formula)
		for name := range sheets {
			if name != strings.ToLower(s.Name) && (strings.Contains(lf, name) || strings.Contains(lf, strings.ReplaceAll(name, "'", "''"))) {
				found = true
				return
			}
		}
	})
	return found
}

func (r *report) compare() {
	A, B, out := r.A, r.B, r.out
	if out.ValuesOnly && len(A.wb.Sheets) > 0 && len(B.wb.Sheets) > 0 {
		// A CSV file's one sheet is the workbook's first: it is named
		// after the file.
		switch {
		case A.csv && !B.csv:
			A.wb.Sheets[0].Name = B.wb.Sheets[0].Name
		case B.csv && !A.csv:
			B.wb.Sheets[0].Name = A.wb.Sheets[0].Name
		}
	}
	r.formulaSrc = map[xlsx.At]string{}
	var tr *xlsx.Tracer
	if !out.ValuesOnly {
		tr = r.tracerB()
	}
	al, jobs := r.align()
	var removals []removal
	for i, p := range al.Sheets {
		switch {
		case p.Old == nil:
			out.Structure = append(out.Structure, structureEntry{Change: "sheet added", Where: grid.QuoteSheet(p.New.Name)})
			if u := p.New.Used(); !u.Empty() {
				r.structural(p.New.Name, u, "sheet added: "+grid.QuoteSheet(p.New.Name))
			}
		case p.New == nil:
			out.Structure = append(out.Structure, structureEntry{Change: "sheet removed", Where: grid.QuoteSheet(p.Old.Name)})
		default:
			if p.Old.Name != p.New.Name && !out.ValuesOnly {
				out.Structure = append(out.Structure, structureEntry{Change: "sheet renamed", Where: grid.QuoteSheet(p.Old.Name) + " → " + grid.QuoteSheet(p.New.Name)})
			}
			removals = append(removals, r.record(jobs[i])...)
			r.notCompared(jobs[i])
		}
	}
	if r.te != nil {
		out.Structure = append(out.Structure, r.te.structure()...)
	}
	r.lines = map[string]*lineMap{}
	for _, j := range jobs {
		if j == nil {
			continue
		}
		m := &lineMap{replaced: j.replaced, sheet: j.sb.Name, row: map[int]int{}, col: map[int]int{}, moved: map[int]bool{}, pasted: map[int]bool{},
			pasteC1: j.pasteC1, pasteC2: j.pasteC2, pasteDC: j.pasteDC}
		if j.cells != nil {
			m.cells = j.cells.src
		}
		for _, mv := range j.moved {
			for k := 0; k < mv.Rows; k++ {
				m.moved[mv.From+k] = true
			}
		}
		for _, mv := range j.pasted {
			for k := 0; k < mv.Rows; k++ {
				m.pasted[mv.From+k] = true
			}
		}
		for _, q := range j.rows {
			if q.Old > 0 && q.New > 0 {
				m.row[q.Old] = q.New
			}
		}
		for _, q := range j.blanked {
			m.row[q.Old] = q.New
		}
		for _, c := range j.cols {
			m.col[c[0]] = c[1]
		}
		for _, b := range j.blocks {
			bm := blockMap{cols: map[int]bool{}, row: map[int]int{}, moved: map[int]bool{}, c1: b.c1, c2: b.c2}
			for _, c := range b.cols {
				bm.cols[c[0]] = true
				m.col[c[0]] = c[1]
			}
			for _, q := range b.rows {
				if q.Old > 0 && q.New > 0 {
					bm.row[q.Old] = q.New
				}
			}
			for _, mv := range b.moved {
				for k := 0; k < mv.Rows; k++ {
					bm.moved[mv.From+k] = true
				}
			}
			m.blocks = append(m.blocks, bm)
		}
		r.lines[strings.ToLower(j.sa.Name)] = m
	}
	for _, j := range jobs {
		if j == nil {
			continue
		}
		r.cur = r.lines[strings.ToLower(j.sa.Name)]
		first := len(r.candidates)
		var res []resultPair
		var oldIn, newIn map[[2]int]bool
		if !out.ValuesOnly {
			res, oldIn, newIn = r.results(j, r.cur)
		}
		// pair compares two cells paired by their rows, unless the result of
		// an array formula holds either and its formula's cell compares it.
		pair := func(ra, ca, rb, cb int) {
			if c := j.cells; c != nil && (c.src.Contains(ra, ca) || c.dst.Contains(rb, cb)) {
				return // cells cut and pasted: they compare where they went
			}
			if a, b := oldIn[[2]int{ra, ca}], newIn[[2]int{rb, cb}]; a || b {
				if a && b || a && empty(j.sb, rb, cb) || b && empty(j.sa, ra, ca) {
					return
				}
			}
			r.cell(j.sa, ra, ca, j.sb, rb, cb)
		}
		for _, q := range j.rows {
			if q.Old == 0 || q.New == 0 {
				continue
			}
			for _, c := range j.held() {
				pair(q.Old, c[0], q.New, c[1])
			}
		}
		for _, q := range j.blanked {
			for _, c := range j.held() {
				pair(q.Old, c[0], q.New, c[1])
			}
		}
		for _, b := range j.blocks {
			for _, q := range b.rows {
				if q.Old == 0 || q.New == 0 {
					continue
				}
				for _, c := range b.cols {
					pair(q.Old, c[0], q.New, c[1])
				}
			}
		}
		// The cells typed in where a row was removed come from nothing.
		if len(j.typed) > 0 {
			blank := grid.NewSheet(j.sb.Name)
			for _, row := range j.typed {
				for _, c := range j.held() {
					r.cell(blank, row, c[1], j.sb, row, c[1])
				}
			}
		}
		if c := j.cells; c != nil {
			for row := c.src.R1; row <= c.src.R2; row++ {
				for col := c.src.C1; col <= c.src.C2; col++ {
					r.cell(j.sa, row, col, j.sb, row+c.dr, col+c.dc)
				}
			}
		}
		for _, p := range res {
			for dr := 0; dr < p.rows; dr++ {
				for dc := 0; dc < p.cols; dc++ {
					if dr > 0 || dc > 0 {
						r.cell(j.sa, p.ra+dr, p.ca+dc, j.sb, p.rb+dr, p.cb+dc)
					}
				}
			}
		}
		if len(res) > 0 {
			// The results' cells among the rest, row by row.
			cs := r.candidates[first:]
			sort.SliceStable(cs, func(x, y int) bool {
				if cs[x].at.Row != cs[y].at.Row {
					return cs[x].at.Row < cs[y].at.Row
				}
				return cs[x].at.Col < cs[y].at.Col
			})
		}
	}
	if out.ValuesOnly {
		return
	}
	// The sources so far are cells changed: inputs and formulas.
	r.cells = len(r.sources)
	// Names added, changed or removed: the formulas using them follow.
	old := map[string]grid.DefinedName{}
	wasRef := map[string]string{} // as the old version has them (A has the table column edits made)
	for i, n := range A.wb.Names {
		key := strings.ToLower(r.renamed[strings.ToLower(n.Scope)] + "!" + n.Name)
		old[key], wasRef[key] = n, n.Ref
		if r.te != nil {
			wasRef[key] = r.te.orig.wb.Names[i].Ref
		}
	}
	seen := map[string]bool{}
	using := func(name, label string) {
		for _, at := range tr.Using(name) {
			if _, seen := r.formulaSrc[at]; !seen {
				r.formulaSrc[at] = label
			}
		}
	}
	for _, n := range B.wb.Names {
		key := strings.ToLower(n.Scope + "!" + n.Name)
		seen[key] = true
		o, ok := old[key]
		switch {
		case !ok:
			out.Structure = append(out.Structure, structureEntry{Change: "name added", Where: n.Name + " = " + n.Ref})
			using(n.Name, "name "+n.Name+" added")
		case r.asWhole(wasRef[key], o.Ref, n.Ref, "", "", "") != "":
			out.Structure = append(out.Structure, structureEntry{Change: "name perhaps not right", Where: n.Name + " = " + r.asWhole(wasRef[key], o.Ref, n.Ref, "", "", "")})
			if !strings.EqualFold(wasRef[key], n.Ref) && !r.sameRef(o.Ref, n.Ref) {
				using(n.Name, "name "+n.Name+" changed")
			}
		case strings.EqualFold(wasRef[key], n.Ref) && !strings.EqualFold(o.Ref, n.Ref):
			// As it was, though a table column added or removed moved the cells.
			if want := r.replayed(o.Ref, ""); !strings.EqualFold(want, n.Ref) && !r.asTaken(wasRef[key], "", "") {
				out.Structure = append(out.Structure, structureEntry{Change: "name not rewritten", Where: n.Name + " = " + n.Ref + ": its reference is as it was, though " + tableMoved + " it refers to: Excel writes " + want})
				using(n.Name, "name "+n.Name+" not rewritten (Excel writes "+want+")")
			}
		case strings.EqualFold(o.Ref, n.Ref):
			// As it was, though what it refers to moved: a tool that adds
			// or removes rows without rewriting names (openpyxl's
			// insert_rows), as a formula left as it was is flagged.
			if want, ok := r.stale(o.Ref, ""); ok {
				why := strings.ReplaceAll(strings.ReplaceAll(r.staleWhy(o.Ref, ""), "what it reads", "what it refers to"), "the cells it reads", "the cells it refers to")
				out.Structure = append(out.Structure, structureEntry{Change: "name not rewritten", Where: n.Name + " = " + n.Ref + ": its reference is as it was, though " + why + ": Excel writes " + want})
				using(n.Name, "name "+n.Name+" not rewritten (Excel writes "+want+")")
			}
		case !r.sameRef(o.Ref, n.Ref):
			out.Structure = append(out.Structure, structureEntry{Change: "name changed", Where: n.Name + ": " + wasRef[key] + " → " + n.Ref})
			using(n.Name, "name "+n.Name+" changed")
		}
	}
	for _, n := range A.wb.Names {
		if !seen[strings.ToLower(r.renamed[strings.ToLower(n.Scope)]+"!"+n.Name)] {
			// Excel leaves the formulas using it as they were, now #NAME?.
			out.Structure = append(out.Structure, structureEntry{Change: "name removed", Where: n.Name + " = " + wasRef[strings.ToLower(r.renamed[strings.ToLower(n.Scope)]+"!"+n.Name)]})
			using(n.Name, "name "+n.Name+" removed")
		}
	}
	// Formulas that read lines removed, or a sheet removed (in the old
	// version): what they read changed, whether Excel shrank a reference
	// or, with nothing left to read, wrote #REF!.
	// A formula that moved, as lines removed cannot move it (a MAX that
	// rose, a SUM that fell though what was removed was below zero), did not
	// move for them: what else changed moved it.
	movedAt := map[xlsx.At]*candidate{}
	for i := range r.candidates {
		movedAt[r.candidates[i].at] = &r.candidates[i]
	}
	touching := func(sheet string, runs [][2]int, cols bool, label func(k int) string) {
		for at, k := range r.tracerA().Touching(sheet, runs, cols) {
			m := r.lines[strings.ToLower(at.Sheet)]
			if m == nil || m.rowOf(at.Row, at.Col) == 0 || m.col[at.Col] == 0 {
				continue // its sheet, row or column was removed
			}
			here := xlsx.At{Sheet: m.sheet, Row: m.rowOf(at.Row, at.Col), Col: m.col[at.Col]}
			if c := movedAt[here]; c != nil && !r.removalMoves(A.wb.Sheet(at.Sheet), at, sheet, runs, cols, c) {
				continue
			}
			if _, seen := r.formulaSrc[here]; !seen && tr.Formula(here.Sheet, here.Row, here.Col) {
				r.formulaSrc[here] = label(k)
			}
		}
	}
	for _, g := range removals {
		touching(g.sheet, g.runs, g.cols, func(k int) string {
			return map[bool]string{true: "columns removed: ", false: "rows removed: "}[g.cols] + g.labels[k]
		})
	}
	for _, name := range r.removedSheets {
		touching(name, [][2]int{{1, grid.MaxRows}}, false, func(int) string { return "sheet removed: " + grid.QuoteSheet(name) })
	}
	r.tableCauses()
	ats := make([]xlsx.At, 0, len(r.formulaSrc))
	for at := range r.formulaSrc {
		ats = append(ats, at)
	}
	sort.Slice(ats, func(i, j int) bool { return lessAt(ats[i], ats[j]) })
	for _, at := range ats {
		r.cause(at.Sheet, grid.Range{R1: at.Row, C1: at.Col, R2: at.Row, C2: at.Col}, r.formulaSrc[at])
	}
	r.trace(tr)
}

// align pairs the two versions' sheets, and the rows and columns of each
// sheet in both (a job each; nil for a sheet added or removed), and works
// out the sheets renamed, the tables renamed and the lines added and
// removed.
func (r *report) align() (diff.Alignment, []*job) {
	A, B, out := r.A, r.B, r.out
	opts := diff.Options{Moves: true, LostRefs: true, ColumnShifts: true, Dates: true, Spills: true, Ranges: true}
	now := *B.wb
	if r.te != nil {
		// The columns added to tables are told as they are, not cell by cell.
		now.Sheets = slices.Clone(now.Sheets)
		for i, s := range now.Sheets {
			if m := r.te.mask[s]; m != nil {
				now.Sheets[i] = m
			}
		}
	}
	al := diff.Align(A.wb, &now, opts)
	r.renamed = map[string]string{}
	jobs := make([]*job, len(al.Sheets)) // nil for a sheet added or removed
	for i, p := range al.Sheets {
		switch {
		case p.Old == nil:
		case p.New == nil:
			r.renamed[strings.ToLower(p.Old.Name)] = ""
			r.removedSheets = append(r.removedSheets, p.Old.Name)
		default:
			r.renamed[strings.ToLower(p.Old.Name)] = p.New.Name
			jobs[i] = r.prepare(p)
		}
	}
	for from, to := range r.renamed {
		if to != "" && !strings.EqualFold(from, to) {
			r.renames = append(r.renames, [2]string{from, to})
		}
	}
	sort.Slice(r.renames, func(i, j int) bool { return r.renames[i][0] < r.renames[j][0] })
	if !out.ValuesOnly {
		// An Excel table renamed: its structured references are rewritten.
		r.tables = tableRenames(r.fa, r.fb, r.renamed)
		for from, to := range r.tables {
			r.tableRenames = append(r.tableRenames, [2]string{from, to})
		}
		sort.Slice(r.tableRenames, func(i, j int) bool { return r.tableRenames[i][0] < r.tableRenames[j][0] })
		for _, rn := range r.tableRenames {
			from := rn[0]
			for _, f := range r.fa {
				if f.Kind == xlsx.FeatureTable && strings.ToLower(f.What) == rn[0] {
					from = f.What
				}
			}
			out.Structure = append(out.Structure, structureEntry{Change: "table renamed", Where: from + " → " + rn[1]})
		}
		// One made: of cells that were there, or with a sheet copied.
		had := map[string]bool{}
		for _, f := range r.fa {
			if f.Kind == xlsx.FeatureTable {
				had[strings.ToLower(f.What)] = true
			}
		}
		for _, rn := range r.tableRenames {
			had[strings.ToLower(rn[1])] = true
		}
		for _, f := range r.fb {
			if f.Kind == xlsx.FeatureTable && !had[strings.ToLower(f.What)] {
				out.Structure = append(out.Structure, structureEntry{Change: "Excel table added", Where: f.What + " (" + grid.QuoteSheet(f.Sheet) + "!" + f.Where + ")"})
			}
		}
	}
	edits := func() []lineEdit {
		var es []lineEdit
		for _, j := range jobs {
			if j != nil {
				es = append(es, j.edit())
			}
		}
		return es
	}
	// pairs are the alignments the jobs were prepared from.
	pairs := append([]diff.SheetPair{}, al.Sheets...)
	// retyped prepares again the sheets where something shows that the rows
	// taken as removed with cells typed in where they were were not (notTyped),
	// or that the last rows taken as removed were cleared where they are
	// (toldCleared), each from the evidence of its own (typedRemoved). A sheet
	// prepared again may have rows of the other kind to tell, whose evidence is
	// weighed in turn.
	retyped := func() {
		for pass := 0; pass < 4; pass++ {
			var redo []int
			for i, j := range jobs {
				if j == nil || len(j.typed)+len(j.cleared) == 0 {
					continue
				}
				// Rows typed over were edited in place unless something shows they
				// were removed, and so was a row removed with a blank one added in
				// its place among the rows kept (a record cleared in a sorted
				// table, as a row removed and one added in the same place are
				// paired); the last rows removed alone, removed unless something
				// shows they were cleared.
				removed, kept := r.typedRemoved(j, jobs)
				name := strings.ToLower(j.sa.Name)
				switch {
				case len(j.typed) > 0 && !removed:
					if r.notTyped == nil {
						r.notTyped = map[string]bool{}
					}
					r.notTyped[name] = true
				case len(j.typed) == 0 && (len(j.clearedAt) > 0 && !removed || len(j.clearedAt) == 0 && kept):
					if r.toldCleared == nil {
						r.toldCleared = map[string]bool{}
					}
					r.toldCleared[name] = true
				default:
					continue
				}
				redo = append(redo, i)
			}
			if len(redo) == 0 {
				return
			}
			for _, i := range redo {
				jobs[i] = r.prepare(pairs[i])
			}
			r.setEdits(edits())
		}
	}
	r.setEdits(edits())
	retyped()
	if !out.ValuesOnly && (r.anyLines || r.anyCut || len(r.renames) > 0 || len(r.tables) > 0) {
		// A sheet whose formulas read another that lines were added to or
		// removed from, or that was renamed: its rows are keyed by their
		// formulas, which Excel rewrote, so they pair again with the old
		// formulas as Excel would have rewritten them. Kept when that leaves
		// fewer lines added and removed.
		touched := map[string]bool{}
		for _, j := range jobs {
			if j != nil && (j.lineCount() > 0 || len(j.cut) > 0 || !strings.EqualFold(j.sa.Name, j.sb.Name)) {
				touched[strings.ToLower(j.sa.Name)] = true
			}
		}
		again := opts
		again.Rewrite = func(sheet, f string) string {
			home := r.renamed[strings.ToLower(sheet)]
			return r.shifted(r.renamedIn(f), home, false, home)
		}
		changed := false
		for i, j := range jobs {
			if j == nil || !readsOthers(j.sa, touched) {
				continue
			}
			p := diff.AlignSheet(A.wb, j.sa, B.wb, j.sb, again)
			if k := r.prepare(p); k.lineCount() < j.lineCount() {
				jobs[i], pairs[i], changed = k, p, true
			}
		}
		if changed {
			r.setEdits(edits())
			retyped()
		}
	}
	return al, jobs
}

// alignedFeatures compares two versions' features (fa, fb) with their sheets
// and lines paired as check --against pairs them: a sheet renamed, rows and
// columns added and removed, found by what the sheets hold.
func alignedFeatures(before, after []byte, fa, fb []xlsx.Feature, across bool) ([]lostFeature, []changedFeature, bool) {
	wa, err := xlsx.ReadBytes(before)
	if err != nil {
		return nil, nil, false
	}
	wb, err := xlsx.ReadBytes(after)
	if err != nil {
		return nil, nil, false
	}
	r := &report{out: &againstResult{}, A: &sideOf{wb: wa}, B: &sideOf{wb: wb}, arrays: arrays{}, fa: fa, fb: fb}
	r.tableColumns()
	r.align()
	lost, changed := compareFeaturesAcross(r.fa, fb, r.renamed, r.tables, r.featureShift(), across)
	if r.te != nil {
		r.te.asBefore(r.fa, lost, changed)
	}
	return lost, changed, true
}

// spanWith takes in the rows added or removed (lines) that join a span of
// moved rows without a row kept between: the sort may have taken them too.
func spanWith(span [2]int, lines []int) [2]int {
	if span[0] == 0 {
		return span
	}
	in := make(map[int]bool, len(lines))
	for _, n := range lines {
		in[n] = true
	}
	for in[span[0]-1] {
		span[0]--
	}
	for in[span[1]+1] {
		span[1]++
	}
	return span
}

// widen extends a span of lines (zero for none) to take in from..to.
func widen(span [2]int, from, to int) [2]int {
	if span[0] == 0 {
		return [2]int{from, to}
	}
	return [2]int{min(span[0], from), max(span[1], to)}
}

func lessAt(a, b xlsx.At) bool {
	if a.Sheet != b.Sheet {
		return a.Sheet < b.Sheet
	}
	if a.Row != b.Row {
		return a.Row < b.Row
	}
	return a.Col < b.Col
}

// removalMoves tells whether lines removed from a sheet (runs, numbered as
// before) can move a formula of the old version (on sa, at at) the way its
// value moved: a MAX only falls for them, and only when they held its
// value; a MIN only rises, likewise; a COUNT only falls, when they held a
// number; a SUM moves against the sum of what they held; an average moves
// only when they held a number. The formula is one such call over what it
// reads (references, the columns of Excel tables, defined names: see
// Tracer.Outer), alone; any other can move either way. And it holds only a
// value that is what the call gives over what the formula reads now
// (resultHolds): a SUM that fell further than the lines held is no work of
// theirs.
func (r *report) removalMoves(sa *grid.Sheet, at xlsx.At, sheet string, runs [][2]int, cols bool, c *candidate) bool {
	return r.linesMove(true, sa, at, sheet, runs, cols, c)
}

// additionMoves tells whether lines added to a sheet (runs, numbered as now)
// can move a formula of the new version (on sb, at at) the way its value
// moved: a MAX only rises for them, and only when they held more than it was;
// a MIN only falls, likewise; a COUNT only rises, when they held a number; a
// SUM moves with the sum of what they held; an average moves only when they
// held a number. Lines added that hold nothing move none of them (an empty
// row inserted in a total's range). A formula that is not one such call over
// what it reads can move either way, and a value that is not what the call
// gives is no work of the lines (see removalMoves).
func (r *report) additionMoves(sb *grid.Sheet, at xlsx.At, sheet string, runs [][2]int, cols bool, c *candidate) bool {
	return r.linesMove(false, sb, at, sheet, runs, cols, c)
}

// linesMove is removalMoves (removed) and additionMoves.
func (r *report) linesMove(removed bool, home *grid.Sheet, at xlsx.At, sheet string, runs [][2]int, cols bool, c *candidate) bool {
	side, tr := r.B, r.tracerB()
	if removed {
		side, tr = r.A, r.tracerA()
	}
	x := home.At(at.Row, at.Col)
	if x == nil || x.Formula == "" || c.before.kind != grid.Number || c.after.kind != grid.Number {
		return true
	}
	call, ok := tr.Outer(at.Sheet, at.Row, at.Col)
	ws := side.wb.Sheet(sheet)
	if ws != nil && (!ok || !aggregates[call.Func]) {
		// A SUMIF, a SUMIFS or a SUMPRODUCT adds up what a row holds in its
		// ranges, and a row that holds nothing there adds 0 (an empty row in a
		// SUMIF per region): only lines that hold something can move it, and
		// which way is then not told. Its ranges all on the sheet the lines
		// are of, since where they are not, a range that grows is paired with
		// cells of another sheet.
		if pc, paired := tr.PairedSum(at.Sheet, at.Row, at.Col); paired && rangesOn(pc, home, ws) {
			if h, known := heldIn(side.wb, home, ws, pc.Refs, runs, cols); known && h.filled == 0 {
				return false
			}
		}
	}
	if !ok || ws == nil || !aggregates[call.Func] {
		return true
	}
	if !removed && r.readsMovedBy(home, at, call.Refs, sheet, runs, cols) {
		// It reads formulas the lines moved (a total over SUMIFs that read a
		// row added, a MAX of totals), beside them or instead of them: what
		// they hold of what it reads is not all they did to it, which can be
		// either way. A result that is not what the call gives is still no
		// work of theirs. (Rows removed reach it through the formulas that read
		// them, each a cause of its own.)
		return r.resultHolds(c)
	}
	h, known := heldIn(side.wb, home, ws, call.Refs, runs, cols)
	if !known {
		return true
	}
	// What the lines held moves the formula the way it moved; and the result
	// the new version stores is what the call gives over what it reads, which
	// is told last: it reads the whole of every range (a column of running
	// totals reads n²/2 cells), and only for a value the lines could have moved.
	direction := func() bool {
		d, was := c.after.num-c.before.num, c.before.num
		raw := 0.0
		if call.Func == "MAX" || call.Func == "MIN" {
			// Compared with what the lines held, as the file stores it: across two
			// date systems that is not told.
			if r.A.wb.Date1904 != r.B.wb.Date1904 {
				return true
			}
			d, was = c.after.raw-c.before.raw, c.before.raw
			raw = c.after.raw
		}
		// With a cell changed that reaches the value, or lines of another kind
		// that it reads, its net move is no telling of what these lines did to
		// it (a row removed that took 7 off a total and a cell raised by 45:
		// the total rose). They moved it when it is not what it would be with
		// them left as they were: the rows removed kept, or the rows added not
		// there.
		if r.alongside(c, lineKey{removed, strings.ToLower(sheet), cols}) {
			if removed {
				switch call.Func {
				case "MAX":
					return h.numbers > 0 && h.hi > raw
				case "MIN":
					return h.numbers > 0 && h.lo < raw
				case "COUNT", "AVERAGE":
					return h.numbers > 0
				case "COUNTA":
					return h.filled > 0
				}
				return h.sum != 0
			}
			switch call.Func {
			case "MAX":
				return h.numbers > 0 && h.hi >= raw
			case "MIN":
				return h.numbers > 0 && h.lo <= raw
			case "COUNT", "AVERAGE":
				return h.numbers > 0
			case "COUNTA":
				return h.filled > 0
			}
			return h.sum != 0
		}
		if removed {
			switch call.Func {
			case "MAX":
				return d < 0 && h.numbers > 0 && h.hi >= was
			case "MIN":
				return d > 0 && h.numbers > 0 && h.lo <= was
			case "COUNT":
				return d < 0 && h.numbers > 0
			case "COUNTA":
				return d < 0 && h.filled > 0
			case "AVERAGE":
				return h.numbers > 0
			}
			return h.sum > 0 && d < 0 || h.sum < 0 && d > 0
		}
		switch call.Func {
		case "MAX":
			return d > 0 && h.numbers > 0 && h.hi > was
		case "MIN":
			return d < 0 && h.numbers > 0 && h.lo < was
		case "COUNT":
			return d > 0 && h.numbers > 0
		case "COUNTA":
			return d > 0 && h.filled > 0
		case "AVERAGE":
			return h.numbers > 0
		}
		return h.sum > 0 && d > 0 || h.sum < 0 && d < 0
	}
	return direction() && r.resultHolds(c)
}

// rangesOn tells whether every reference of a call, of a formula on home, is
// on a sheet.
func rangesOn(call engine.Call, home, ws *grid.Sheet) bool {
	for _, ref := range call.Refs {
		on := ref.Sheet
		if on == "" {
			on = home.Name
		}
		if !strings.EqualFold(on, ws.Name) {
			return false
		}
	}
	return true
}

// resultHolds tells whether the result the new version stores for a formula
// that is a call over what it reads (a SUM, a MAX, a COUNT) is what the call
// gives over what it reads there, as stored: false when it is not (a total
// of 24 stored as 0). That is no move any lines made, whatever their
// direction. True when it cannot be told (not such a call, a value unknown,
// or a cell read whose own result the calculator gets otherwise).
func (r *report) resultHolds(c *candidate) bool {
	if ok, seen := r.resultOK[c.at]; seen {
		return ok
	}
	ok := r.resultHeld(c)
	if r.resultOK == nil {
		r.resultOK = map[xlsx.At]bool{}
	}
	r.resultOK[c.at] = ok
	return ok
}

func (r *report) resultHeld(c *candidate) bool {
	home := r.B.wb.Sheet(c.at.Sheet)
	call, ok := r.tracerB().Outer(c.at.Sheet, c.at.Row, c.at.Col)
	if home == nil || !ok || !aggregates[call.Func] || c.after.kind != grid.Number {
		return true
	}
	var h held
	// A sum, a count or an average over a range that starts where its column
	// does is told from the column's running totals (running totals over a
	// column read n²/2 cells otherwise).
	fast := call.Func == "SUM" || call.Func == "COUNT" || call.Func == "COUNTA" || call.Func == "AVERAGE"
	for _, ref := range call.Refs {
		on := ref.Sheet
		if on == "" {
			on = home.Name
		}
		ws := r.B.wb.Sheet(on)
		if ws == nil {
			return true
		}
		if r.readRange(ws, grid.Range{R1: ref.Area.R1, C1: ref.Area.C1, R2: ref.Area.R2, C2: ref.Area.C2}, fast, &h) || h.unknown {
			return true
		}
	}
	if h.shifted && (call.Func == "SUM" || call.Func == "AVERAGE") {
		return true // dates summed in a 1904 workbook: not what the file stores
	}
	var want float64
	switch call.Func {
	case "SUM":
		want = h.sum
	case "COUNT":
		want = float64(h.numbers)
	case "COUNTA":
		want = float64(h.filled)
	case "MAX":
		want = h.hi
	case "MIN":
		want = h.lo
	case "AVERAGE":
		if h.numbers == 0 {
			return true
		}
		want = h.sum / float64(h.numbers)
	default:
		return true
	}
	got := c.after.num
	if call.Func == "MAX" || call.Func == "MIN" {
		got = c.after.raw // the number the file stores, as hi and lo are
	}
	return math.Abs(got-want) <= 1e-9*math.Max(1, math.Max(math.Abs(got), math.Abs(want)))
}

// totalsKey is a column of a sheet of the new version.
type totalsKey struct {
	ws  *grid.Sheet
	col int
}

// colTotals is what the rows 1 to n of a column hold (by n): its numbers'
// sum, how many numbers and cells are filled, and how many values are
// unknown or dates counted in the 1900 system for a 1904 workbook.
type colTotals struct {
	sum                               []float64
	numbers, filled, unknown, shifted []int
}

// usedOf gives what a sheet of the new version uses, kept.
func (r *report) usedOf(ws *grid.Sheet) grid.Range {
	if u, ok := r.used[ws]; ok {
		return u
	}
	if r.used == nil {
		r.used = map[*grid.Sheet]grid.Range{}
	}
	r.used[ws] = ws.Used()
	return r.used[ws]
}

// columnTotals works out a column's running totals.
func (r *report) columnTotals(ws *grid.Sheet, col int) *colTotals {
	k := totalsKey{ws, col}
	if t := r.totals[k]; t != nil {
		return t
	}
	n := r.usedOf(ws).R2
	t := &colTotals{sum: make([]float64, n+1), numbers: make([]int, n+1), filled: make([]int, n+1), unknown: make([]int, n+1), shifted: make([]int, n+1)}
	ws.Each(grid.Range{R1: 1, C1: col, R2: n, C2: col}, func(row, _ int, cell *grid.Cell) {
		var h held
		h.add(bare(r.B.wb, ws, row, col))
		t.sum[row] += h.sum
		t.numbers[row] += h.numbers
		t.filled[row] += h.filled
		if h.unknown {
			t.unknown[row]++
		}
		if h.shifted {
			t.shifted[row]++
		}
		if cell.Formula != "" && len(r.B.differ) > 0 {
			if _, differs := r.B.differ[strings.ToLower(cellAt(ws.Name, row, col))]; differs {
				t.unknown[row]++
			}
		}
	})
	for row := 1; row <= n; row++ {
		t.sum[row] += t.sum[row-1]
		t.numbers[row] += t.numbers[row-1]
		t.filled[row] += t.filled[row-1]
		t.unknown[row] += t.unknown[row-1]
		t.shifted[row] += t.shifted[row-1]
	}
	if r.totals == nil {
		r.totals = map[totalsKey]*colTotals{}
	}
	r.totals[k] = t
	return t
}

// readRange counts what a range of a sheet of the new version holds into h,
// and tells whether a result there is one the sheets calculator gets
// otherwise (unknown). With fast (only a sum, a count of numbers or cells, which
// need no more) a range with nothing above it in its columns is taken from
// their running totals, exactly what reading each cell gives.
func (r *report) readRange(ws *grid.Sheet, rg grid.Range, fast bool, h *held) bool {
	if u := r.usedOf(ws); fast && rg.C2-rg.C1 < 64 && rg.R1 >= 1 {
		cols := make([]*colTotals, 0, rg.C2-rg.C1+1)
		ok := true
		for col := max(rg.C1, 1); col <= min(rg.C2, u.C2) && ok; col++ {
			t := r.columnTotals(ws, col)
			ok = t.sum[min(rg.R1-1, u.R2)] == 0
			cols = append(cols, t)
		}
		if ok {
			to := min(rg.R2, u.R2)
			unknown := false
			for _, t := range cols {
				h.sum += t.sum[to]
				h.numbers += t.numbers[to] - t.numbers[min(rg.R1-1, u.R2)]
				h.filled += t.filled[to] - t.filled[min(rg.R1-1, u.R2)]
				unknown = unknown || t.unknown[to] > t.unknown[min(rg.R1-1, u.R2)]
				h.shifted = h.shifted || t.shifted[to] > t.shifted[min(rg.R1-1, u.R2)]
			}
			return unknown
		}
	}
	unknown := false
	ws.Each(rg, func(row, col int, cell *grid.Cell) {
		r.reads++
		if cell.Formula != "" && len(r.B.differ) > 0 {
			if _, differs := r.B.differ[strings.ToLower(cellAt(ws.Name, row, col))]; differs {
				unknown = true
			}
		}
		h.add(bare(r.B.wb, ws, row, col))
	})
	return unknown
}

// aggregates are the calls over references that lines removed or added
// move by what the lines hold.
var aggregates = map[string]bool{"MAX": true, "MIN": true, "COUNT": true, "COUNTA": true, "SUM": true, "AVERAGE": true}

// held is what some lines of a sheet hold, of the cells a formula reads.
type held struct {
	sum             float64 // as the values compared count it (dates in the 1900 system)
	hi, lo          float64 // the numbers the file stores: what a MAX or a MIN compares
	numbers, filled int
	unknown         bool // a value there is unknown
	shifted         bool // a number there is a date counted in the 1900 system for a 1904 workbook
}

// add counts a cell's value.
func (h *held) add(v valueOf) {
	switch {
	case !v.known:
		h.unknown = true
		return
	case v.cell.Kind == grid.Number:
		n := v.num
		h.shifted = h.shifted || v.num != v.cell.Num
		// A MAX or a MIN compares what the file stores (in a 1904 workbook, a
		// date's serial is not the one the 1900 system counts).
		if raw := v.cell.Num; h.numbers == 0 || raw > h.hi {
			h.hi = raw
		}
		if raw := v.cell.Num; h.numbers == 0 || raw < h.lo {
			h.lo = raw
		}
		h.sum += n
		h.numbers++
	}
	h.filled++
}

// heldIn totals what lines of ws (runs of rows, or of columns with cols) hold
// of the references of a formula on home, in a workbook: false when a value
// there is unknown.
func heldIn(wb *grid.Workbook, home, ws *grid.Sheet, refs []engine.RefArg, runs [][2]int, cols bool) (held, bool) {
	var h held
	for _, ref := range refs {
		on := ref.Sheet
		if on == "" {
			on = home.Name
		}
		if !strings.EqualFold(on, ws.Name) {
			continue
		}
		rg := grid.Range{R1: ref.Area.R1, C1: ref.Area.C1, R2: ref.Area.R2, C2: ref.Area.C2}
		for _, run := range runs {
			cut := grid.Range{R1: run[0], C1: 1, R2: run[1], C2: grid.MaxCols}
			if cols {
				cut = grid.Range{R1: 1, C1: run[0], R2: grid.MaxRows, C2: run[1]}
			}
			ws.Each(rg.Intersect(cut), func(row, col int, _ *grid.Cell) { h.add(bare(wb, ws, row, col)) })
			if h.unknown {
				return h, false
			}
		}
	}
	return h, true
}

// readsMovedBy tells whether a formula of the new version (at, on home)
// reads, by the references of its call, a formula whose value moved with no
// cause of its own that lines added to a sheet (runs, numbered as now; of
// columns with cols) reach, through formulas that moved and were not changed
// themselves: what the lines moved, it reads (a total over SUMIFs that read a
// row added). What it reads of the lines themselves is not counted (heldIn
// weighs it).
func (r *report) readsMovedBy(home *grid.Sheet, at xlsx.At, refs []engine.RefArg, sheet string, runs [][2]int, cols bool) bool {
	if r.moved == nil {
		r.moved = rowsIndex{}
		for _, c := range r.candidates {
			if c.cause == "" {
				r.moved.add(c.at)
			}
		}
		r.moved.sort()
	}
	inRuns := func(n int) bool {
		for _, run := range runs {
			if n >= run[0] && n <= run[1] {
				return true
			}
		}
		return false
	}
	// reads tells whether a ref reads a cell of x, not of the lines, not at.
	reads := func(x rowsIndex, ref engine.RefArg) bool {
		on := ref.Sheet
		if on == "" {
			on = home.Name
		}
		same := strings.EqualFold(on, sheet)
		return x.within(on, ref.Area, func(row, col int) bool {
			line := row
			if cols {
				line = col
			}
			return same && inRuns(line) || row == at.Row && col == at.Col && strings.EqualFold(on, at.Sheet)
		})
	}
	// Formulas that moved are looked for first; what the lines reach is
	// followed only for a call that reads some.
	var hits []engine.RefArg
	for _, ref := range refs {
		if reads(r.moved, ref) {
			hits = append(hits, ref)
		}
	}
	if len(hits) == 0 {
		return false
	}
	x := r.addedReach(sheet, cols)
	for _, ref := range hits {
		if reads(x, ref) {
			return true
		}
	}
	return false
}

// addedReach gives the formulas whose values moved with no cause of their own
// that the rows (or columns, with cols) added to a sheet reach, through
// formulas that moved and were not changed themselves.
func (r *report) addedReach(sheet string, cols bool) rowsIndex {
	k := addedLines{strings.ToLower(sheet), cols}
	if x, ok := r.addReach[k]; ok {
		return x
	}
	var srcs []xlsx.Source
	for n, a := range r.lineAdded {
		if strings.EqualFold(a.sheet, sheet) && a.cols == cols {
			srcs = append(srcs, r.lineSources[n])
		}
	}
	own, moved := map[xlsx.At]bool{}, map[xlsx.At]bool{}
	for _, c := range r.candidates {
		if c.cause != "" {
			own[c.at] = true
		} else {
			moved[c.at] = true
		}
	}
	x := rowsIndex{}
	for at := range r.tracerB().SpreadUnless(srcs, func(at xlsx.At) bool { return r.heldAt[at] || own[at] }) {
		if moved[at] {
			x.add(at)
		}
	}
	x.sort()
	if r.addReach == nil {
		r.addReach = map[addedLines]rowsIndex{}
	}
	r.addReach[k] = x
	return x
}

// sameRef tells whether a name refers to the same thing, as Excel rewrites
// it for the sheets renamed and the rows and columns added and removed.
func (r *report) sameRef(old, now string) bool {
	if strings.EqualFold(old, now) {
		return true
	}
	f, ok := r.replay(old, "", false)
	return ok && (strings.EqualFold(f, now) || r.regrew(old, f, now, "", ""))
}

// cell compares one cell in its two versions.
func (r *report) cell(sa *grid.Sheet, ra, ca int, sb *grid.Sheet, rb, cb int) {
	A, B, out := r.A, r.B, r.out
	x, y := sa.At(ra, ca), sb.At(rb, cb)
	xe, ye := x == nil || x.IsEmpty(), y == nil || y.IsEmpty()
	if xe && ye {
		return
	}
	// A sort usually leaves every input as it was. Compare those before
	// formatting values and addresses. Array results still need tracing.
	if !xe && !ye && x.Formula == "" && y.Formula == "" && !x.Pending && !y.Pending &&
		!r.arrays.computed(sa, ra, ca) && !r.arrays.computed(sb, rb, cb) &&
		sameInputs(bare(A.wb, sa, ra, ca), bare(B.wb, sb, rb, cb)) {
		return
	}
	here := cellAt(sb.Name, rb, cb)
	// A CSV file's one sheet is named after the file: the same sheet.
	renamed := !strings.EqualFold(sa.Name, sb.Name) && !(out.ValuesOnly && len(A.wb.Sheets) == 1 && len(B.wb.Sheets) == 1)
	was := ""
	from := xlsx.At{Sheet: sa.Name, Row: ra, Col: ca}
	col := ca // in the old version as it is (sa may have table column edits made)
	if r.te != nil {
		col = r.te.origin(sa.Name, ra, ca)
	}
	if col > 0 && (ra != rb || col != cb || renamed) {
		was = grid.CellName(ra, col)
		if renamed {
			was = cellAt(sa.Name, ra, col)
		}
	}
	va, vb := value(A.wb, sa, ra, ca), value(B.wb, sb, rb, cb)
	if r.out.ValuesOnly {
		if va.known && vb.known && !sameInputs(va, vb) {
			before, after := textsApart(va, vb)
			out.Changed = append(out.Changed, changedCell{Cell: here, Was: was, Kind: "value", Before: before, After: after})
		}
		return
	}
	fa, fb := !xe && x.Formula != "", !ye && y.Formula != ""
	ka, kb := r.arrays.computed(sa, ra, ca), r.arrays.computed(sb, rb, cb)
	one := grid.Range{R1: rb, C1: cb, R2: rb, C2: cb}
	at := xlsx.At{Sheet: sb.Name, Row: rb, Col: cb}
	note := func() string {
		if len(A.stored)+len(B.stored) == 0 {
			return ""
		}
		note := B.stored[strings.ToLower(here)]
		if n := A.stored[strings.ToLower(cellAt(sa.Name, ra, ca))]; n != "" && note == "" {
			note = "in " + A.path + ", " + n
		}
		if note != "" {
			note = "computed by sheets: " + note
		}
		return note
	}
	unknownWhy := func() string {
		if !vb.known {
			return B.unknownWhy(sb.Name, rb, cb)
		}
		return "unknown in " + A.path + ": " + A.unknownWhy(sa.Name, ra, ca)
	}
	// before is a text the old formula had, as Excel shows it.
	before := func(text string) string {
		for _, a := range sa.Arrays {
			if a.Contains(ra, ca) {
				return "=" + formula.ShowAt(text)
			}
		}
		return "=" + engine.WithAt(text, A.wb.Defined(sa.Name))
	}
	// changed records a formula changed, a cause of what follows it, and
	// what it computes now when that is not what the cell held.
	changed := func(c changedCell) {
		out.Changed = append(out.Changed, c)
		r.cause(sb.Name, one, "formula "+here)
		switch {
		case !kb:
			// A value now: the change shows it.
		case !va.known || !vb.known:
			out.Unknown = append(out.Unknown, unknownValue{Cell: here, Was: was, Before: va.text, After: vb.text, Why: unknownWhy()})
		case xe || !sameResults(va, vb):
			va.text, vb.text = textsApart(va, vb)
			r.candidates = append(r.candidates, candidate{at: at, old: from, before: va.traced(), after: vb.traced(), was: was, note: note(), cause: "formula " + here})
		default:
			// It holds the value it held: what follows it did not move for it.
			r.holding(at, sb, rb, cb)
		}
	}
	var via *xlsx.At
	var shift *shiftOf
	switch {
	case !ka && !kb:
		// Inputs.
		if (xe != ye) || !sameInputs(va, vb) {
			before, after := textsApart(va, vb)
			out.Changed = append(out.Changed, changedCell{Cell: here, Was: was, Kind: "input", Before: before, After: after})
			r.cause(sb.Name, one, "input "+here)
		}
		return
	case fa && fb:
		if r.te != nil {
			old, in := r.formulaAt(sa.Name, ra, ca, x.Formula), tableOf(sa, ra, ca)
			if why := r.asWhole(old, x.Formula, y.Formula, sa.Name, sb.Name, in); why != "" {
				// Right for one of two edits, and which it was is not known.
				out.Unknown = append(out.Unknown, unknownValue{Cell: here, Was: was, Before: va.text, After: vb.text, Why: why})
				break
			}
			if folded(old) != folded(x.Formula) && folded(old) == folded(y.Formula) {
				if r.asTaken(old, sa.Name, in) {
					break
				}
				want := r.replayed(x.Formula, sb.Name)
				if folded(want) == folded(old) {
					break // moved one way by the table, and back by what else came or went
				}
				if !r.regrown(want, old, sb.Name) && !r.cur.movedAt(ra, ca) {
					changed(changedCell{Cell: here, Was: was, Kind: "formula", Before: before(old), After: repr(y, vb, B.wb, sb, rb, cb),
						Flag: "its text is as it was, though " + tableMoved + " it reads: Excel writes =" + formula.ShowAt(want)})
					return
				}
			}
		}
		oldText, newText := folded(x.Formula), folded(y.Formula)
		if oldText == newText {
			// The same text: the formula is as it was, whatever rows were
			// moved around it, unless rows or columns added or removed (or a
			// sheet renamed) moved what it reads and it was not rewritten for
			// them. (A row a sort moved took its formula with it, rewritten as
			// for a copy: where it reads is its own business.)
			if want, ok := r.stale(x.Formula, sb.Name); ok && !r.cur.movedAt(ra, ca) {
				changed(changedCell{Cell: here, Was: was, Kind: "formula", Before: before(x.Formula), After: repr(y, vb, B.wb, sb, rb, cb),
					Flag: "its text is as it was, though " + r.staleWhy(x.Formula, sb.Name) + ": Excel writes =" + formula.ShowAt(want)})
				return
			}
			if ra != rb || ca != cb {
				shift = &shiftOf{sheet: sa.Name, row: ra, col: ca, old: x.Formula, now: y.Formula}
			}
			break
		}
		pa := formula.PatternKey(oldText, ra, ca)
		pb := formula.PatternKey(newText, rb, cb)
		grew := func() bool {
			f, ok := r.replay(x.Formula, sb.Name, false)
			return ok && r.regrew(x.Formula, f, y.Formula, sa.Name, sb.Name)
		}
		// A sort writes a formula again for its new row, as a copy of it: only
		// the columns it reads went elsewhere.
		copied := func() bool {
			if !r.anyLines {
				return false
			}
			k := formula.PatternKey(folded(r.colsLined(r.renamedIn(x.Formula), sb.Name, "")), ra, cb)
			return k == pb
		}
		if pa != pb && !r.adjusted(folded(x.Formula), sb.Name, folded(y.Formula), rb, cb) && !copied() && !grew() {
			old := r.formulaAt(sa.Name, ra, ca, x.Formula)
			c := changedCell{Cell: here, Was: was, Kind: "formula", Before: before(old), After: repr(y, vb, B.wb, sb, rb, cb)}
			// The rows around it keep what Excel would have written for the
			// old formula, columns inserted or deleted included.
			want := pa
			if f, ok := r.replay(folded(x.Formula), sb.Name, false); ok {
				want = formula.PatternKey(folded(f), rb, cb)
			}
			if c.Flag = r.overwritten(old, x.Formula, y.Formula, sa.Name, sb.Name, tableOf(sa, ra, ca)); c.Flag == "" {
				c.Flag = brokenRow(sb, rb, cb, want, pb)
			}
			changed(c)
			return
		}
		// Moved with its row, or rewritten by Excel for what moved.
		if ra != rb || ca != cb || pa != pb {
			shift = &shiftOf{sheet: sa.Name, row: ra, col: ca, old: x.Formula, now: y.Formula}
		}
	case fa != fb && (boolTyped(x, y) || boolTyped(y, x)):
		// TRUE typed in, written as =TRUE() (LibreOffice's way): the same.
		return
	case fa != fb && (fa || fb) && !(ka && kb):
		// A formula added or removed.
		c := changedCell{Cell: here, Was: was, Kind: "formula", Before: repr(x, va, A.wb, sa, ra, ca), After: repr(y, vb, B.wb, sb, rb, cb)}
		if fa {
			c.Before = before(r.formulaAt(sa.Name, ra, ca, x.Formula))
		}
		if fa && !kb && !(ye && ra == r.cur.replaced) {
			pa := formula.PatternKey(folded(x.Formula), ra, ca)
			c.Flag = brokenRow(sb, rb, cb, pa, "")
		}
		changed(c)
		return
	case ka && !kb && ye:
		// An array's result that shrank: the cell it left moved, and
		// what moved the array moved it.
		if ar, ac, ok := r.arrays.anchor(sa, ra, ca); ok && r.cur.rowOf(ar, ac) > 0 && r.cur.col[ac] > 0 {
			via = &xlsx.At{Sheet: sb.Name, Row: r.cur.rowOf(ar, ac), Col: r.cur.col[ac]}
		}
	case ka && !kb:
		// A value where an array's result was.
		before, after := textsApart(va, vb)
		out.Changed = append(out.Changed, changedCell{Cell: here, Was: was, Kind: "input", Before: before, After: after})
		r.cause(sb.Name, one, "input "+here)
		return
	}
	// A computed value, its formula unchanged: did it move?
	if va.known && vb.known && sameResults(va, vb) {
		if va.cell.Kind == grid.Number && va.mac == vb.mac && va.cell.Num != vb.cell.Num {
			r.rounded(sb.Name, grid.CellName(rb, cb), va, vb)
		}
		if len(B.differ) > 0 {
			if d, ok := B.differ[strings.ToLower(here)]; ok {
				// It holds what it held, a result the sheets calculator
				// disagrees with: out of date, if what it reads changed.
				r.held = append(r.held, heldValue{at: at, from: from, was: was, old: strings.ToLower(cellAt(sa.Name, ra, ca)), value: va, calc: calcValue(B.wb, y, d.Calc)})
				return
			}
		}
		if fa && fb {
			r.holding(at, sb, rb, cb)
		}
		return
	}
	why := ""
	if !va.known || !vb.known {
		why = unknownWhy()
	} else {
		why = r.calculators(sa, ra, ca, sb, rb, cb, va, vb)
	}
	if why != "" {
		out.Unknown = append(out.Unknown, unknownValue{Cell: here, Was: was, Before: va.text, After: vb.text, Why: why})
		r.unknownSrc = append(r.unknownSrc, xlsx.Source{Sheet: sb.Name, Range: one})
		r.unknownWhy = append(r.unknownWhy, here+", whose value sheets cannot know ("+why+")")
		return
	}
	va.text, vb.text = textsApart(va, vb)
	r.candidates = append(r.candidates, candidate{at: at, old: from, before: va.traced(), after: vb.traced(), was: was, note: note(), via: via, shift: shift})
}

// rounded notes a computed value that differs past its 15th digit alone.
func (r *report) rounded(sheet, cell string, a, b valueOf) {
	k := len(r.out.Rounded) - 1
	if k < 0 || r.out.Rounded[k].Sheet != sheet {
		before, after := textsApart(a, b)
		r.out.Rounded = append(r.out.Rounded, diff.Rounded{Sheet: sheet, First: cell, Old: before, New: after})
		k++
	}
	r.out.Rounded[k].Cells++
}

// holding notes that a formula of the new version holds the value it held
// (what follows it did not move for it): not when the sheets calculator gets
// another result from what it reads, which is out of date then (see held), nor
// when it is an array formula or a result of one, whose cells hold or move
// apart.
func (r *report) holding(at xlsx.At, sb *grid.Sheet, rb, cb int) {
	if _, ok := r.B.differ[strings.ToLower(cellAt(sb.Name, rb, cb))]; ok {
		return
	}
	r.arrays.anchor(sb, rb, cb) // reads the sheet's arrays
	for _, rg := range r.arrays[sb] {
		if rg.Contains(rb, cb) {
			return
		}
	}
	if r.heldAt == nil {
		r.heldAt = map[xlsx.At]bool{}
	}
	r.heldAt[at] = true
}

// calculators says why a value that moved may have moved only because one
// version holds the result Excel stored and the other the one sheets
// computed, where the sheets calculator disagrees with Excel's (check keeps
// Excel's): "" when that is not so.
func (r *report) calculators(sa *grid.Sheet, ra, ca int, sb *grid.Sheet, rb, cb int, va, vb valueOf) string {
	A, B := r.A, r.B
	if len(A.differ)+len(B.differ) == 0 {
		return ""
	}
	old, now := strings.ToLower(cellAt(sa.Name, ra, ca)), strings.ToLower(cellAt(sb.Name, rb, cb))
	if d, ok := A.differ[old]; ok && B.stored[now] != "" && sameResults(calcValue(A.wb, sa.At(ra, ca), d.Calc), vb) {
		return "the difference is the calculator's, not a change: sheets gets " + vb.text + " from what it reads in " + A.path +
			", which stores " + va.text + " (Excel's result, kept), and computed it in " + B.path + " (" + B.stored[now] + ")"
	}
	if d, ok := B.differ[now]; ok && A.stored[old] != "" && sameResults(calcValue(B.wb, sb.At(rb, cb), d.Calc), va) {
		return "the difference is the calculator's, not a change: sheets gets " + va.text + " from what it reads in " + B.path +
			", which stores " + vb.text + " (Excel's result, kept), and computed it in " + A.path + " (" + A.stored[old] + ")"
	}
	return ""
}

// calcValue is what the sheets calculator got for a cell (stored, as the
// file holds it), as value reads a cell.
func calcValue(wb *grid.Workbook, stored *grid.Cell, calc grid.Cell) valueOf {
	if stored != nil {
		calc.Fmt = stored.Fmt
	}
	return valueFrom(wb, &calc)
}

// repr shows a cell: its formula, or its value.
func repr(x *grid.Cell, v valueOf, wb *grid.Workbook, s *grid.Sheet, row, col int) string {
	if x != nil && x.Formula != "" {
		return "=" + engine.Shown(wb, s, row, col)
	}
	return v.text
}

// within tells whether a run of lines meets a span (zero for none).
func within(run, span [2]int) bool {
	return span[0] > 0 && run[0] <= span[1] && run[1] >= span[0]
}

// setEdits takes the lines added and removed on each sheet.
func (r *report) setEdits(edits []lineEdit) {
	r.edits, r.anyLines, r.anyCut = edits, false, false
	for _, e := range edits {
		if len(e.rowsRemoved)+len(e.rowsAdded)+len(e.colsRemoved)+len(e.colsAdded)+len(e.colsMoved) > 0 {
			r.anyLines = true
		}
		r.anyCut = r.anyCut || len(e.cut) > 0
	}
}

// replay rewrites a formula, or a name's reference (home ""), as Excel does
// for the sheets renamed, the rows and columns added and removed, and the
// cells cut and pasted. It says false when there is nothing to replay. With
// sure set, the rows added or removed within what a sort moved are left
// out: where they were cannot be told, as the sort took the rows elsewhere.
func (r *report) replay(old, home string, sure bool) (string, bool) {
	if !r.anyLines && !r.anyCut && len(r.renames) == 0 && len(r.tables) == 0 {
		return "", false
	}
	return r.shifted(r.renamedIn(old), home, sure, ""), true
}

// renamedIn rewrites a formula for the sheets and Excel tables renamed.
func (r *report) renamedIn(f string) string {
	for _, rn := range r.renames {
		f = formula.RenameSheet(f, rn[0], rn[1])
	}
	for _, rn := range r.tableRenames {
		f = renameTable(f, rn[0], rn[1])
	}
	return f
}

// shiftRef gives a reference of the old version as the rows and columns added
// and removed move it (lostFeatures): "" when they removed it.
func (r *report) shiftRef(home, ref string) string {
	ref = r.renamedIn(ref)
	g := ref
	if r.anyLines {
		g = r.lined(ref, home, false, "")
	}
	if strings.Contains(g, "#REF!") {
		return ""
	}
	if cut := r.cutIn(g, home, ""); !strings.Contains(cut, "#REF!") {
		return cut
	}
	// A paste over this address breaks a formula reading its old
	// contents, but does not delete the row or column. What it
	// displaced here must still be accounted for, as in session.shiftRef.
	return g
}

// shifted rewrites a formula (its sheets' names as now) for the lines added
// and removed, then the cells cut and pasted, on every sheet but skip (""
// for none).
func (r *report) shifted(f, home string, sure bool, skip string) string {
	return r.cutIn(r.lined(f, home, sure, skip), home, skip)
}

// lined rewrites a formula for the lines added and removed, as shifted.
func (r *report) lined(f, home string, sure bool, skip string) string {
	for _, e := range r.edits {
		if skip != "" && strings.EqualFold(e.sheet, skip) {
			continue
		}
		removed, added := e.rowsRemoved, e.rowsAdded
		if sure {
			removed, added = outside(removed, e.movedOld), outside(added, e.movedNew)
		}
		f = diff.ShiftLines(f, home, e.sheet, false, removed, added)
	}
	return r.colsLined(f, home, skip)
}

// colsLined rewrites a formula for the columns added, removed and moved, as
// shifted.
func (r *report) colsLined(f, home, skip string) string {
	for _, e := range r.edits {
		if skip != "" && strings.EqualFold(e.sheet, skip) {
			continue
		}
		if len(e.colsMoved) == 0 || !diff.Mentions(f, home, e.sheet) {
			f = diff.ShiftLines(f, home, e.sheet, true, e.colsRemoved, e.colsAdded)
			continue
		}
		f = diff.ShiftLines(f, home, e.sheet, true, e.colsRemoved, nil)
		for _, m := range e.colsMoved {
			f = moveColumn(f, home, e.sheet, m[0], m[1])
		}
		f = diff.ShiftLines(f, home, e.sheet, true, nil, e.colsAdded)
	}
	return f
}

// cutIn rewrites a formula for the cells cut and pasted, as shifted.
func (r *report) cutIn(f, home, skip string) string {
	if !r.anyCut {
		return f
	}
	for _, e := range r.edits {
		if skip != "" && strings.EqualFold(e.sheet, skip) {
			continue
		}
		for _, m := range e.cut {
			f = formula.MoveRefs(f, home, home, m)
		}
	}
	return f
}

// adjusted tells whether a formula (now in row, col of sheet home) is its
// old self rewritten as Excel does for the sheets renamed and removed and
// the rows and columns added and removed.
func (r *report) adjusted(old, home, now string, row, col int) bool {
	pn := formula.PatternKey(now, row, col)
	for _, f := range r.rewrites(old, home) {
		// A sheet's new name goes in as typed: fold it, as old and now are.
		if pf := formula.PatternKey(folded(f), row, col); pf == pn {
			return true
		}
	}
	return false
}

// removedMark stands for a sheet removed while its references are rewritten
// as Excel writes them.
const removedMark = "SHEETSREMOVEDMARK"

// rewrites are what Excel, or another tool, may have written for a formula
// for the sheets renamed and removed and the lines added and removed:
// replayed, and with what it read of a sheet removed as #REF! (Excel
// writes =SUM(#REF!B2:B6), sheets =SUM(#REF!)).
func (r *report) rewrites(old, home string) []string {
	f, ok := r.replay(old, home, false)
	if !ok {
		if len(r.removedSheets) == 0 {
			return nil
		}
		f = old
	}
	out := []string{f}
	lost, excel := f, f
	for i, name := range r.removedSheets {
		if !diff.Mentions(f, "", name) {
			continue
		}
		if r.removedRefs == nil {
			for _, n := range r.removedSheets {
				r.removedRefs = append(r.removedRefs, regexp.MustCompile(`(?i)(`+regexp.QuoteMeta(n)+`|'`+regexp.QuoteMeta(strings.ReplaceAll(n, "'", "''"))+`')!#REF!`))
			}
		}
		// DeleteLines leaves the sheet's name before #REF!; sheets writes none.
		lost = formula.DeleteLines(formula.DeleteLines(lost, home, name, false, 1, grid.MaxRows), home, name, true, 1, grid.MaxCols)
		lost = r.removedRefs[i].ReplaceAllString(lost, "#REF!")
		excel = strings.ReplaceAll(formula.RenameSheet(excel, strings.ToLower(name), removedMark), removedMark+"!", "#REF!")
	}
	if lost != f {
		out = append(out, lost, excel)
	}
	return out
}

// stale gives what Excel would have written for a formula whose text is as
// it was, when rows or columns added or removed moved what it reads: Excel
// rewrites such a formula, so one left as it was reads other cells now (the
// usual slip of a script that inserts rows without rewriting formulas).
func (r *report) stale(old, home string) (string, bool) {
	f, ok := r.replay(old, home, true)
	return f, ok && folded(f) != folded(old) && !r.regrown(f, old, home)
}

// regrown tells whether a formula left as it was differs from what the lines
// removed make of it (want) only in ranges over whole columns of an Excel
// table that has as many rows again: a row typed right below the table was
// taken in, and Excel grew what read all of the column.
func (r *report) regrown(want, now, home string) bool {
	a, b := formula.RefUses(want), formula.RefUses(now)
	if len(a) != len(b) {
		return false
	}
	grew := false
	for i, u := range b {
		if u.Range == a[i].Range {
			continue
		}
		sheet := u.Sheet
		if sheet == "" {
			sheet = home
		}
		s := r.B.wb.Sheet(sheet)
		if s == nil {
			return false
		}
		in := false
		for _, t := range s.Tables {
			body := t.Range
			body.R1++ // its header
			body.R2 -= t.Totals
			in = in || u.Range.R1 >= body.R1 && u.Range.R2 == body.R2 && u.Range.C1 >= body.C1 && u.Range.C2 <= body.C2 &&
				a[i].Range.R1 == body.R1 && a[i].Range.R2 < body.R2 && a[i].Range.C1 == u.Range.C1 && a[i].Range.C2 == u.Range.C2
		}
		if !in {
			return false
		}
		grew = true
	}
	return grew
}

// regrew tells whether a reference rewritten (now) is what the lines removed
// make of the old one (want) but for ranges that read all of a column of an
// Excel table before, and do again: rows typed right below the table were taken
// in, fewer than were removed. was and home are its sheet before and now.
func (r *report) regrew(old, want, now, was, home string) bool {
	if ruleKey(want) != ruleKey(now) || !r.regrown(want, now, home) {
		return false
	}
	a, b, c := formula.RefUses(old), formula.RefUses(want), formula.RefUses(now)
	if len(a) != len(c) {
		return false
	}
	for i, u := range a {
		if b[i].Range == c[i].Range {
			continue
		}
		sheet := u.Sheet
		if sheet == "" {
			sheet = was
		}
		s := r.A.wb.Sheet(sheet)
		if s == nil || !slices.ContainsFunc(s.Tables, func(t grid.NamedTable) bool {
			return u.Range.R1 == t.Range.R1+1 && u.Range.R2 == t.Range.R2-t.Totals && u.Range.C1 >= t.Range.C1 && u.Range.C2 <= t.Range.C2
		}) {
			return false
		}
	}
	return true
}

// staleWhy says what moved what a stale formula reads: lines added or
// removed, a sheet renamed, or both.
func (r *report) staleWhy(old, home string) string {
	named := r.renamedIn(old)
	lined := r.lined(named, home, true, "")
	var why []string
	if lines := folded(lined) != folded(named); lines {
		why = append(why, "rows or columns added or removed moved what it reads")
	}
	if folded(r.cutIn(lined, home, "")) != folded(lined) {
		why = append(why, "the cells it reads were cut and pasted elsewhere")
	}
	if folded(named) != folded(old) {
		why = append(why, "a sheet it reads was renamed")
	}
	if len(why) == 0 {
		return "rows or columns added or removed moved what it reads"
	}
	return strings.Join(why, ", and ")
}

// tableMoved says why a reference should have followed a table's column edit.
const tableMoved = "a table column added or removed moved what"

// brokenRow flags one row of a formula column changed unlike the rows
// around it, which keep its old pattern: now is its new pattern ("" for a
// value).
func brokenRow(s *grid.Sheet, row, col int, old, now string) string {
	keep, follow := 0, 0
	display := ""
	for _, r := range []int{row - 1, row + 1} {
		if r < 1 {
			continue
		}
		c := s.At(r, col)
		if c == nil || c.Formula == "" {
			continue
		}
		k := formula.PatternKey(folded(c.Formula), r, col)
		_, d := formula.Pattern(c.Formula, r, col)
		switch k {
		case old:
			keep++
			display = d
		case now:
			follow++
		}
	}
	if keep == 0 || follow > 0 {
		return ""
	}
	if now == "" {
		return "a value where the rows around it compute =" + display
	}
	return "unlike the rows around it, which compute =" + display
}

// trace finds each moved value's cause.
func (r *report) trace(tr *xlsx.Tracer) {
	if len(r.candidates) == 0 && len(r.held) == 0 {
		return // nothing moved, and no stored result looks out of date
	}
	out := r.out
	lineBase := len(r.sources) // where the lines added, removed and moved begin among the sources
	r.sources = append(r.sources, r.lineSources...)
	r.causes = append(r.causes, r.lineCauses...)
	// A formula whose value held stops the tracing: what reads it did not move
	// for what changed upstream of it.
	holds := func(at xlsx.At) bool { return r.heldAt[at] }
	causeOf := tr.SpreadUnless(r.sources, holds)
	// What rows moved reach alone (sorted: the sources they are), for a
	// value a cell changed reaches first.
	var lineOf map[xlsx.At]int
	var sorted []int
	for n := r.cells; n < len(r.sources); n++ {
		if r.sources[n].Reordered.R2 > 0 {
			sorted = append(sorted, n)
		}
	}
	// A value traces through the cell itself, or through the array formula
	// whose result it was.
	places := func(c candidate) []xlsx.At {
		if c.via != nil {
			return []xlsx.At{c.at, *c.via}
		}
		return []xlsx.At{c.at}
	}
	cause := func(m map[xlsx.At]int, c candidate) (int, bool) {
		for _, at := range places(c) {
			if k, ok := m[at]; ok {
				return k, true
			}
		}
		return 0, false
	}
	// inputsOf gives the cells changed that reach a value (the first few).
	inputsOf := func(c candidate) xlsx.Reach {
		// A value that cells changed moved is the work of all of them that
		// reach it, not only the nearest.
		for _, at := range places(c) {
			if g, ok := r.inputReach()[at]; ok {
				return g
			}
		}
		return xlsx.Reach{}
	}
	// changedFormula tells of the formulas among the cells changed: a structure
	// change upstream of one is not followed through it (what it moved, it
	// moved).
	var changedAt map[xlsx.At]bool
	changedFormula := func(at xlsx.At) bool {
		if changedAt == nil {
			changedAt = map[xlsx.At]bool{}
			for _, src := range r.sources[:r.cells] {
				if at := (xlsx.At{Sheet: src.Sheet, Row: src.Range.R1, Col: src.Range.C1}); tr.Formula(at.Sheet, at.Row, at.Col) {
					changedAt[at] = true
				}
			}
		}
		return changedAt[at]
	}
	anchorOf := func(c candidate) xlsx.At {
		at := c.at
		if c.via != nil {
			at = *c.via
		} else if ar, ac, ok := r.arrays.anchor(r.B.wb.Sheet(at.Sheet), at.Row, at.Col); ok {
			at = xlsx.At{Sheet: at.Sheet, Row: ar, Col: ac}
		}
		return at
	}
	// direct is the source that moved a value among the changes that reach
	// it: the nearest, unless that is rows or columns added that could not
	// have moved it (an empty row inserted in a total's range), when it is the
	// nearest of the others (the cells changed, rows moved). What lines added
	// can move is told of all those of a sheet at once (additionMoves), so
	// they are left out by sheet, and orientation: a total with a blank row
	// inserted every few rows is looked through once, not once for each.
	spreads := map[string]map[xlsx.At]int{} // by the lines left out
	without := func(left []addedLines) map[xlsx.At]int {
		key := fmt.Sprint(left)
		if m, ok := spreads[key]; ok {
			return m
		}
		srcs := append([]xlsx.Source{}, r.sources...)
		for n, a := range r.lineAdded {
			for _, l := range left {
				if a == l {
					srcs[lineBase+n].Range = grid.Range{R1: 1, C1: 1, R2: 0, C2: 0}
				}
			}
		}
		spreads[key] = tr.SpreadUnless(srcs, holds)
		return spreads[key]
	}
	// leaving adds rows or columns to those left out of a tracing, in an order
	// that is the same for the same set.
	leaving := func(left []addedLines, a addedLines) []addedLines {
		left = append(left, a)
		sort.Slice(left, func(i, j int) bool {
			if left[i].sheet != left[j].sheet {
				return left[i].sheet < left[j].sheet
			}
			return !left[i].cols && left[j].cols
		})
		return left
	}
	kinds := map[addedLines]bool{} // the sheets and orientations rows and columns were added on
	for _, a := range r.lineAdded {
		kinds[a] = true
	}
	// addMoves tells whether lines added can move a candidate (see
	// additionMoves), once for each.
	type movedBy struct {
		a  addedLines
		at xlsx.At
	}
	addMoved := map[movedBy]bool{}
	addMoves := func(a addedLines, c candidate) bool {
		at := anchorOf(c)
		if moves, ok := addMoved[movedBy{a, at}]; ok {
			return moves
		}
		moves := true
		for _, e := range r.edits {
			if strings.EqualFold(e.sheet, a.sheet) {
				runs := e.rowsAdded
				if a.cols {
					runs = e.colsAdded
				}
				moves = r.additionMoves(r.B.wb.Sheet(at.Sheet), at, a.sheet, runs, a.cols, &c)
				break
			}
		}
		addMoved[movedBy{a, at}] = moves
		return moves
	}
	// What lines added reach, through formulas they could move only: a total
	// stored wrong after an empty row was added (the row could not move it) is
	// no way for the row to reach what reads it, which moved with the total.
	candAt := map[xlsx.At]*candidate{}
	for i := range r.candidates {
		candAt[r.candidates[i].at] = &r.candidates[i]
	}
	reachedBy := map[addedLines]map[xlsx.At]int{}
	linesReach := func(a addedLines) map[xlsx.At]int {
		if m, ok := reachedBy[a]; ok {
			return m
		}
		srcs := append([]xlsx.Source{}, r.sources...)
		for n := range srcs {
			if got, ok := r.lineAdded[n-lineBase]; n < lineBase || !ok || got != a {
				srcs[n].Range = grid.Range{R1: 1, C1: 1, R2: 0, C2: 0}
			}
		}
		reachedBy[a] = tr.SpreadUnless(srcs, func(at xlsx.At) bool {
			if holds(at) {
				return true
			}
			c := candAt[at]
			return c != nil && (c.cause != "" || !addMoves(a, *c))
		})
		return reachedBy[a]
	}
	direct := func(c candidate) (int, bool) {
		var left []addedLines
		for len(left) <= len(kinds) {
			m := causeOf
			if len(left) > 0 {
				m = without(left)
			}
			k, ok := cause(m, c)
			if !ok || k < lineBase {
				return k, ok
			}
			a, added := r.lineAdded[k-lineBase]
			if !added {
				return k, true
			}
			moves := addMoves(a, c)
			if moves {
				_, moves = cause(linesReach(a), c)
			}
			if moves {
				return k, true
			}
			left = leaving(left, a)
		}
		return 0, false
	}
	// structureOf gives the structure changes that reach a value whose nearest
	// cause is a cell changed, by their index among the sources: rows or
	// columns added, as direct counts them (they could move it, through
	// formulas they could move), and the others but rows a sort moved (rows
	// removed across what a formula reads, a name changed or removed, a sheet
	// removed or added), not through a formula changed or one whose value held.
	var addedKinds []addedLines
	for a := range kinds {
		addedKinds = append(addedKinds, a)
	}
	sort.Slice(addedKinds, func(i, j int) bool {
		if addedKinds[i].sheet != addedKinds[j].sheet {
			return addedKinds[i].sheet < addedKinds[j].sheet
		}
		return !addedKinds[i].cols && addedKinds[j].cols
	})
	var otherOf map[xlsx.At]xlsx.Reach
	structureOf := func(c candidate) []int {
		if otherOf == nil {
			srcs := append([]xlsx.Source{}, r.sources...)
			for n := range srcs {
				_, added := r.lineAdded[n-lineBase]
				if n < r.cells || n >= lineBase && (added || srcs[n].Reordered.R2 > 0) {
					srcs[n].Range = grid.Range{R1: 1, C1: 1, R2: 0, C2: 0}
				}
			}
			otherOf = tr.SpreadAllUnless(srcs, causeListed, func(at xlsx.At) bool { return holds(at) || changedFormula(at) })
		}
		seen := map[int]bool{}
		var out []int
		for _, at := range places(c) {
			for _, n := range otherOf[at].Sources {
				if !seen[n] {
					seen[n] = true
					out = append(out, n)
				}
			}
		}
		for _, a := range addedKinds {
			if !addMoves(a, c) {
				continue
			}
			if n, ok := cause(linesReach(a), c); ok && !seen[n] {
				seen[n] = true
				out = append(out, n)
			}
		}
		sort.Ints(out)
		return out
	}
	// causeText says what moved a value whose nearest cause is source k: the
	// structure changes that reach it first (k, when it is one), then each of
	// the cells changed that reach it (the first few), then rows a sort moved
	// that reach it beside a cell changed: an input that changed is always
	// named, whatever rows were added, removed or moved around it, and so is a
	// structure change that moved the value beside it.
	causeText := func(c candidate, k int) moveCause {
		got := inputsOf(c)
		var labels []string
		structure := structureOf(c)
		if k >= r.cells {
			// The nearest is a structure change: others that reach the value
			// moved it too (rows removed and rows added, each as it can).
			structure = append(structure, k)
			sort.Ints(structure)
		}
		for _, n := range structure {
			labels = append(labels, r.causes[n])
		}
		// Each cell that read lines removed is a source of its own, with the
		// label of the lines: said once.
		once := labels[:0:0]
		for _, l := range labels {
			if !slices.Contains(once, l) {
				once = append(once, l)
			}
		}
		labels = once
		for _, n := range got.Sources {
			labels = append(labels, r.causes[n])
		}
		if got.More {
			labels = append(labels, "and more")
		}
		if (k < r.cells && len(got.Sources) == 0) || len(labels) == 0 {
			labels = append(labels, r.causes[k])
		}
		if k < r.cells && len(sorted) > 0 {
			// A cell changed is nearest; rows a sort moved may reach it too,
			// read by position (a lookup, a cell of a sorted row).
			if lineOf == nil {
				srcs := make([]xlsx.Source, len(sorted))
				for i, n := range sorted {
					srcs[i] = r.sources[n]
				}
				// Not through a formula changed: what it moved, it moved.
				lineOf = tr.SpreadUnless(srcs, func(at xlsx.At) bool { return changedFormula(at) || holds(at) })
			}
			if n, ok := cause(lineOf, c); ok {
				labels = append(labels, r.causes[sorted[n]])
			}
		}
		return moveCause{label: strings.Join(labels, ", "), rowsOnly: len(labels) == 1 && r.sources[k].Reordered.R2 > 0}
	}
	// heldCause is direct for a formula that held: the nearest cause that
	// reaches it, rows added counting only when they reach it through formulas
	// they could move.
	heldCause := func(at xlsx.At) (int, bool) {
		var left []addedLines
		for len(left) <= len(kinds) {
			m := causeOf
			if len(left) > 0 {
				m = without(left)
			}
			k, ok := m[at]
			if !ok || k < lineBase {
				return k, ok
			}
			a, added := r.lineAdded[k-lineBase]
			if !added {
				return k, true
			}
			if _, reached := linesReach(a)[at]; reached {
				return k, true
			}
			left = leaving(left, a)
		}
		return 0, false
	}
	// What sheets cannot follow (formulas whose reads cannot be told, and
	// those whose values are unknown), and, failing all else, what moved the
	// formulas a sort or lines added or removed moved or Excel rewrote for
	// them.
	var unknownOf, shiftReach map[xlsx.At]int
	var shiftSrc []xlsx.Source
	var shiftCause []moveCause
	for _, c := range r.candidates {
		if _, ok := direct(c); ok || c.cause != "" {
			continue
		}
		if unknownOf == nil {
			unknownOf = tr.Spread(r.unknownSources(tr))
		}
		if c.shift != nil && tr.Opaque(c.at.Sheet, c.at.Row, c.at.Col) == "" {
			// Lines that could not move its value are no cause of it: it moved
			// with nothing to say why.
			if why := r.shiftCause(c); why.label != "" {
				shiftSrc = append(shiftSrc, xlsx.Source{Sheet: c.at.Sheet, Range: grid.Range{R1: c.at.Row, C1: c.at.Col, R2: c.at.Row, C2: c.at.Col}})
				shiftCause = append(shiftCause, why)
			}
		}
	}
	if len(shiftSrc) > 0 {
		shiftReach = tr.SpreadUnless(shiftSrc, holds)
	}
	// Each value moved with its cause, or unexplained (nil: unknown, listed
	// as it is found), in the candidates' order.
	verdicts := make([]*movedValue, len(r.candidates))
	var unexplained []int // the candidates unexplained
	for i, c := range r.candidates {
		here := cellAt(c.at.Sheet, c.at.Row, c.at.Col)
		moved := &movedValue{Cell: here, Was: c.was, Before: c.before.text, After: c.after.text, Note: c.note}
		if c.cause != "" {
			moved.Cause = c.cause
			verdicts[i] = moved
			continue
		}
		if k, ok := direct(c); ok {
			why := causeText(c, k)
			moved.Cause, moved.rowsOnly = why.label, why.rowsOnly
			verdicts[i] = moved
			continue
		}
		at := anchorOf(c)
		if why := tr.Opaque(at.Sheet, at.Row, at.Col); why != "" {
			out.Unknown = append(out.Unknown, unknownValue{Cell: here, Was: c.was, Before: c.before.text, After: c.after.text, Why: "moved, and sheets cannot tell why: " + why})
			continue
		}
		if k, ok := cause(unknownOf, c); ok {
			out.Unknown = append(out.Unknown, unknownValue{Cell: here, Was: c.was, Before: c.before.text, After: c.after.text, Why: "moved, and sheets cannot tell why: it reads " + r.unknownWhy[k]})
			continue
		}
		if k, ok := cause(shiftReach, c); ok {
			moved.Cause, moved.rowsOnly = shiftCause[k].label, shiftCause[k].rowsOnly
			verdicts[i] = moved
			continue
		}
		verdicts[i] = moved
		unexplained = append(unexplained, i)
	}
	// What follows a value that moved unexplained follows it: a value it
	// moved moved with it as its cause, and one that holds what it held is
	// told with it. The values unexplained that none of the others reach are
	// the ones to look at.
	rootOf, roots := r.followers(tr, unexplained, anchorOf)
	isRoot := map[int]bool{}
	for _, i := range roots {
		isRoot[i] = true
	}
	for _, i := range unexplained {
		if k, ok := cause(rootOf, r.candidates[i]); ok && !isRoot[i] {
			root := r.candidates[roots[k]]
			verdicts[i].Cause = cellAt(root.at.Sheet, root.at.Row, root.at.Col) + ", which moved with nothing upstream changed"
		}
	}
	at := map[int]int{} // each root's place in out.Unexplained
	out.Moved = slices.Grow(out.Moved, len(verdicts)-len(roots))
	for i, v := range verdicts {
		switch {
		case v == nil:
		case isRoot[i]:
			at[i] = len(out.Unexplained)
			out.Unexplained = append(out.Unexplained, *v)
		default:
			out.Moved = append(out.Moved, *v)
		}
	}
	held := map[int][]string{} // by root
	// Values that held though what they read changed, whose stored results
	// the sheets calculator gets otherwise from what they read now: results
	// left as they were (written without recalculating, or by Excel
	// calculating by hand), unless the calculator disagreed as much before.
	for _, h := range r.held {
		k, ok := heldCause(h.at)
		if !ok {
			if k, ok := rootOf[h.at]; ok {
				held[roots[k]] = append(held[roots[k]], cellAt(h.at.Sheet, h.at.Row, h.at.Col))
			}
			continue
		}
		if d, ok := r.A.differ[h.old]; ok && sameResults(calcValue(r.A.wb, nil, d.Calc), h.calc) {
			continue
		}
		here := cellAt(h.at.Sheet, h.at.Row, h.at.Col)
		out.Unknown = append(out.Unknown, unknownValue{Cell: here, Was: h.was, Before: h.value.text, After: h.value.text,
			Why: "its result may be out of date (written without recalculating): it holds what it held, though what it reads changed (" +
				r.causes[k] + "), and the sheets calculator gets " + h.calc.text + " from it now; Excel's result is kept"})
	}
	for i, cells := range held {
		out.Unexplained[at[i]].Held = cells
	}
}

// followers works out which of the values that moved unexplained (indexes
// of candidates) follow others: it gives the roots, those no other reaches
// (one of a loop, if all are), and the cells the roots reach, each with the
// index among the roots of the nearest.
func (r *report) followers(tr *xlsx.Tracer, unexplained []int, anchorOf func(candidate) xlsx.At) (map[xlsx.At]int, []int) {
	if len(unexplained) == 0 {
		return nil, nil
	}
	sources := func(idx []int) []xlsx.Source {
		out := make([]xlsx.Source, len(idx))
		for n, i := range idx {
			at := anchorOf(r.candidates[i])
			out[n] = xlsx.Source{Sheet: at.Sheet, Range: grid.Range{R1: at.Row, C1: at.Col, R2: at.Row, C2: at.Col}, Readers: true}
		}
		return out
	}
	reached := func(m map[xlsx.At]int, idx []int, i int) bool {
		c := r.candidates[i]
		for _, at := range []xlsx.At{c.at, anchorOf(c)} {
			if k, ok := m[at]; ok && idx[k] != i {
				return true
			}
		}
		return false
	}
	holds := func(at xlsx.At) bool { return r.heldAt[at] }
	all := tr.SpreadUnless(sources(unexplained), holds)
	var roots []int
	for _, i := range unexplained {
		if !reached(all, unexplained, i) {
			roots = append(roots, i)
		}
	}
	if len(roots) == 0 {
		roots = unexplained[:1]
	}
	if len(roots) == len(unexplained) {
		return all, roots
	}
	return tr.SpreadUnless(sources(roots), holds), roots
}

// positional finds the calls that give where a formula stands. It is
// made when first asked for: folding case over every letter
// there is takes milliseconds of each start.
var positional = sync.OnceValue(func() *regexp.Regexp {
	return regexp.MustCompile(`(?i)(^|[^` + formula.NameChars + `])(ROW|COLUMN|CELL|OFFSET|INDIRECT|ADDRESS)\(`)
})

// image gives where lines added and removed put the old cells lo..hi of a
// dimension (rows, or columns with cols): ok is false when lines were removed
// among them or added within them, which stretch or shrink what is read.
func (e lineEdit) image(lo, hi int, cols bool) (int, int, bool) {
	removed, added := e.rowsRemoved, e.rowsAdded
	if cols {
		removed, added = e.colsRemoved, e.colsAdded
	}
	for _, run := range removed {
		if run[1] >= lo && run[0] <= hi {
			return 0, 0, false
		}
	}
	at := func(n int) int {
		gone := 0
		for _, run := range removed {
			if run[1] < n {
				gone += run[1] - run[0] + 1
			}
		}
		n -= gone
		if cols {
			for _, m := range e.colsMoved {
				switch {
				case n == m[0]:
					n = m[1]
				case n > m[0] && n <= m[1]:
					n--
				case n < m[0] && n >= m[1]:
					n++
				}
			}
		}
		for _, run := range added {
			if run[0] <= n {
				n += run[1] - run[0] + 1
			}
		}
		return n
	}
	a, b := at(lo), at(hi)
	if cols && len(e.colsMoved) > 0 {
		if hi-lo > 100 {
			return 0, 0, false
		}
		for n := lo; n <= hi; n++ {
			if at(n) != a+n-lo {
				return 0, 0, false // not the columns they were, or in another order
			}
		}
	}
	for _, run := range added {
		if run[1] >= a && run[0] <= b {
			return 0, 0, false
		}
	}
	return a, b, true
}

// readsAsBefore tells whether a formula that moved (a sort took its row,
// lines were added or removed above it) reads, now, the very cells it read:
// each cell as the cell it was (it moved along with it), each range as the
// lines added and removed put it, and none by the place it stands in (a ROW,
// a range read where one value goes, a formula that reads the rows around
// it); a table's column or row by the cells it stands for. What it reads is as
// it was, so what moved it is no work of the move: a value of it that is not
// what it was is some other change's, or none.
// False when that cannot be told: a name, cells cut and pasted, or
// what it reads not paired.
func (r *report) readsAsBefore(c candidate) bool {
	s := c.shift
	home := r.B.wb.Sheet(c.at.Sheet)
	if r.anyCut || home == nil {
		return false
	}
	textWas, okTables := formula.ExpandTables(s.old, s.sheet, s.row, s.col, r.A.tables(), false)
	text, okNow := formula.ExpandTables(s.now, c.at.Sheet, c.at.Row, c.at.Col, r.B.tables(), false)
	if !okTables || !okNow || positional().MatchString(text) {
		return false
	}
	if _, _, array := r.arrays.anchor(home, c.at.Row, c.at.Col); array {
		return false // a result of an array formula: it reads rows besides its own
	}
	none := func(string, string) (engine.RefArg, bool) { return engine.RefArg{}, false }
	was, okWas := engine.OrderReads(textWas, none)
	if !okWas {
		return false
	}
	now, okNow := engine.OrderReads(text, none)
	if !okNow || len(was) != len(now) {
		return false
	}
	for i, x := range was {
		y := now[i]
		from, on := x.Sheet, y.Sheet
		if from == "" {
			from = s.sheet
		}
		if on == "" {
			on = c.at.Sheet
		}
		m := r.lines[strings.ToLower(from)]
		if m == nil || !strings.EqualFold(m.sheet, on) {
			return false
		}
		if x.Area.R1 == x.Area.R2 && x.Area.C1 == x.Area.C2 {
			// A cell: the cell it was.
			row, col := m.rowOf(x.Area.R1, x.Area.C1), m.col[x.Area.C1]
			if row == 0 || col == 0 || y.Area != (engine.Area{R1: row, C1: col, R2: row, C2: col}) {
				return false
			}
			continue
		}
		// A range, as the lines added and removed put it, and not read by the
		// place the formula stands in.
		var e lineEdit
		for _, ed := range r.edits {
			if strings.EqualFold(ed.sheet, on) {
				e = ed
			}
		}
		r1, r2, okR := e.image(x.Area.R1, x.Area.R2, false)
		c1, c2, okC := e.image(x.Area.C1, x.Area.C2, true)
		if !okR || !okC || y.Area != (engine.Area{R1: r1, C1: c1, R2: r2, C2: c2}) {
			return false
		}
		for _, span := range [][2]int{e.movedOld, e.movedNew} {
			if span[0] > 0 && span[1] >= x.Area.R1 && span[0] <= x.Area.R2 {
				return false // among rows a sort moved: read by position unless as a set
			}
		}
		// A range read where one value goes gives the cell of it in the formula's
		// own row (or column), on any sheet: another number or another range
		// gives another value.
		if !x.Set && (x.Area.R1 < x.Area.R2 && (s.row >= x.Area.R1 && s.row <= x.Area.R2 || c.at.Row >= y.Area.R1 && c.at.Row <= y.Area.R2) ||
			x.Area.C1 < x.Area.C2 && (s.col >= x.Area.C1 && s.col <= x.Area.C2 || c.at.Col >= y.Area.C1 && c.at.Col <= y.Area.C2)) {
			return false
		}
	}
	return true
}

// shiftCause names what moved a formula a sort or lines added or removed
// moved, or whose references Excel rewrote for them. It says nothing when lines
// were added or removed there but could not have moved its value the way it
// moved (a MAX that rose for a row removed, a total that rose for an empty
// row added), or when it reads what it read (readsAsBefore): they are no
// cause of it.
func (r *report) shiftCause(c candidate) moveCause {
	s := c.shift
	if r.readsAsBefore(c) {
		return moveCause{}
	}
	if m := r.lines[strings.ToLower(s.sheet)]; m != nil && (m.movedAt(s.row, s.col) || m.pastedAt(s.row, s.col)) {
		c1, c2, dc := 0, 0, 0
		if b := m.block(s.col); b != nil {
			c1, c2 = b.c1, b.c2
		} else if m.pastedAt(s.row, s.col) {
			c1, c2, dc = m.pasteC1, m.pasteC2, m.pasteDC
		}
		was := ""
		if s.row != c.at.Row || dc != 0 {
			was = " (were " + movedRange(s.sheet, s.row, s.row, c1-dc, c2-dc) + ")"
		}
		return moveCause{label: "rows moved: " + movedRange(c.at.Sheet, c.at.Row, c.at.Row, c1, c2) + was, rowsOnly: true}
	}
	l, blocked := r.lineAbove(c.at.Sheet, s.row, c.at.Row, s.col, c.at.Col, &c)
	if l != "" {
		return moveCause{label: l}
	}
	// What it reads, on each sheet, as far as it reads, before and now.
	far := func(f, home string) map[string][2]int {
		out := map[string][2]int{}
		for _, ref := range formula.Refs(f) {
			sheet := ref.Sheet
			if sheet == "" {
				sheet = home
			}
			k := strings.ToLower(sheet)
			x := out[k]
			out[k] = [2]int{max(x[0], ref.Range.R2), max(x[1], ref.Range.C2)}
		}
		return out
	}
	before, now := far(r.renamedIn(s.old), c.at.Sheet), far(s.now, c.at.Sheet)
	for _, e := range r.edits {
		k := strings.ToLower(e.sheet)
		if b, n := before[k], now[k]; b != [2]int{} || n != [2]int{} {
			l, bl := r.lineAbove(e.sheet, b[0], n[0], b[1], n[1], &c)
			if l != "" {
				return moveCause{label: l}
			}
			blocked = blocked || bl
		}
	}
	if blocked {
		return moveCause{}
	}
	return moveCause{label: "rows or columns added or removed"}
}

// lineAbove names the first lines added or removed on a sheet (as now
// named) at or before a row or column (numbered as before and now): what
// moved what is there. Lines that could not move the value of the formula c
// (see removalMoves and additionMoves) are passed over, and the second result
// says there were such, with none named.
func (r *report) lineAbove(sheet string, oldRow, newRow, oldCol, newCol int, c *candidate) (string, bool) {
	old := sheet
	for from, to := range r.renamed {
		if strings.EqualFold(to, sheet) {
			for _, s := range r.A.wb.Sheets {
				if strings.ToLower(s.Name) == from {
					old = s.Name
				}
			}
		}
	}
	// moves tells whether lines removed (numbered as before) or added (as
	// now) can have moved the formula's value.
	moves := func(removed bool, runs [][2]int, cols bool) bool {
		if c == nil || c.shift == nil {
			return true
		}
		if removed {
			return r.removalMoves(r.A.wb.Sheet(c.shift.sheet), xlsx.At{Sheet: c.shift.sheet, Row: c.shift.row, Col: c.shift.col}, old, runs, cols, c)
		}
		return r.additionMoves(r.B.wb.Sheet(c.at.Sheet), c.at, sheet, runs, cols, c)
	}
	blocked := false
	for _, e := range r.edits {
		if !strings.EqualFold(e.sheet, sheet) {
			continue
		}
		if len(e.rowsRemoved) > 0 && e.rowsRemoved[0][0] <= oldRow {
			if moves(true, e.rowsRemoved, false) {
				return "rows removed: " + lineRange(old, e.rowsRemoved[0][0], e.rowsRemoved[0][1], false) + " in " + r.A.path, false
			}
			blocked = true
		}
		if len(e.rowsAdded) > 0 && e.rowsAdded[0][0] <= newRow {
			if moves(false, e.rowsAdded, false) {
				return "rows added: " + lineRange(sheet, e.rowsAdded[0][0], e.rowsAdded[0][1], false), false
			}
			blocked = true
		}
		if len(e.colsRemoved) > 0 && e.colsRemoved[0][0] <= oldCol {
			if moves(true, e.colsRemoved, true) {
				return "columns removed: " + lineRange(old, e.colsRemoved[0][0], e.colsRemoved[0][1], true) + " in " + r.A.path, false
			}
			blocked = true
		}
		if len(e.colsAdded) > 0 && e.colsAdded[0][0] <= newCol {
			if moves(false, e.colsAdded, true) {
				return "columns added: " + lineRange(sheet, e.colsAdded[0][0], e.colsAdded[0][1], true), false
			}
			blocked = true
		}
	}
	return "", blocked
}

// unknownSources are the formulas sheets cannot follow: whose reads
// cannot be told, and whose values are unknown.
func (r *report) unknownSources(tr *xlsx.Tracer) []xlsx.Source {
	srcs := append([]xlsx.Source{}, r.unknownSrc...)
	for _, s := range r.B.wb.Sheets {
		s.Each(s.Used(), func(row, col int, c *grid.Cell) {
			if c.Formula == "" {
				return
			}
			if why := tr.Opaque(s.Name, row, col); why != "" {
				srcs = append(srcs, xlsx.Source{Sheet: s.Name, Range: grid.Range{R1: row, C1: col, R2: row, C2: col}})
				r.unknownWhy = append(r.unknownWhy, cellAt(s.Name, row, col)+", which sheets cannot follow ("+why+")")
			}
		})
	}
	return srcs
}

// againstFails says why the command exits 1, a reason each: what the
// comparison found, and the check's findings as severe as threshold, by
// rule. The summary counts none of the check's, so without these a report
// of zeros could exit 1 with its reason far down. Never nil.
func againstFails(r *againstResult, threshold lint.Severity) []string {
	out := []string{}
	if n := len(r.NotCompared); n > 0 {
		out = append(out, "not all of "+grid.QuoteSheet(r.NotCompared[0].Sheet)+" could be compared")
	}
	if n := len(r.Unexplained); n > 0 {
		out = append(out, countOf(n, "value")+" moved with nothing upstream changed")
	}
	if n := len(r.FeaturesLost); n > 0 {
		out = append(out, countOf(n, "feature")+" lost")
	}
	type rule struct {
		severity lint.Severity
		name     string
	}
	at := map[rule]int{}
	var rules []rule
	var cells []int
	var first []string // the first finding's cells, and how many
	var firstN []int
	for _, f := range r.Findings {
		if f.Severity < threshold {
			continue
		}
		k := rule{f.Severity, f.Rule}
		i, ok := at[k]
		if !ok {
			i = len(rules)
			at[k] = i
			rules, cells, first = append(rules, k), append(cells, 0), append(first, "")
			firstN = append(firstN, 0)
		}
		cells[i] += max(f.Count, len(f.Cells))
		if first[i] == "" && len(f.Cells) > 0 {
			first[i], firstN[i] = findingCells(f), max(f.Count, len(f.Cells))
		}
	}
	for i, k := range rules {
		s := "the check of the file: " + k.severity.String() + " " + k.name
		if cells[i] > 0 {
			unit := "cell"
			switch k.name {
			case "pivot-source", "pivot-definition":
				unit = "pivot table"
			case "what-if-data-table":
				unit = "what-if data table"
			}
			s += " on " + countOf(cells[i], unit)
		}
		if first[i] != "" {
			s += " (" + clip(first[i])
			if cells[i] > firstN[i] {
				s += " and others"
			}
			s += ")"
		}
		out = append(out, s)
	}
	return out
}

func (a *app) printAgainst(r *againstResult) {
	s := r.Summary
	head := fmt.Sprintf("%s against %s: ", r.File, r.Against)
	var parts []string
	// changes says how many of a kind changed; with cells not compared, never
	// that none did.
	changes := func(n int, what string) string {
		switch {
		case len(r.NotCompared) == 0:
			if apart := s.apart(); apart != "" {
				return map[bool]string{true: "no " + what, false: countOf(n, what)}[n == 0] + " changed" + apart
			}
			return countOf(n, what) + " changed"
		case n == 0:
			return "not all " + what + "s compared"
		}
		return "at least " + countOf(n, what) + " changed (not all compared)"
	}
	if r.ValuesOnly {
		parts = append(parts, changes(s.Inputs, "value"))
	} else {
		parts = append(parts, changes(s.Inputs, "input"), countOf(s.Formulas, "formula")+" changed")
		moved := countOf(s.Moved, "computed value") + " moved"
		if s.Moved > 0 {
			moved += " (each with its cause)"
		}
		lost := countOf(s.FeaturesLost, "feature") + " lost"
		if s.FeaturesChanged > 0 {
			lost += " (" + grid.FormatNumber(float64(s.FeaturesChanged)) + " changed)"
		}
		if len(r.Fewer) > 0 && s.FeaturesLost == 0 {
			lost += " (fewer of " + countOf(len(r.Fewer), "other kind") + ", below)"
		}
		parts = append(parts, moved, grid.FormatNumber(float64(s.Unexplained))+" unexplained", lost, grid.FormatNumber(float64(s.Unknown))+" unknown")
	}
	if s.MovedRows > 0 {
		parts = append(parts, countOf(s.MovedRows, "row")+" moved")
	}
	parts = append(parts, s.onlyIn()...)
	a.printf("%s%s\n", head, strings.Join(parts, ", "))
	if len(r.Fails) > 0 {
		a.printf("exits 1: %s\n", strings.Join(r.Fails, "; "))
	}
	if r.ValuesOnly {
		a.printf("a CSV file holds values only: formulas, causes and features are not compared\n")
	}
	more := func(n int) {
		if n > againstListed {
			a.printf("  … %s more (--json lists them all)\n", grid.FormatNumber(float64(n-againstListed)))
		}
	}
	section := func(title string, n int) bool {
		if n == 0 {
			return false
		}
		a.printf("%s:\n", title)
		return true
	}
	if section("not compared: which became which cannot be told", len(r.NotCompared)) {
		for _, g := range r.NotCompared[:min(len(r.NotCompared), againstListed)] {
			a.printf("  %s: %s of the old, %s of the new: %s\n", grid.QuoteSheet(g.Sheet), g.Old, g.New, g.Why)
		}
		more(len(r.NotCompared))
	}
	if section("unexplained: values that moved with nothing upstream changed", len(r.Unexplained)) {
		tw := a.table()
		for _, m := range r.Unexplained[:min(len(r.Unexplained), againstListed)] {
			tw.row("  "+withWas(m.Cell, m.Was), change(m.Before, m.After), clipNote(unexplainedNote(m)))
		}
		tw.Flush()
		more(len(r.Unexplained))
	}
	if section("features lost", len(r.FeaturesLost)) {
		tw := a.table()
		for _, f := range r.FeaturesLost[:min(len(r.FeaturesLost), againstListed)] {
			tw.row("  "+f.Kind, clip(f.Where), clipNote(f.What))
		}
		tw.Flush()
		more(len(r.FeaturesLost))
	}
	if section("features changed (not lost)", len(r.FeaturesChanged)) {
		tw := a.table()
		for _, f := range r.FeaturesChanged[:min(len(r.FeaturesChanged), againstListed)] {
			tw.row("  "+f.Kind, clip(f.Where), change(f.Before, f.After))
		}
		tw.Flush()
		more(len(r.FeaturesChanged))
	}
	if len(r.Fewer) > 0 {
		a.printf("fewer (counted, not compared): %s\n", fewerText(r.Fewer))
	}
	var flagged, plain []changedCell
	for _, c := range r.Changed {
		if c.Flag != "" {
			flagged = append(flagged, c)
		} else {
			plain = append(plain, c)
		}
	}
	if section("flagged: formula changes that look like mistakes", len(flagged)) {
		for _, c := range flagged[:min(len(flagged), againstListed)] {
			a.printf("  %s  %s  (%s)\n", withWas(c.Cell, c.Was), change(c.Before, c.After), clipNote(c.Flag))
		}
		more(len(flagged))
	}
	if f := r.Formats; f != nil {
		for _, h := range f.HeaderRows {
			a.printf("formats: new %s looks like the header above it (%s); for the data's look: %s\n", h.Range, h.Header, h.Fix)
		}
		if f.Cells > 0 {
			a.printf("formats: %s unlike %s:\n", countOf(f.Cells, "new cell"), itsColumn(f.Cells))
			tw := a.table()
			listed := 0
			for _, u := range f.Unlike {
				tw.row("  "+u.Range, u.Has+", column "+u.Column)
				listed += u.n
			}
			tw.Flush()
			if f.Cells > listed {
				a.printf("  … %s more\n", grid.FormatNumber(float64(f.Cells-listed)))
			}
		}
	}
	typedFirst(plain, againstListed)
	if section("changed", len(plain)) {
		tw := a.table()
		for _, c := range plain[:min(len(plain), againstListed)] {
			tw.row("  "+withWas(c.Cell, c.Was), c.Kind, change(c.Before, c.After))
		}
		tw.Flush()
		more(len(plain))
	}
	// A large sort can move both a row and a lookup result in every
	// line. Leave those lists to --json, not the results of other edits.
	moved, byRows := r.Moved, 0
	if len(moved) > againstListed && s.MovedRows > 0 {
		moved = nil
		for _, m := range r.Moved {
			if m.rowsOnly {
				byRows++
			} else if len(moved) < againstListed {
				moved = append(moved, m)
			}
		}
	}
	if section("moved, each with its cause", len(moved)) {
		tw := a.table()
		for _, m := range moved[:min(len(moved), againstListed)] {
			tw.row("  "+withWas(m.Cell, m.Was), change(m.Before, m.After), clipNote(m.Cause))
		}
		tw.Flush()
		more(len(r.Moved) - byRows)
	}
	for _, d := range r.Rounded {
		a.printf("%s\n", roundedText(d))
	}
	if section("unknown: values sheets cannot compare", len(r.Unknown)) {
		tw := a.table()
		for _, u := range r.Unknown[:min(len(r.Unknown), againstListed)] {
			tw.row("  "+u.Cell, change(u.Before, u.After), clipNote(u.Why))
		}
		tw.Flush()
		more(len(r.Unknown))
	}
	if len(r.MovedRows) <= againstListed && section("rows moved (as by a sort; not changes)", len(r.MovedRows)) {
		for _, m := range r.MovedRows {
			a.printf("  %s, were %s%s\n", movedRange(m.Sheet, m.To, m.To+m.Rows-1, m.c1, m.c2), strings.TrimPrefix(movedRange(m.Sheet, m.From, m.From+m.Rows-1, m.wasC1, m.wasC2), grid.QuoteSheet(m.Sheet)+"!"), heldNumber(m))
		}
	}
	if section("structure", len(r.Structure)) {
		for _, e := range r.Structure[:min(len(r.Structure), againstListed)] {
			if len(e.Holds) == 1 {
				first := map[bool]string{true: ", first"}[strings.HasPrefix(e.Change, "rows ") || strings.HasPrefix(e.Change, "columns ")]
				a.printf("  %s: %s%s: %s\n", e.Change, clipNote(e.Where), first, diff.CutRow(e.Holds[0].Holds))
				continue
			}
			a.printf("  %s: %s\n", e.Change, clipNote(e.Where))
			for _, h := range e.Holds[:min(len(e.Holds), againstListed)] {
				a.printf("    %s: %s\n", h.At, diff.CutRow(h.Holds))
			}
			if n := len(e.Holds) - againstListed; n > 0 {
				a.printf("    … %s more (--json lists them all)\n", grid.FormatNumber(float64(n)))
			}
		}
		more(len(r.Structure))
	}
	a.printf("check of %s: ", r.File)
	if len(r.Findings) == 0 {
		a.printf("no problems found\n")
	} else {
		a.printf("%s, %s, %s\n", plural(r.Errors, "error"), plural(r.Warnings, "warning"), plural(r.Notes, "note"))
		// The worst first, as check lists them; a file can have thousands.
		fs := append([]checkFinding{}, r.Findings...)
		sort.SliceStable(fs, func(i, j int) bool { return fs[i].Severity > fs[j].Severity })
		tw := a.table()
		for _, f := range fs[:min(len(fs), againstListed)] {
			tw.row(f.Severity.String(), clip(findingCells(f)), grid.Truncate(f.Message, againstFinding))
		}
		tw.Flush()
		more(len(fs))
	}
	if len(r.MovedRows) > againstListed || byRows > 0 {
		also := ""
		if byRows > 0 {
			also = " and " + countOf(byRows, "result") + " that moved with them"
		}
		a.printf("--json lists the moved rows%s\n", also)
	}
}

// typedFirst puts what was typed in before formulas, where there are more
// changes than are listed.
func typedFirst(cs []changedCell, listed int) {
	if len(cs) > listed {
		sort.SliceStable(cs, func(i, j int) bool { return cs[i].Kind != "formula" && cs[j].Kind == "formula" })
	}
}

// table lines up columns, as check's report does, without trailing
// spaces where a line's last column is empty.
type table struct {
	a   *app
	buf bytes.Buffer
	tw  *tabwriter.Writer
}

func (a *app) table() *table {
	t := &table{a: a}
	t.tw = tabwriter.NewWriter(&t.buf, 0, 0, 2, ' ', 0)
	return t
}

func (t *table) row(cells ...string) {
	fmt.Fprintln(t.tw, strings.Join(cells, "\t"))
}

func (t *table) Flush() {
	t.tw.Flush()
	for _, l := range strings.SplitAfter(t.buf.String(), "\n") {
		if l != "" {
			t.a.printf("%s\n", strings.TrimRight(l, " \n"))
		}
	}
}

// unexplainedNote is what text output says beside a value unexplained:
// where it came from, and the cells reading it that held.
func unexplainedNote(m movedValue) string {
	note := m.Note
	if len(m.Held) > 0 {
		cells := strings.Join(m.Held[:min(len(m.Held), causeListed)], ", ")
		if len(m.Held) > causeListed {
			cells += " and " + grid.FormatNumber(float64(len(m.Held)-causeListed)) + " more"
		}
		h := "read by " + cells + ", which holds what it held"
		if len(m.Held) > 1 {
			h = "read by " + cells + ", which hold what they held"
		}
		if note != "" {
			note += "; "
		}
		note += h
	}
	return note
}

func withWas(cell, was string) string {
	if was == "" {
		return cell
	}
	return cell + " (was " + was + ")"
}
