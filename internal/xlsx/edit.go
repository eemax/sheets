package xlsx

import (
	"bytes"
	"errors"
	"fmt"
	"io/fs"
	"os"
	"path/filepath"
	"slices"
	"sort"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/claim"
	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// Editor changes cell contents. It keeps a parsed copy of the workbook so
// callers can look at what is there before writing.
type Editor struct {
	values   bool // of a CSV file, which holds no formats
	filling  bool // Fill gives a value to a cell that has its look
	path     string
	f        *sheetFile
	wb       *grid.Workbook // contents as of opening
	created  bool
	styles   map[string]int // existing style + number format → style id
	unshare  map[string]bool
	extent   map[string]grid.Range // used range per touched sheet
	focused  map[int]addedFocus    // what stands out in charts added, by their number (charthouse.go)
	layouts  map[string]*layout
	patches  *patches
	warnings []string
	data     []byte // the file as opened; nil for a new file
	// thin are the rows of a held workbook, which are not in data then (see
	// thin_next.go), and thinPlain the sheets given a style for cells that have none.
	thin      *thinRows
	thinPlain map[string]bool
	// budget is the time saving may take to compute results; 0: recalcBudget.
	budget time.Duration
	// clocked: the time was up before all results were worked out.
	clocked bool
	// structural is set once rows, columns or sheets were inserted,
	// deleted or renamed.
	structural  bool
	hasDrawings map[string]bool

	// What this session changed, for recomputing stored results (see
	// recalc.go): cells written, formulas an edit of rows, columns or
	// sheets may have changed, and, after such an edit of rows or
	// columns, every formula where it now stands (nil before one; empty
	// when none is left).
	changed   Marks
	entries   Marks // formulas typed, not moved or filled by a table (see table_entries.go)
	recompute map[cellKey]bool
	// shown are the sheets, lower-cased, whose rows or filter were hidden
	// or shown: SUBTOTAL and AGGREGATE read them anew.
	shown map[string]bool
	lines []formulaAt
	// unshared are the formulas unsharing rewrote: excelize marks each
	// one's result as text, so their results are stored again.
	unshared map[cellKey]bool
	// wasEmpty are the cells written this session that were empty before
	// it (where they are now), which recorded styling reaches (see
	// restyleWritten).
	wasEmpty Marks
	// blanks are those of them only left empty so far: the first value
	// written to one is still its first (see typedLook).
	blanks Marks
	// carried are formulas a sort or a move put where they stand that
	// showed an error (or had no result) where they came from: a problem
	// already there, not a new one. spilled are the cells a dynamic array's result fills or
	// leaves: not cells the command wrote, and values it may have moved.
	// Both are for the change report (see effects.go).
	carried map[cellKey]carryKind
	spilled map[cellKey]*spillCell
	// regrown are formulas whose references the session grew as Excel
	// grows them (a table taking in rows written below it), not formulas
	// the command wrote: their results moved downstream (see effects.go).
	regrown map[cellKey]bool
	// merges are sheets' merged cells (by lower-cased name), read when
	// first needed; whatever merges, unmerges or moves cells drops them.
	merges map[string][]grid.Range

	sheetsChanged bool
	// Appending an intact sheet with compatible calculation settings
	// leaves existing models in place, unlike other structural edits.
	appendedSheet bool
	// legacy are the legacy array formulas where they stand now, by
	// anchor (see legacyArrays); nil until first needed.
	legacy map[cellKey]grid.Range
	// brokenArrays are legacy array formulas a write into their range
	// broke: their results are not stored.
	brokenArrays []cellKey
	// whatIfGone are the what-if data tables cleared, by their sheet and
	// cells as read (see whatIfOn).
	whatIfGone map[string][]grid.Range
	// dropped notes, after saving, why a formula got no stored result,
	// or what its error means.
	dropped map[cellKey]string
	// entered numbers the dynamic arrays entered this session, in order, and
	// inWay notes the cells written into an array's results (see spill.go).
	entered     map[cellKey]int
	enteredLast int
	// blocked tells, of the dynamic arrays laid out this session, which show
	// #SPILL!.
	blocked map[cellKey]bool
	inWay   []cellInWay
	run     *StyleRun
	st      *styler // for targeted styling (see styling.go)

	// What new cells take from their neighbours (see looks_full.go): the
	// rows inserted or added to an Excel table; the cells first written
	// this session that were empty; the block a table was last extended
	// over, by lower-cased sheet; and what was read of the rows as opened.
	// notes are what Excel does by itself that the session did, and
	// looks what the change report says of new cells, after saving.
	xf       *xfs
	newRows  map[cellKey]newLine
	typed    map[cellKey]*typedCell
	dates    dateFormulas
	typedAs  typedAs
	appended map[string]grid.Range
	// settled are the rows new, and handed the cells written, before the
	// full editor took over.
	settled  map[cellKey]bool
	handed   Marks
	did      []string
	given    []Given // see Effects.Given
	hid      bool
	looks    []NewLook
	apart    []Apart
	unfilled []Apart
	// ownFmt are the values written that came with a format of their own,
	// and the style each left its cell; kept, those of them their cell does
	// not show as typed (see kept.go).
	ownFmt map[cellKey]ownValue
	kept   []Kept
	// asText are the numbers and dates typed into cells formatted as text.
	asText   map[cellKey]Kept
	rowLooks map[string]map[int]*rowLook
	styledTo map[string]map[int]int

	// views is what View changed of what sheets hide and filter.
	views map[string]*shown
	// edits counts the session's changes to contents; res are the results
	// worked out as of resAt changes, and calcWB the workbook they were
	// worked out in.
	edits       int
	res         *calcResult
	resAt       int
	resFormulas map[cellKey]*formulaAt
	calcWB      *grid.Workbook // the workbook as it stood after calcAt changes
	calcAt      int
	// reads is what the formulas read when it was opened, where that is known.
	reads *reading
	// parts are the sheets' parts as opened, by name.
	parts map[string]string
	// loose has the file written for the next command of a run (see loose.go).
	loose bool

	// lineOps are the rows, columns and sheets inserted, deleted or
	// renamed, and out the file as last rendered, for the change report
	// (see effects.go).
	lineOps      []LineOp
	hiddenBefore *BeforeDeletion // sheets with hidden cells as opened (see effects.go)
	went         []Went          // and with them all else that moved cells (see went.go)
	nameOps      []NameOp
	out          []byte
	// earlier is what the session did before it settled its edits (see
	// settleEdits), and opened the file it began with.
	earlier []Effects
	opened  *openedFile
}

// OpenEditor opens path for editing, or starts a new workbook when the file
// does not exist and create is set.
func OpenEditor(path string, create bool) (*Editor, error) {
	data, err := readFile(path)
	if err == nil {
		return OpenEditorData(path, data)
	}
	if !errors.Is(err, fs.ErrNotExist) || !create {
		return nil, err
	}
	e := &Editor{path: path, styles: map[string]int{}, unshare: map[string]bool{}, extent: map[string]grid.Range{}, patches: newPatches(), hasDrawings: map[string]bool{}}
	e.f = plainFile(newExcelize(path))
	e.wb = &grid.Workbook{Format: "xlsx", Formats: []grid.Format{{}}}
	e.created = true
	return e, nil
}

// openExcelize opens a package with excelize, its conditional formats
// held aside (see linefix.go).
func (e *Editor) openExcelize(data []byte) (*excelize.File, error) {
	if err := editLimit(e.wb); err != nil {
		return nil, err
	}
	if err := checkCellExtensions(e.wb, e.layouts); err != nil {
		return nil, err
	}
	which, styled := map[string]bool{}, map[string]bool{}
	for name, l := range e.layouts {
		if l.styled || len(l.rows) > 0 {
			styled[name] = true
		}
		if l.conds {
			which[name] = true
		}
	}
	stripped, held, parts, err := holdConds(data, which, styled, len(e.thinPlain) > 0)
	if err != nil {
		return nil, err
	}
	e.patches.conds, e.parts = held, parts
	return OpenExcelize(stripped)
}

// mergedAt finds the merged cells a cell lies hidden in: inside, not their
// top-left cell.
func (e *Editor) mergedAt(sheet string, row, col int) (grid.Range, bool, error) {
	key := strings.ToLower(sheet)
	ms, ok := e.merges[key]
	if !ok {
		list, err := e.f.GetMergeCells(sheet, true)
		if err != nil {
			return grid.Range{}, false, err
		}
		for _, m := range list {
			if r, err := grid.ParseRange(m.GetStartAxis() + ":" + m.GetEndAxis()); err == nil {
				ms = append(ms, r)
			}
		}
		if e.merges == nil {
			e.merges = map[string][]grid.Range{}
		}
		e.merges[key] = ms
	}
	return hiddenIn(ms, row, col)
}

// hiddenIn finds the merged cells, of ms, a cell lies hidden in.
func hiddenIn(ms []grid.Range, row, col int) (grid.Range, bool, error) {
	for _, m := range ms {
		if m.Contains(row, col) && (row != m.R1 || col != m.C1) {
			return m, true, nil
		}
	}
	return grid.Range{}, false, nil
}

// hiddenByMerge refuses a value for a cell merged cells hide, which Excel
// cannot show (and excelize would write into their first cell).
func hiddenByMerge(sheet string, row, col int, m grid.Range) error {
	return fmt.Errorf("%s lies inside merged cells %s, which show only %s: write to %s, or unmerge them first (sheets style <file> %s unmerge)",
		grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}), m, grid.CellName(m.R1, m.C1), grid.CellName(m.R1, m.C1),
		cliRange(sheet, m))
}

// dropMerges forgets the merged cells read, after cells merged, unmerged
// or moved.
func (e *Editor) dropMerges() { e.merges = nil }

// Created reports whether the editor started a new file.
func (e *Editor) Created() bool { return e.created }

// Workbook returns the contents as they were when the file was opened.
func (e *Editor) Workbook() *grid.Workbook { return e.wb }

// EnsureSheet returns the actual name of the sheet, creating it if needed.
// A brand-new file's placeholder sheet is renamed instead of kept.
func (e *Editor) EnsureSheet(name string) (string, bool, error) {
	if s := e.wb.Sheet(name); s != nil {
		return s.Name, false, nil
	}
	if e.wb.ChartSheet(name) {
		return "", false, e.wb.NoWorksheet(name)
	}
	if e.created && len(e.wb.Sheets) == 0 {
		first := e.f.GetSheetName(0)
		if err := e.f.SetSheetName(first, name); err != nil {
			return "", false, fmt.Errorf("sheet name %q: %w", name, err)
		}
	} else if existing, _ := e.tabName(name); existing != "" {
		return "", false, fmt.Errorf("sheet %q is not a worksheet", existing)
	} else if _, err := e.f.NewSheet(name); err != nil {
		return "", false, fmt.Errorf("sheet name %q: %w", name, err)
	}
	e.wb.Sheets = append(e.wb.Sheets, grid.NewSheet(name))
	e.recordSheet(name, "")
	e.arrived(e.waiting(name))
	return name, true, nil
}

// checkFormula finds what Excel would not take of a formula, or not open.
func checkFormula(v input.Value) error {
	if v.Entered {
		if err := formula.Enterable(v.Formula); err != nil {
			return err
		}
	}
	return formula.Check(v.Formula)
}

// in1904 is a value as a workbook that counts days from 1904 holds it, where it does. One
// before that day it has no number for: a text, as typed.
func in1904(v input.Value, date1904 bool) input.Value {
	if !date1904 || v.Kind != grid.Number || v.Fmt.Kind != grid.Date && v.Fmt.Kind != grid.DateTime {
		return v
	}
	if v.Before1904() {
		text := v.Typed
		if text == "" {
			text = strings.TrimSpace(engine.FormatNumber(v.Num, AsTyped(v.Fmt), false))
		}
		return input.Value{Kind: grid.Text, Text: text, Old: true}
	}
	v.Num -= 1462 // days between the two
	return v
}

// Set writes one value. Typed values (dates, percentages, currency) get the
// house number format while the rest of the cell's style is kept.
func (e *Editor) Set(sheet string, row, col int, v input.Value) error {
	v = v.InBook()
	if err := onSheet(sheet, row, col); err != nil {
		return err
	}
	if err := e.checkPivot(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}); err != nil {
		return err
	}
	e.ready(sheet)
	v = in1904(v, e.wb.Date1904)
	e.typedAs.note(sheet, row, col, v.Num, v.Typed)
	if v.Formula != "" {
		if err := checkFormula(v); err != nil {
			return fmt.Errorf("%s: %w", grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}), formula.Explain(v.Formula, err))
		}
	}
	if m, ok, err := e.mergedAt(sheet, row, col); err != nil {
		return err
	} else if ok {
		if v.IsEmpty() {
			return nil // as it is: merged cells show only their first
		}
		return hiddenByMerge(sheet, row, col, m)
	}
	if v.IsEmpty() {
		if a, ok := e.filledBy(sheet, row, col); ok {
			ref := grid.QuoteSheet(sheet) + "!"
			why := fmt.Sprintf(" holds part of the result of the dynamic array formula in %s and is as it was; clear %s to empty it", ref+a, a)
			if !slices.ContainsFunc(e.warnings, func(w string) bool { return strings.HasSuffix(w, why) }) { // once for an array
				e.warnings = append(e.warnings, ref+grid.CellName(row, col)+why)
			}
			return nil
		}
	}
	if err := e.leaveLegacy(sheet, row, col); err != nil {
		return err
	}
	if err := e.unshareFormulas(sheet, row, col); err != nil {
		return err
	}
	cell := grid.CellName(row, col)
	k := keyOf(sheet, row, col)
	seen := e.changed.has(k) || e.handed.has(k)
	e.noteFresh(sheet, row, col)
	if err := e.clearSpill(sheet, row, col); err != nil {
		return err
	}
	if !v.IsEmpty() {
		if err := e.yieldSpill(sheet, row, col); err != nil {
			return err
		}
	}
	var err error
	switch {
	case v.Formula != "":
		err = e.setFormula(sheet, cell, v.Formula, v.Plain)
	case v.Kind == grid.Empty:
		err = e.f.SetCellDefault(sheet, cell, "")
	case v.Kind == grid.Text:
		err = setText(e.f, sheet, cell, v.Text)
	case v.Kind == grid.Bool:
		err = e.f.SetCellBool(sheet, cell, v.Bool)
	case v.Kind == grid.Number:
		err = e.setNumber(sheet, cell, v.Num)
	}
	if err != nil {
		return fmt.Errorf("%s: %w", grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}), err)
	}
	first := !seen || e.blanks.has(k)
	e.touch(sheet, row, col)
	if v.IsEmpty() && first && e.wasEmpty.has(k) {
		e.blanks.add(k, sheet)
	}
	if !v.IsEmpty() {
		e.grow(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col})
	}
	e.noteEntry(k, v)
	return e.typedLook(sheet, row, col, v, first)
}

// setFormula stores a formula as Excel expects it: newer functions get their
// _xlfn. prefix, and formulas returning arrays become dynamic array
// formulas that spill, but a copy of a plain one.
func (e *Editor) setFormula(sheet, cell, text string, plain bool) error {
	stored := formula.ToFile(text)
	// Clear first: excelize keeps a stale cached value otherwise.
	if err := e.f.SetCellDefault(sheet, cell, ""); err != nil {
		return err
	}
	dynamic := !plain && dynamicFormula(stored, sheet, e.definedAs)
	if !dynamic {
		stored = withoutAt(stored)
	}
	var opts []excelize.FormulaOpts
	if dynamic {
		opts = arrayOver(cell)
	}
	if err := e.f.SetCellFormula(sheet, cell, stored, opts...); err != nil {
		return err
	}
	if dynamic || e.wasDynamic(sheet, cell) {
		e.patches.markCell(sheet, cell, dynamic)
	}
	if dynamic {
		e.enteredArray(sheet, cell)
	}
	return nil
}

func (e *Editor) wasDynamic(sheet, cell string) bool {
	if e.patches.dynamic[sheet][cell] {
		return true
	}
	row, col, _ := grid.ParseCell(cell)
	if lay := e.layouts[sheet]; lay != nil {
		_, ok := lay.spills[[2]int{row, col}]
		return ok
	}
	return false
}

// clearSpill empties the old result of a dynamic array formula before its
// anchor cell is overwritten; otherwise the spilled values would stay
// behind as constants.
func (e *Editor) clearSpill(sheet string, row, col int) error {
	if cell := grid.CellName(row, col); e.patches.dynamic[sheet][cell] {
		e.patches.markCell(sheet, cell, false) // entered this session
	}
	lay := e.layouts[sheet]
	if lay == nil {
		return nil
	}
	spill, ok := lay.spills[[2]int{row, col}]
	if !ok {
		return nil
	}
	delete(lay.spills, [2]int{row, col})
	delete(lay.wide, [2]int{row, col})
	e.patches.markCell(sheet, grid.CellName(row, col), false)
	s := e.wb.Sheet(sheet)
	var err error
	s.Each(spill, func(r, c int, cell *grid.Cell) {
		if err == nil && (r != row || c != col) && cell.Formula == "" {
			e.dropMeta(sheet, r, c)
			err = e.f.SetCellDefault(sheet, grid.CellName(r, c), "")
			e.touch(sheet, r, c)
		}
	})
	return err
}

// Warnings lists problems noticed while editing that did not stop it.
func (e *Editor) Warnings() []string { return e.warnings }

// grow extends the recorded used range of a sheet.
func (e *Editor) grow(sheet string, r grid.Range) {
	ext, ok := e.extent[sheet]
	if !ok {
		ext = grid.Range{R1: 1, C1: 1}
		if s := e.wb.Sheet(sheet); s != nil {
			ext = s.Used()
		}
	}
	e.extent[sheet] = ext.Union(r)
}

// applyNumFmt swaps the number format of a cell, keeping its other style.
func (e *Editor) applyNumFmt(sheet, cell, code string) error {
	cur, err := e.f.GetCellStyle(sheet, cell)
	if err != nil {
		return err
	}
	id, err := e.withNumFmt(cur, code)
	if err != nil {
		return fmt.Errorf("%s: keeping its style while setting the number format: %w", cell, err)
	}
	return e.setCellStyle(sheet, cell, cell, id)
}

// generalNumFmt tells whether a cell shows numbers in the General format.
func (e *Editor) generalNumFmt(sheet, cell string) (bool, error) {
	id, err := e.f.GetCellStyle(sheet, cell)
	if err != nil {
		return false, err
	}
	st, err := CellStyle(e.f.beside(), id)
	if err != nil {
		return false, err
	}
	if st.CustomNumFmt != nil {
		return *st.CustomNumFmt == "" || strings.EqualFold(*st.CustomNumFmt, "General"), nil
	}
	return st.NumFmt == 0, nil
}

// unshareFormulas rewrites a sheet's filled-down (shared) formulas as plain
// formulas before the first edit that touches one. excelize drops every
// formula of a shared group when its first cell is overwritten.
func (e *Editor) unshareFormulas(sheet string, row, col int) error {
	s := e.wb.Sheet(sheet)
	if s == nil || e.unshare[s.Name] {
		return nil
	}
	if c := s.At(row, col); c == nil || !c.Shared {
		return nil
	}
	return e.unshareSheet(s.Name)
}

func (e *Editor) unshareSheet(sheet string) error {
	s := e.wb.Sheet(sheet)
	if s == nil || e.unshare[s.Name] {
		return nil
	}
	e.unshare[s.Name] = true
	e.ownShared(s)
	type fc struct {
		row, col int
		f        string
	}
	var cells []fc
	s.Each(s.Used(), func(r, c int, cell *grid.Cell) {
		if cell.Shared {
			cells = append(cells, fc{r, c, cell.Formula})
			cell.Unprefixed = false // rewritten as Excel stores it
		}
	})
	// Children first: a group's anchor is its top-left cell, and rewriting
	// it first would erase the children.
	sort.Slice(cells, func(i, j int) bool {
		if cells[i].row != cells[j].row {
			return cells[i].row > cells[j].row
		}
		return cells[i].col > cells[j].col
	})
	if e.unshared == nil {
		e.unshared = map[cellKey]bool{}
	}
	for _, c := range cells {
		if err := e.f.SetCellFormula(sheet, grid.CellName(c.row, c.col), formula.ToFile(c.f)); err != nil {
			return err
		}
		e.unshared[keyOf(sheet, c.row, c.col)] = true
	}
	return nil
}

// Clear empties every cell of a sheet's used range, including styles and
// merges.
func (e *Editor) Clear(sheet string) error {
	s := e.wb.Sheet(sheet)
	if s == nil {
		return nil
	}
	if err := e.checkPivot(sheet, grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols}); err != nil {
		return err
	}
	if ts := e.tablesOn(sheet); len(ts) > 0 {
		return fmt.Errorf("%s holds Excel table %s, which clearing would leave without its header; write into it, or use another sheet", grid.QuoteSheet(sheet), ts[0])
	}
	used := s.Used()
	if used.Empty() {
		return nil
	}
	var err error
	s.Each(used, func(r, c int, _ *grid.Cell) {
		if err == nil {
			err = e.f.SetCellDefault(sheet, grid.CellName(r, c), "")
			e.touch(sheet, r, c)
		}
	})
	if err != nil {
		return err
	}
	for _, m := range s.Merges {
		if err := e.f.UnmergeCell(sheet, grid.CellName(m.R1, m.C1), grid.CellName(m.R2, m.C2)); err != nil {
			return err
		}
	}
	e.dropMerges()
	e.extent[sheet] = grid.Range{R1: 1, C1: 1}
	for cell := range e.patches.dynamic[sheet] {
		e.patches.markCell(sheet, cell, false)
	}
	if lay := e.layouts[sheet]; lay != nil {
		for anchor := range lay.spills {
			e.patches.markCell(sheet, grid.CellName(anchor[0], anchor[1]), false)
		}
		lay.spills, lay.wide = map[[2]int]grid.Range{}, nil
		e.patches.plainCols[sheet] = true
		return stripStyles(e.f, sheet, lay)
	}
	return nil
}

// whenExcel completes why a formula has no stored result with when Excel
// gives it one: on open, as sheets tells it to recalculate, but for a
// link to another workbook only once that workbook is at hand.
func whenExcel(note string) string {
	switch {
	case note == iterateNote || strings.Contains(note, whatIfNote):
		return note
	case strings.HasPrefix(note, "circular reference") || strings.Contains(note, "Excel computes it") || strings.Contains(note, "Excel updates it") || strings.Contains(note, "#NAME?"):
		return note
	case strings.Contains(note, "another workbook"):
		return note + whenLinked
	}
	return note + "; Excel computes it on open"
}

// whenLinked says when Excel updates a link to another workbook.
const whenLinked = "; Excel updates it when that workbook is at hand and links are allowed (Data › Edit Links)"

// Evaluate is the value a cell holds after this session's edits: for a
// formula, the result saving would store. Formula errors are Error cells.
// ok is false when there is none; note then says why.
func (e *Editor) Evaluate(sheet string, row, col int) (v grid.Cell, note string, ok bool) {
	res, err := e.results()
	if err != nil {
		return grid.Cell{}, err.Error(), false
	}
	if rg, in := e.whatIfIn(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}); in {
		if res.dropped[keyOf(sheet, rg.R1, rg.C1)] == "" {
			if v := e.wb.Sheet(sheet).Get(row, col); !v.Pending && v.Kind != grid.Empty {
				return v, "", true
			}
		}
		return grid.Cell{}, whatIfNote, false
	}
	if res.unsure[keyOf(sheet, row, col)] {
		return grid.Cell{}, whenExcel(res.dropped[keyOf(sheet, row, col)]), false
	}
	if v, ok := res.results[strings.ToLower(sheet)][grid.CellName(row, col)]; ok {
		note := res.dropped[keyOf(sheet, row, col)]
		if v.Kind == grid.Empty {
			note = whenExcel(note)
		}
		return v, note, v.Kind != grid.Empty
	}
	// A formula not reached by this session's changes: the result the
	// file stores, if it holds one.
	if f := e.formulaThen(sheet, row, col); f != nil {
		if f.unprefixed {
			return grid.Cell{}, unprefixedNote(f.text), false
		}
		if f.pending || f.stored.Kind == grid.Empty {
			return grid.Cell{}, "Excel computes it on open", false
		}
		return f.stored, "", true
	}
	// A value.
	if wb, err := e.stateNow(); err == nil {
		if s := wb.Sheet(sheet); s != nil {
			c := s.Get(row, col)
			return grid.Cell{Kind: c.Kind, Num: c.Num, Text: c.Text, Bool: c.Bool}, "", true
		}
	}
	return grid.Cell{}, "no such sheet", false
}

// formulaThen is the formula of a cell as the results were worked out, nil for none.
func (e *Editor) formulaThen(sheet string, row, col int) *formulaAt {
	if !e.res.still {
		return e.resFormulas[keyOf(sheet, row, col)]
	}
	if s := e.wb.Sheet(sheet); s != nil {
		if c := s.At(row, col); c != nil && c.Formula != "" {
			return formulaOf(e.wb, s, row, col, c)
		}
	}
	return nil
}

// Save writes the workbook atomically, or with dryRun only works out what
// would change (warnings included). Excel and LibreOffice are told to
// recalculate on open, since cached formula results may now be stale.
func (e *Editor) Save(dryRun bool) error {
	b := held(e.path)
	if e.thin != nil {
		st, err := e.thinNext()
		if err == nil && b.files {
			if st.data, st.texts, err = st.splice(); err == nil && dryRun {
				err = wouldSave(e.path, st.data, st.texts)
			}
			e.out = st.data
		}
		if err == nil && !dryRun {
			b.put(st)
		}
		return err
	}
	e.loose = b != nil && !dryRun
	buf, err := e.Render()
	if err != nil {
		return err
	}
	if dryRun {
		return wouldSave(e.path, buf, nil)
	}
	if b != nil {
		b.thin.wrote()
		b.put(newLoose(buf).from(e.res))
		return nil
	}
	return writeAtomic(e.path, buf)
}

// Render works out the file as Save would write it, results stored and
// warnings noted.
func (e *Editor) Render() ([]byte, error) {
	if e.thin != nil {
		e.thin.whole("the file is asked for in the midst of the act")
		return nil, errThin
	}
	list, p, err := e.written()
	if err != nil {
		return nil, err
	}
	buf, err := zipped(list, p, e.loose)
	if err != nil {
		return nil, err
	}
	if buf, err = settleCharts(e.data, buf, e.focused, trailOf(e.went)); err != nil {
		return nil, err
	}
	e.warnings = append(e.warnings, e.patches.renameNotes()...)
	if e.structural && e.data != nil && e.mayRefer(list) {
		before, err1 := ReadBytes(e.data)
		after, _, _, err2 := pkgOf(list).parse()
		if err1 == nil && err2 == nil {
			e.warnOfRefs(before, after)
		}
	}
	// A following line can reuse the part numbers of a deleted
	// sheet. Make the same numbers available as after a disk save.
	for _, op := range e.lineOps {
		if op.Gone {
			if buf, err = cleanWritten(e.data, buf, nil); err != nil {
				return nil, err
			}
			break
		}
	}
	e.out = buf
	return buf, nil
}

// warnOfRefs says which formulas lost what they refer to.
func (e *Editor) warnOfRefs(before, after *grid.Workbook) {
	if refs := newRefErrors(before, after); len(refs) > 0 {
		e.warnings = append(e.warnings, fmt.Sprintf("%s now %s #REF! (a reference pointed into what was removed): %s",
			countOf(len(refs), "formula"), map[bool]string{true: "contains", false: "contain"}[len(refs) == 1], strings.Join(refs[:min(len(refs), 10)], ", ")))
	}
}

// written ends the edits, works out the results to store, and gives the parts of the
// file with all that in them.
func (e *Editor) written() ([]zipPart, *pkg, error) {
	on := true
	if err := e.f.beside().SetCalcProps(&excelize.CalcPropsOptions{FullCalcOnLoad: &on}); err != nil {
		return nil, nil, err
	}
	if err := e.growAll(); err != nil {
		return nil, nil, err
	}
	if err := e.qualifyWritten(); err != nil {
		return nil, nil, err
	}
	own := e.stillOwn()
	if err := e.restyleWritten(); err != nil {
		return nil, nil, err
	}
	if err := e.settleOwn(own); err != nil {
		return nil, nil, err
	}
	if err := e.formatDates(); err != nil {
		return nil, nil, err
	}
	if err := e.fixTables(); err != nil {
		return nil, nil, err
	}
	if err := e.recalc(); err != nil {
		return nil, nil, err
	}
	e.looks = e.newLooks()
	// Set after the results, which can fill the cells an array spills into.
	e.patches.dimensions = map[string]grid.Range{}
	for sheet, ext := range e.extent {
		if ext.Empty() {
			ext = grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}
		}
		e.patches.dimensions[strings.ToLower(sheet)] = ext
	}
	e.patches.stamp = true
	if e.thin != nil {
		e.thin.noteLoaded(e)
	}
	e.finishNotes()
	return patched(e.f.beside(), e.patches)
}

// mayRefer tells whether a formula of the workbook as written, the parts of
// list, may hold a #REF!: one says so, or a filled-down one gives it where it
// stands. Reading the workbook to look for them takes as long as the edit.
func (e *Editor) mayRefer(list []zipPart) bool {
	for _, zp := range list {
		if strings.HasSuffix(zp.name, ".xml") && bytes.Contains(zp.data, []byte("#REF!")) {
			return true
		}
	}
	found := false
	for _, s := range e.wb.Sheets {
		s.Each(s.Used(), func(_, _ int, c *grid.Cell) {
			found = found || c.Shared && strings.Contains(c.Formula, "#REF!")
		})
	}
	return found
}

func countOf(n int, word string) string {
	if n == 1 {
		return "1 " + word
	}
	return fmt.Sprintf("%d %ss", n, word)
}

// Journal, when set, is told about every file sheets replaces, with its
// previous contents (nil when it did not exist). The CLI keeps an undo
// history with it.
var Journal func(path string, before, after []byte)

func save(f *excelize.File, path string, pt *patches) error {
	buf, err := serialize(f, pt)
	if err != nil {
		return err
	}
	return writeAtomic(path, buf)
}

// wouldSave tells what the guard would say to a save, for a dry run.
func wouldSave(path string, buf []byte, known map[uint32][]byte) error {
	if b := held(path); b != nil && !b.files {
		return nil
	}
	before, err := os.ReadFile(path)
	if err != nil {
		before = nil
	}
	if buf, err = guard(path, before, buf, known); err != nil {
		return err
	}
	return readsBack(before, buf)
}

func writeAtomic(path string, buf []byte) error { return writeKnown(path, buf, nil) }

// writeKnown is writeAtomic with parts of the file for the guard (see guard).
func writeKnown(path string, buf []byte, known map[uint32][]byte) error {
	return writeChecked(path, buf, known, false)
}

// CreateFile checks a converted workbook just as an edit, but refuses to replace any file.
func CreateFile(path string, data []byte) error { return writeChecked(path, data, nil, true) }

func writeChecked(path string, buf []byte, known map[uint32][]byte, fresh bool) error {
	if b := held(path); b != nil {
		b.put(newLoose(buf))
		return nil
	}
	dir := filepath.Dir(path)
	if _, err := os.Stat(dir); err != nil {
		return fmt.Errorf("cannot write %s: %w", path, err)
	}
	if isLoose(buf) { // made of parts of one a run holds
		var err error
		if buf, err = tight(buf); err != nil {
			return err
		}
	}
	saving := claim.Save
	if fresh {
		saving = claim.SaveNew
	}
	// Check under the claim, against the actual file (never interpret a
	// new, zero-length CSV as an unchanged file). Stop before the swap
	// and the journal together, so the last undo still matches its file.
	empty := errors.New("nothing changed")
	err := saving(path, func(before []byte) ([]byte, error) {
		out, err := guard(path, before, buf, known)
		if err == nil {
			if !fresh && SameSave(path, before, out) {
				return nil, empty
			}
			err = readsBack(before, out)
		}
		return out, err
	}, func(before, after []byte) {
		if Journal != nil {
			Journal(path, before, after)
		}
	})
	if err == empty {
		return nil
	}
	return err
}

// Close releases resources.
func (e *Editor) Close() error { return e.f.Close() }

// SetArray enters a legacy array formula (as with Ctrl+Shift+Enter) over
// a range anchored at its first cell, stored as Excel stores it: functions
// get their prefixes. Its result is laid out over the range when saved.
func (e *Editor) SetArray(sheet string, rg grid.Range, text string) error {
	if err := e.checkPivot(sheet, rg); err != nil {
		return err
	}
	if err := formula.Check(text); err != nil {
		return fmt.Errorf("%s: %w", grid.FormatRef(sheet, rg), formula.Explain(text, err))
	}
	if err := e.unshareFormulas(sheet, rg.R1, rg.C1); err != nil {
		return err
	}
	cell := grid.CellName(rg.R1, rg.C1)
	e.noteFresh(sheet, rg.R1, rg.C1)
	if err := e.f.SetCellFormula(sheet, cell, formula.ToFile(text), arrayOver(rg.String())...); err != nil {
		return err
	}
	e.patches.markCell(sheet, cell, false)
	e.legacyArrays()[keyOf(sheet, rg.R1, rg.C1)] = rg
	e.touch(sheet, rg.R1, rg.C1)
	return nil
}

// leaveLegacy makes way for a write into a legacy array formula's range
// (entered with Ctrl+Shift+Enter). Its first cell: the array goes, its
// formula replaced, and the cells that held the rest of its result are
// cleared. Another cell: Excel refuses to change part of an array, and so
// does sheets.
func (e *Editor) leaveLegacy(sheet string, row, col int) error {
	arrays := e.legacyArrays()
	k := keyOf(sheet, row, col)
	if rg, ok := arrays[k]; ok {
		delete(arrays, k)
		var err error
		if s := e.wb.Sheet(sheet); s != nil && rg.Rows()*rg.Cols() > 1 && !e.structural {
			for r := rg.R1; r <= rg.R2 && err == nil; r++ {
				for c := rg.C1; c <= rg.C2 && err == nil; c++ {
					if r == row && c == col || s.Get(r, c).Formula != "" {
						continue
					}
					err = e.f.SetCellDefault(sheet, grid.CellName(r, c), "")
					e.touch(sheet, r, c)
				}
			}
		}
		return err
	}
	if rg, ok := e.legacyArrayIn(sheet, row, col); ok {
		return partOfArray(grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col})+" lies inside", sheet, rg,
			"write its first cell, "+grid.CellName(rg.R1, rg.C1)+", or clear the whole of "+rg.String()+" first")
	}
	at := grid.Range{R1: row, C1: col, R2: row, C2: col}
	if rg, ok := e.whatIfIn(sheet, at); ok {
		return partOfWhatIf(grid.FormatRef(sheet, at)+" lies inside", sheet, rg, "clear the whole of "+rg.String()+" first")
	}
	return nil
}

// partOfArray is the refusal of an edit that would change part of a
// legacy array formula's range, as Excel refuses it.
func partOfArray(what, sheet string, rg grid.Range, instead string) error {
	return fmt.Errorf("%s the array formula %s (entered with Ctrl+Shift+Enter), and Excel does not change part of an array: %s",
		what, grid.FormatRef(sheet, rg), instead)
}

// checkArrays refuses a range edit (clear, copy, move: verb) that takes in
// part of a legacy array formula's range: Excel changes an array whole or
// not at all. whole tells what to do with an array it takes in entirely:
// ok, or an error.
func (e *Editor) checkArrays(sheet string, r grid.Range, verb string, whole func(rg grid.Range) error) error {
	for _, rg := range e.arraysOn(sheet) {
		if rg.Intersect(r).Empty() {
			continue
		}
		if !within([]grid.Range{rg}, r) {
			return partOfArray(grid.FormatRef(sheet, r)+" takes in part of", sheet, rg, verb+" all of "+rg.String()+", or none of it")
		}
		if whole != nil {
			if err := whole(rg); err != nil {
				return err
			}
		}
	}
	return e.checkWhatIf(sheet, r, verb)
}

// dropArrays forgets the legacy array formulas a range takes in whole
// (cleared, or written over).
func (e *Editor) dropArrays(sheet string, r grid.Range) {
	k := strings.ToLower(sheet)
	arrays := e.legacyArrays()
	for at, rg := range arrays {
		if at.sheet == k && within([]grid.Range{rg}, r) {
			delete(arrays, at)
		}
	}
	e.dropWhatIf(sheet, r)
}

// cutsArray refuses an insert or delete of rows (or columns) that cuts
// through a legacy array formula's range, as Excel refuses it: inserting
// inside it, or deleting part of it. lo..hi are the lines deleted, or
// lo the line inserted before (hi < lo).
func (e *Editor) cutsArray(sheet string, cols bool, lo, hi int) error {
	for _, rg := range e.arraysOn(sheet) {
		if rg.Rows()*rg.Cols() < 2 {
			continue
		}
		if err := linesCut(sheet, rg, cols, lo, hi); err != nil {
			return err
		}
	}
	return nil
}

// linesCut is cutsArray for one array.
func linesCut(sheet string, rg grid.Range, cols bool, lo, hi int) error {
	first, last, kind := rg.R1, rg.R2, "rows"
	if cols {
		first, last, kind = rg.C1, rg.C2, "columns"
	}
	switch {
	case hi < lo && first < lo && lo <= last:
		return partOfArray("inserting "+kind+" there would cut through", sheet, rg, "insert "+kind+" above or below it instead")
	case hi >= lo && lo <= last && hi >= first && (lo > first || hi < last):
		return partOfArray("deleting those "+kind+" would cut through", sheet, rg, "delete all of its "+kind+", or none of them")
	}
	return nil
}

// arraysOn lists a sheet's legacy array formulas, top to bottom and left
// to right.
func (e *Editor) arraysOn(sheet string) []grid.Range {
	k := strings.ToLower(sheet)
	var out []grid.Range
	for at, rg := range e.legacyArrays() {
		if at.sheet == k {
			out = append(out, rg)
		}
	}
	sort.Slice(out, func(i, j int) bool {
		if out[i].R1 != out[j].R1 {
			return out[i].R1 < out[j].R1
		}
		return out[i].C1 < out[j].C1
	})
	return out
}

// rewriteFormula writes a formula's new text where it stands (its
// references moved, say): a legacy array formula anchored there stays one,
// over its range. Only for a formula rewritten in place: the arrays are
// tracked where they stand now.
func (e *Editor) rewriteFormula(sheet string, row, col int, text string) error {
	cell := grid.CellName(row, col)
	if rg, legacy := e.legacyArrays()[keyOf(sheet, row, col)]; legacy {
		if err := e.f.SetCellDefault(sheet, cell, ""); err != nil {
			return err
		}
		return e.f.SetCellFormula(sheet, cell, formula.ToFile(text), arrayOver(rg.String())...)
	}
	if lay := e.layouts[sheet]; lay != nil {
		if sp, ok := lay.spills[[2]int{row, col}]; ok {
			// A dynamic array keeps the range its result fills, until it
			// is computed again: its old result there is its own, not in
			// its way.
			if err := e.f.SetCellDefault(sheet, cell, ""); err != nil {
				return err
			}
			if err := e.f.SetCellFormula(sheet, cell, formula.ToFile(text), arrayOver(sp.String())...); err != nil {
				return err
			}
			e.patches.markCell(sheet, cell, true)
			return nil
		}
	}
	// Otherwise as it was: a dynamic array as one, any other formula plain.
	return e.putBack(sheet, cell, text, e.wasDynamic(sheet, cell))
}
