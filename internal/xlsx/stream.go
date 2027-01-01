package xlsx

import (
	"archive/zip"
	"bytes"
	"errors"
	"fmt"
	"io"
	"maps"
	"regexp"
	"slices"
	"sort"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/work"
)

// A StreamEditor edits a large workbook without loading its sheets into
// excelize, which takes seconds and gigabytes for a sheet of a few hundred
// thousand rows. It keeps the edits it is given (cells written, rows
// inserted or deleted, tables extended) and applies them when saving, in
// one pass over each sheet they touch; the package's other parts are
// copied as they are. Formula results are computed from the parsed cells
// (see stream_calc.go).
//
// It does the edits large files mostly get: setting cells and rows, a sort
// of plain rows (see stream_sort.go), and filters (see stream_filter.go). For
// anything else it returns errUpgrade, and the caller (see Auto) hands
// the work to the full editor.

// errUpgrade means the streaming editor does not do what was asked.
var errUpgrade = errors.New("needs the full editor")

// streamOp is a change of rows, in the order made.
type streamOp struct {
	// For deletions from the bottom of one sheet up, the cumulative
	// count through this run. Zero once a different operation intervenes.
	deleted int
	kind    byte // 'i' insert, 'd' delete, 'x' extend a table's ranges
	sheet   string
	// insert: n rows before at. delete: rows from..to. extend: ranges
	// within columns c1..c2 ending at row from now end at row to (in
	// formulas, those starting at the table's first data row r1 or above).
	// An insert at the first data row of an Excel table (top) has the
	// table's columns in c1..c2 (see lineInsert).
	at, n, r1, from, to, c1, c2 int
	last                        int // the table's last data row, with top
	top                         bool
}

func (op streamOp) insert() lineInsert {
	return lineInsert{at: op.at, n: op.n, top: op.top, c1: op.c1, c2: op.c2, last: op.last}
}

// streamCell is a cell written.
type streamCell struct {
	v input.Value
	// fmts are the formats of the values written to it, in order; fresh
	// says it was empty and the first of them was a value; seq orders the
	// cells as they were first written.
	fmts  []grid.Format
	fresh bool
	// blank says it was empty and has only been left so: the first value
	// written to it is still its first.
	blank bool
	seq   int
}

// StreamEditor: see above.
type StreamEditor struct {
	budget  time.Duration // see Editor.budget
	typedAs typedAs
	// st is the held workbook edited, when a program holds it, facts what is
	// known of it, and known its formulas looked at (see facts.go, quick.go).
	st     *State
	facts  *facts
	loose  bool // the file is written for the next command of a run (see loose.go)
	known  *knownFormulas
	shared bool // wb's cells are the held workbook's
	path   string
	data   []byte
	zr     *zip.Reader
	p      *pkg
	wbPath string
	parts  map[string]string // sheet name → its part
	wb     *grid.Workbook    // as opened
	laid   func() map[string]*layout
	tables []tableSource // Excel tables as opened

	ops       []streamOp
	deleted   *grid.Deletions                   // initial run of deletions applied together
	plainRows bool                              // no formula in any sheet as opened
	condsRead map[string][]map[string]lineEdit  // see recordEdits
	edits     map[string]map[[2]int]*streamCell // lower-cased sheet → cell where it is now → content
	expand    map[string]bool                   // lower-cased sheets whose shared formulas are written out
	changed   Marks
	unsettled bool // its charts are looked after by who has the cells they read
	recompute map[cellKey]bool
	extent    map[string]grid.Range // used range by lower-cased sheet, where edits grew it
	warnings  []string
	res       *calcResult       // after saving
	out       []byte            // the file as last rendered
	texts     map[uint32][]byte // its large sheets, before and after, by CRC: the guard's
	// laysOut lets Render go on where a legacy array over several cells
	// is to be computed, which needs the full editor (see Auto.full).
	laysOut bool
	// rests is what spillsRest found, nil before.
	rests *bool
	// merges are a sheet's merged cells where they are now, and used its
	// used range, by lower-cased sheet, as of a count of ops.
	merges map[string]mergesAt
	used   map[string]mergesAt
	// What new cells take from their neighbours (see looks_stream.go):
	// the new rows, by lower-cased sheet; the block a table was last
	// extended over; and, after saving, the look each cell took from its
	// column (-1: none).
	did      []string
	looks    []NewLook // for the change report, after saving
	took     []string
	specs    map[string]map[int]*rowSpec
	appended map[string]grid.Range
	typed    map[cellKey]int
	beyond   map[cellKey]ApartKind // of those, what Excel would not have given
	written  map[cellKey]bool      // values a kept format may hide, at a handover: whether the format was the cell's
	apart    []Apart
	unfilled []Apart
	kept     []Kept          // cells that do not show what was typed (see kept.go)
	own      map[cellKey]int // of those, the style the file gave it
	wrote    int
	// sorted is the sort made, if one was, and carried what the formulas it
	// moved showed (see stream_sort.go).
	sorted  *rowsSorted
	carried map[cellKey]carryKind
	// filtered is the change of a filter made, if one was (see stream_filter.go).
	filtered *rowsFiltered
	// computed are its results, and partial says some could not be worked
	// out here, for what their formulas read.
	computed *calcResult
	partial  bool
	// ungrown undoes what growAll did, for a save the full editor takes over.
	ungrown func()
}

type mergesAt struct {
	ops int
	ms  []grid.Range
}

// mergesNow lists a sheet's merged cells where they are now.
func (s *StreamEditor) mergesNow(sheet string) []grid.Range {
	k := strings.ToLower(sheet)
	if m, ok := s.merges[k]; ok && m.ops == len(s.ops) {
		return m.ms
	}
	var ms []grid.Range
	if sh := s.wb.Sheet(sheet); sh != nil {
		for _, m := range sh.Merges {
			if now, ok := s.area(sheet, m, false); ok {
				ms = append(ms, now)
			}
		}
	}
	if s.merges == nil {
		s.merges = map[string]mergesAt{}
	}
	s.merges[k] = mergesAt{ops: len(s.ops), ms: ms}
	return ms
}

func newStream(path string) *StreamEditor {
	return &StreamEditor{path: path, edits: map[string]map[[2]int]*streamCell{}, expand: map[string]bool{},
		recompute: map[cellKey]bool{}, extent: map[string]grid.Range{}}
}

func openStream(path string, data []byte) (*StreamEditor, error) {
	s := newStream(path)
	if err := s.openParts(data); err != nil {
		return nil, fmt.Errorf("%s: %w", path, err)
	}
	var err error
	if s.wb, s.laid, err = readLaid(s.data, true); err != nil {
		return nil, fmt.Errorf("%s: %w", path, err)
	}
	if err := editLimit(s.wb); err != nil {
		return nil, fmt.Errorf("%s: %w", path, err)
	}
	s.wb.Path = path
	return s, nil
}

// Workbook returns the contents as they were when the file was opened, but with
// the change of a filter made, as the full editor's are after one.
func (s *StreamEditor) Workbook() *grid.Workbook {
	if s.filtered != nil {
		return s.filtered.wb
	}
	if s.sorted != nil {
		return s.sorted.wb
	}
	return s.wb
}

// Created is false: a new file has nothing to stream.
func (s *StreamEditor) Created() bool { return false }

func (s *StreamEditor) sheetName(name string) (string, error) {
	if sh := s.wb.Sheet(name); sh != nil {
		return sh.Name, nil
	}
	return "", s.wb.NoWorksheet(name)
}

// EnsureSheet finds a sheet; a new one needs the full editor.
func (s *StreamEditor) EnsureSheet(name string) (string, bool, error) {
	if sh := s.wb.Sheet(name); sh != nil {
		return sh.Name, false, nil
	}
	return "", false, errUpgrade
}

// rowNow is where row r of a sheet as opened is now; false when it was
// deleted, or went past the sheet's end (it held nothing: see roomFor).
func (s *StreamEditor) rowNow(sheet string, r int) (int, bool) {
	// In a run such as removeDuplicates, each deletion names the
	// original rows. Find the first run starting at or above r.
	if n := len(s.ops); n > 1 && s.ops[n-1].deleted != 0 {
		if !strings.EqualFold(s.ops[0].sheet, sheet) {
			return r, true
		}
		i := sort.Search(n, func(i int) bool { return s.ops[i].from <= r })
		if i == n {
			return r, true
		}
		if r <= s.ops[i].to {
			return 0, false
		}
		gone := s.ops[n-1].deleted
		if i > 0 {
			gone -= s.ops[i-1].deleted
		}
		return r - gone, true
	}
	ops := s.ops
	if s.deleted != nil {
		if strings.EqualFold(ops[0].sheet, sheet) {
			var ok bool
			if r, ok = s.deleted.Now(r); !ok {
				return 0, false
			}
		}
		ops = ops[s.deleted.Len():]
	}
	for _, op := range ops {
		if !strings.EqualFold(op.sheet, sheet) {
			continue
		}
		switch op.kind {
		case 'i':
			if r >= op.at {
				r += op.n
			}
			if r > grid.MaxRows {
				return 0, false
			}
		case 'd':
			switch {
			case r > op.to:
				r -= op.to - op.from + 1
			case r >= op.from:
				return 0, false
			}
		}
	}
	return r, true
}

// rowThen is the row of the sheet as opened that row r now is; false for
// a row inserted since.
func (s *StreamEditor) rowThen(sheet string, r int) (int, bool) {
	first := 0
	if s.deleted != nil {
		first = s.deleted.Len()
	}
	for i := len(s.ops) - 1; i >= first; i-- {
		op := s.ops[i]
		if !strings.EqualFold(op.sheet, sheet) {
			continue
		}
		switch op.kind {
		case 'i':
			switch {
			case r >= op.at+op.n:
				r -= op.n
			case r >= op.at:
				return 0, false
			}
		case 'd':
			if r >= op.from {
				r += op.to - op.from + 1
			}
		}
	}
	if s.deleted != nil && strings.EqualFold(s.ops[0].sheet, sheet) {
		r = s.deleted.Then(r)
	}
	return r, true
}

// rewrite brings a formula of the workbook as opened, held on sheet home
// ("" for names), up to the rows as they are now.
func (s *StreamEditor) rewrite(f, home string) string {
	ops := s.ops
	if s.deleted != nil {
		f = formula.DeleteRows(f, home, ops[0].sheet, s.deleted)
		ops = ops[s.deleted.Len():]
	}
	for _, op := range ops {
		f = op.formula(f, home)
	}
	return f
}

// nameNow is what a name refers to now. A name does not take in rows a table
// gets at its top or end, as formulas do (asked of Excel, 2026-12-22).
func (s *StreamEditor) nameNow(ref string) string {
	for _, op := range s.ops {
		ref = op.moved(ref, "")
	}
	return ref
}

// ruleEdits are the edits, in order, that move the conditional formats and
// validations of a sheet: its own rows', and other sheets' for the
// formulas reading them.
func (s *StreamEditor) ruleEdits(sheet string) []lineEdit {
	var out []lineEdit
	for _, op := range s.ops {
		rewrite := func(f string) string { return op.moved(f, sheet) }
		grow := func(f string) string { return op.grown(f, sheet) }
		switch {
		case op.kind == 'x' && strings.EqualFold(op.sheet, sheet):
			out = append(out, lineEdit{
				place: func(r grid.Range) (grid.Range, bool) {
					if r.R2 == op.from && r.C1 >= op.c1 && r.C2 <= op.c2 {
						r.R2 = op.to
					}
					return r, true
				},
				first:   func(r grid.Range) (int, int) { return r.R1, r.C1 },
				rewrite: rewrite,
				grow:    grow,
			})
		case op.kind == 'd' && strings.EqualFold(op.sheet, sheet):
			out = append(out, deleteRule(sheet, op.from, op.to))
		case strings.EqualFold(op.sheet, sheet):
			le := lineEdit{
				place:   func(r grid.Range) (grid.Range, bool) { return s.areaOp(r, op) },
				first:   func(r grid.Range) (int, int) { return r.R1, r.C1 },
				rewrite: rewrite,
				grow:    grow,
			}
			if op.kind == 'i' {
				le = op.insert().into(le)
			}
			out = append(out, le)
		default:
			le := stay(rewrite)
			le.grow = grow
			out = append(out, le)
		}
	}
	return out
}

// formula is a cell's formula after the edit: moved, then grown.
func (op streamOp) formula(f, home string) string { return op.grown(op.moved(f, home), home) }

// moved is a formula past rows inserted or deleted, as names have it.
func (op streamOp) moved(f, home string) string {
	switch op.kind {
	case 'i':
		return formula.InsertLines(f, home, op.sheet, false, op.at, op.n)
	case 'd':
		return formula.DeleteLines(f, home, op.sheet, false, op.from, op.to)
	}
	return f
}

// grown takes the rows a table got into what reads its columns whole.
func (op streamOp) grown(f, home string) string {
	switch op.kind {
	case 'i':
		return op.insert().grown(f, home, op.sheet)
	case 'x':
		return formula.GrowRanges(f, home, op.sheet, op.r1, op.from, op.to, op.c1, op.c2)
	}
	return f
}

// ranges is the rewrite of chart and table ranges (always qualified): rows
// inserted and deleted, and ranges extended over rows appended to a table.
func (op streamOp) ranges(f string) string {
	if op.kind == 'x' {
		return formula.ExtendRangesIn(f, "", op.sheet, op.from, op.to, op.c1, op.c2)
	}
	return op.formula(f, "")
}

func (s *StreamEditor) rangeRewrites() []func(string) string {
	var out []func(string) string
	for _, op := range s.ops {
		out = append(out, op.ranges)
	}
	return out
}

// area brings a range of a sheet as opened (a merge, a conditional
// format's, a validation's) up to the rows as they are now; false when its
// rows were all deleted. Conditional formats and validations (grow) extend
// over rows appended to a table, as their records do.
func (s *StreamEditor) area(sheet string, r grid.Range, grow bool) (grid.Range, bool) {
	text := r.String()
	for _, op := range s.ops {
		if !strings.EqualFold(op.sheet, sheet) {
			continue
		}
		if op.kind == 'x' {
			if grow && r.R2 == op.from && r.C1 >= op.c1 && r.C2 <= op.c2 {
				r.R2 = op.to
				text = r.String()
			}
			continue
		}
		text = op.moved(text, sheet)
		if strings.Contains(text, "#REF!") {
			return grid.Range{}, false
		}
		was := r
		var err error
		if r, err = grid.ParseRange(text); err != nil {
			return grid.Range{}, false
		}
		if grow && op.kind == 'i' && was.R1 != was.R2 {
			if m, lift := op.insert().stretch(was, r); lift == 0 {
				r, text = m, m.String()
			}
		}
	}
	return r, true
}

func (s *StreamEditor) edit(sheet string, row, col int) *streamCell {
	return s.edits[strings.ToLower(sheet)][[2]int{row, col}]
}

// cellNow is a cell as it is now: written in this session, or as opened.
// A formula's text is brought up to the rows as they are now.
func (s *StreamEditor) cellNow(sheet string, row, col int) grid.Cell {
	if e := s.edit(sheet, row, col); e != nil {
		v := e.v
		if v.Formula != "" {
			return grid.Cell{Formula: v.Formula, Pending: true}
		}
		return grid.Cell{Kind: v.Kind, Text: v.Text, Num: v.Num, Bool: v.Bool}
	}
	r, ok := s.rowThen(sheet, row)
	if !ok {
		return grid.Cell{}
	}
	sh := s.wb.Sheet(sheet)
	if sh == nil {
		return grid.Cell{}
	}
	c := sh.Get(r, col)
	c = s.wb.AsRead(sh, r, col, &c)
	if c.Formula != "" && len(s.ops) > 0 {
		c.Formula = s.rewrite(c.Formula, sh.Name)
	}
	return c
}

// formulasNow lists the workbook's formulas where they are now.
func (s *StreamEditor) formulasNow() *formulas {
	all := &formulas{}
	var room []formulaAt                 // a piece at a time: a million are quicker made so, and found again
	replaced := map[cellKey]*formulaAt{} // formulas an edit replaced
	for _, sh := range s.wb.Sheets {
		sh.Each(sh.Used(), func(r, c int, read *grid.Cell) {
			if read.Formula == "" {
				return
			}
			cell := s.wb.AsRead(sh, r, c, read)
			now, ok := s.rowNow(sh.Name, r)
			if !ok {
				return
			}
			if s.edit(sh.Name, now, c) != nil {
				replaced[keyOf(sh.Name, now, c)] = &formulaAt{pending: cell.Pending, stored: valueOf(cell), staleRes: staleOf(cell)}
				return
			}
			if s.sorted.in(sh.Name, r, c) {
				nf := &formulaAt{sheet: sh.Name, row: r, col: c, text: cell.Formula, pending: true, written: true}
				if was := s.sorted.wb.Sheet(sh.Name).Get(r, c); was.Formula != "" {
					nf.notePrior(&formulaAt{pending: was.Pending, stored: valueOf(was), staleRes: staleOf(was)})
				}
				all.add(nf)
				return
			}
			text := cell.Formula
			if len(s.ops) > 0 {
				text = s.rewrite(text, sh.Name)
			}
			if len(room) == cap(room) {
				room = make([]formulaAt, 0, min(256, 2*cap(room)+4))
			}
			room = append(room, formulaAt{sheet: sh.Name, row: now, col: c, text: text, pending: cell.Pending, stored: valueOf(cell), staleRes: staleOf(cell), unprefixed: cell.Unprefixed})
			all.add(&room[len(room)-1])
		})
	}
	for _, sh := range s.wb.Sheets {
		for pos, e := range s.edits[strings.ToLower(sh.Name)] {
			if e.v.Formula != "" {
				k := keyOf(sh.Name, pos[0], pos[1])
				nf := &formulaAt{sheet: sh.Name, row: pos[0], col: pos[1], text: e.v.Formula, pending: true, written: true}
				nf.notePrior(replaced[k])
				all.add(nf)
			}
		}
	}
	return all
}

// tablesNow lists the Excel tables where they are now.
func (s *StreamEditor) tablesNow(sheet string) []tableNow {
	if len(s.tables) == 0 {
		return nil
	}
	var out []tableNow
	rw := s.rangeRewrites()
	for _, t := range s.tables {
		if tn, ok := t.now(rw); ok && (sheet == "" || strings.EqualFold(tn.sheet, sheet)) {
			out = append(out, tn)
		}
	}
	return out
}

// prefixed tells whether a sheet's elements are written with a prefix.
func (s *StreamEditor) prefixed() bool {
	for _, zf := range s.zr.File {
		part := false
		for _, p := range s.parts {
			part = part || p == zf.Name
		}
		if !part {
			continue
		}
		r, err := zf.Open()
		if err != nil {
			continue
		}
		head := make([]byte, 4096)
		n, _ := io.ReadFull(r, head)
		r.Close()
		if prefixedRoot(head[:n]) {
			return true
		}
	}
	return false
}

// prefixedRoot tells whether a part's first element is written with a prefix.
func prefixedRoot(b []byte) bool {
	for {
		k := bytes.IndexByte(b, '<')
		if k < 0 || k+1 >= len(b) {
			return false
		}
		if b = b[k+1:]; b[0] == '?' || b[0] == '!' {
			continue
		}
		e := bytes.IndexAny(b, " \t\r\n/>")
		return e > 0 && bytes.IndexByte(b[:e], ':') > 0
	}
}

// asExcel tells whether a part is spelled as Excel spells one, as what looks for its
// tags in the text takes it to be.
func asExcel(b []byte) bool {
	s := scannerOf(b)
	for {
		if err := s.next(); err == io.EOF {
			return !s.respelled && !prefixedRoot(b)
		} else if err != nil {
			return false
		}
	}
}

// anySpills tells whether the workbook holds dynamic arrays.
func (s *StreamEditor) anySpills() bool {
	for _, sh := range s.wb.Sheets {
		if len(sh.Spills) > 0 {
			return true
		}
	}
	return false
}

// spillsRest tells whether no dynamic array waits for a cell to come free: one
// that shows #SPILL! may fill cells once another is emptied. Nor does one rest whose range
// has a cell with nothing in it: the file lacks what the array's result has there.
func (s *StreamEditor) spillsRest() bool {
	if s.facts != nil && s.facts.slow == "" {
		return true // looked at then, and no edit since came to one
	}
	if s.rests == nil {
		rests := true
		for _, sh := range s.wb.Sheets {
			for _, a := range sh.Spills {
				c := sh.At(a.R1, a.C1)
				if c == nil || c.Formula == "" || c.Kind == grid.Error && c.Text == "#SPILL!" {
					rests = false
				}
				held := 0
				sh.Each(a, func(_, _ int, c *grid.Cell) {
					if !c.IsEmpty() {
						held++
					}
				})
				if held < a.Rows()*a.Cols() {
					rests = false
				}
			}
		}
		s.rests = &rests
	}
	return *s.rests
}

// spillsAt tells whether a formula is a dynamic array, or reads the whole result of one
// (D2#), itself or by a name: the full editor works those out.
func (s *StreamEditor) spillsAt(f *formulaAt, rs *resolver) bool {
	if s.spilling(f.sheet, f.row, f.col) {
		return true
	}
	return rs.readsSpill(f.text)
}

// legacyNow lists a sheet's legacy array formulas over several cells
// (entered with Ctrl+Shift+Enter), where they are now: the full editor
// lays out their results, which the streaming editor cannot.
func (s *StreamEditor) legacyNow(sheet string) []grid.Range {
	sh := s.wb.Sheet(sheet)
	if sh == nil {
		return nil
	}
	var out []grid.Range
	for _, a := range sh.Arrays {
		if a.Rows()*a.Cols() < 2 {
			continue
		}
		if _, ok := legacyArray(sh, a.R1, a.C1); !ok {
			continue
		}
		if now, ok := s.area(sh.Name, a, false); ok {
			out = append(out, now)
		}
	}
	return out
}

// anyLegacy tells whether the workbook holds legacy array formulas over
// several cells.
func (s *StreamEditor) anyLegacy() bool {
	for _, sh := range s.wb.Sheets {
		if len(s.legacyNow(sh.Name)) > 0 {
			return true
		}
	}
	return false
}

// anyWhatIf tells whether the workbook holds a what-if data table. Rows are
// not moved here then, so its cells are where they were read.
func (s *StreamEditor) anyWhatIf() bool {
	return slices.ContainsFunc(s.wb.Sheets, func(sh *grid.Sheet) bool { return len(sh.WhatIf) > 0 })
}

// spilling tells whether a cell is a dynamic array formula's, or holds
// part of its result: those need the full editor.
func (s *StreamEditor) spilling(sheet string, row, col int) bool {
	sh := s.wb.Sheet(sheet)
	if sh == nil || len(sh.Spills) == 0 {
		return false
	}
	r, ok := s.rowThen(sheet, row)
	if !ok {
		return false
	}
	_, in := sh.SpillAt(r, col)
	return in
}

func (s *StreamEditor) touch(sheet string, row, col int) {
	s.changed.add(keyOf(sheet, row, col), sheet)
	k := strings.ToLower(sheet)
	x, ok := s.extent[k]
	if !ok {
		x = s.usedNow(sheet)
	}
	if x.Empty() {
		x = grid.Range{R1: row, C1: col, R2: row, C2: col}
	}
	s.extent[k] = x.Union(grid.Range{R1: row, C1: col, R2: row, C2: col})
}

// usedNow is a sheet's used range brought up to the rows as they are now
// (where it ends may be a little past its last value).
func (s *StreamEditor) usedNow(sheet string) grid.Range {
	k := strings.ToLower(sheet)
	if x, ok := s.extent[k]; ok {
		return x
	}
	if u, ok := s.used[k]; ok && u.ops == len(s.ops) {
		return u.ms[0]
	}
	x := grid.Range{R1: 1, C1: 1}
	if sh := s.wb.Sheet(sheet); sh != nil {
		// Used reads every cell: once a sheet.
		if u := sh.Used(); u.Empty() {
			x = u
		} else if moved, ok := s.area(sheet, u, false); ok {
			x = moved
		}
	}
	if s.used == nil {
		s.used = map[string]mergesAt{}
	}
	s.used[k] = mergesAt{ops: len(s.ops), ms: []grid.Range{x}}
	return x
}

// Set writes one value, as Editor.Set does.
func (s *StreamEditor) Set(sheet string, row, col int, v input.Value) error {
	v = v.InBook()
	if s.sorted != nil || s.filtered != nil {
		return errUpgrade
	}
	if err := onSheet(sheet, row, col); err != nil {
		return err
	}
	v = in1904(v, s.wb.Date1904)
	s.typedAs.note(sheet, row, col, v.Num, v.Typed)
	if v.Formula != "" {
		if err := checkFormula(v); err != nil {
			return fmt.Errorf("%s: %w", grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}), formula.Explain(v.Formula, err))
		}
		stored := formula.ToFile(v.Formula)
		if !v.Plain && dynamicFormula(stored, sheet, s.definedAs) {
			return errUpgrade // a dynamic array: cell metadata
		}
		// In memory it is as read from the file: without an @ that goes without
		// saying, and with the marks of newer forms (BYROW(A1:B9,_xleta.SUM)).
		if now := formula.FromFile(withoutAt(stored)); formula.HasAt(v.Formula) || strings.Contains(now, "_") {
			v.Formula = now
		}
	}
	if err := entryText(v.Text); err != nil {
		return fmt.Errorf("%s: %w", grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}), err)
	}
	name, err := s.sheetName(sheet)
	if err != nil {
		return err
	}
	if err := s.checkPivot(name, grid.Range{R1: row, C1: col, R2: row, C2: col}); err != nil {
		return err
	}
	if m, ok, _ := hiddenIn(s.mergesNow(name), row, col); ok {
		if v.IsEmpty() {
			return nil
		}
		return hiddenByMerge(name, row, col, m)
	}
	for _, a := range s.legacyNow(name) {
		if a.Contains(row, col) {
			return errUpgrade // part of an array: the full editor refuses it
		}
	}
	for _, a := range s.wb.Sheet(name).WhatIf {
		if a.Contains(row, col) {
			return errUpgrade // part of a what-if data table: refused too
		}
	}
	if s.anySpills() && (s.spilling(name, row, col) || !s.spillsRest()) {
		// A dynamic array a write reaches spills anew: the full editor
		// lays its result out (see spill.go). Whether what reads the cell
		// comes to one is told when the results are worked out (see
		// calcState.spills).
		return errUpgrade
	}
	for _, t := range s.tablesNow(name) {
		if t.headers > 0 && row == t.ref.R1 && col >= t.ref.C1 && col <= t.ref.C2 {
			return errUpgrade // a table column's name: renames
		}
	}
	if r, ok := s.rowThen(name, row); ok {
		if c := s.wb.Sheet(name).At(r, col); c != nil && c.Shared {
			// Overwriting a cell of a filled-down group: the group's cells
			// are written out each with its formula.
			s.expand[strings.ToLower(name)] = true
		}
	}
	k := strings.ToLower(name)
	s.wrote++
	c := &streamCell{v: v, seq: s.wrote}
	if prev := s.edits[k][[2]int{row, col}]; prev != nil && prev.blank {
		c.blank, c.fresh = v.IsEmpty(), !v.IsEmpty()
	} else if prev != nil {
		c.fmts, c.fresh, c.seq = prev.fmts, prev.fresh, prev.seq
	} else {
		was := s.cellNow(name, row, col)
		c.blank, c.fresh = was.IsEmpty() && v.IsEmpty(), was.IsEmpty() && !v.IsEmpty()
	}
	c.fmts = append(c.fmts, v.Fmt)
	if s.edits[k] == nil {
		s.edits[k] = map[[2]int]*streamCell{}
	}
	s.edits[k][[2]int{row, col}] = c
	s.touch(name, row, col)
	return nil
}

// InsertRows inserts n empty rows before row at.
func (s *StreamEditor) InsertRows(sheet string, at, n int) error {
	if err := roomFor(s.wb.Sheet(sheet), sheet, s.usedNow(sheet), false, at, n); err != nil {
		return err
	}
	op := streamOp{kind: 'i', at: at, n: n}
	for _, t := range s.tablesNow(sheet) {
		if t.headers > 0 && at == t.ref.R1+t.headers {
			op.top, op.c1, op.c2, op.last = true, t.ref.C1, t.ref.C2, t.ref.R2-t.totals
		}
	}
	back := s.checkpoint()
	err := s.lines(sheet, op)
	if err == nil {
		err = fillCalculated(s, sheet, at, n)
	}
	if err != nil {
		back()
	}
	return err
}

// checkpoint notes the session as it is; back puts it back so. An edit of
// several parts that fails, or that the full editor is to make instead
// (errUpgrade), must leave nothing of itself: the full editor makes all of
// it again.
func (s *StreamEditor) checkpoint() (back func()) {
	was := *s
	was.ops, was.warnings, was.did = slices.Clone(s.ops), slices.Clone(s.warnings), slices.Clone(s.did)
	was.expand, was.changed, was.recompute = maps.Clone(s.expand), s.changed.clone(), maps.Clone(s.recompute)
	was.extent, was.appended = maps.Clone(s.extent), maps.Clone(s.appended)
	was.edits = make(map[string]map[[2]int]*streamCell, len(s.edits))
	for k, cells := range s.edits {
		m := make(map[[2]int]*streamCell, len(cells))
		for pos, c := range cells {
			cp := *c
			cp.fmts = slices.Clone(c.fmts)
			m[pos] = &cp
		}
		was.edits[k] = m
	}
	was.specs = maps.Clone(s.specs)
	for k, rows := range was.specs {
		was.specs[k] = maps.Clone(rows)
	}
	was.merges, was.used = nil, nil // worked out again
	return func() { *s = was }
}

// DeleteRows deletes rows from..to (inclusive).
func (s *StreamEditor) DeleteRows(sheet string, from, to int) error {
	name, err := s.sheetName(sheet)
	if err != nil {
		return err
	}
	for _, t := range s.tablesNow(name) {
		if err := t.keepsRows(from, to); err != nil {
			return err
		}
	}
	if from != to && s.wb.Sheet(name).Filtered() {
		// The rows still stand as opened on a first edit, and when
		// deleting from the bottom up. Otherwise ask the full editor.
		if s.filtered != nil || s.sorted != nil {
			return errUpgrade
		}
		if n := len(s.ops); n > 0 {
			if last := s.ops[n-1]; last.deleted == 0 || last.sheet != name || to >= last.from {
				return errUpgrade
			}
		}
		if err := hiddenAmongNow(s.wb, name, from, to, func(r grid.Range) (grid.Range, bool) {
			current, err := grid.ParseRange(s.rewrite(r.String(), name))
			return current, err == nil
		}); err != nil {
			return err
		}
	}
	return s.lines(name, streamOp{kind: 'd', from: from, to: to})
}

// lines makes a change of rows: references follow on every sheet, and the
// formulas whose results it can change are recomputed when saving.
func (s *StreamEditor) lines(sheet string, op streamOp) error {
	name, err := s.sheetName(sheet)
	if err != nil {
		return err
	}
	op.sheet = name
	if s.sorted != nil || s.filtered != nil {
		return errUpgrade
	}
	if s.anySpills() || s.anyLegacy() || s.anyWhatIf() {
		return errUpgrade // arrays whose results move: the full editor
	}
	sh := s.wb.Sheet(name)
	if err := canMovePivots(s.wb, name); err != nil {
		return err
	}
	for _, pv := range sh.Pivots {
		from, to := op.at, op.at
		if op.kind == 'd' {
			from, to = op.from, op.to
		}
		if p, ok := pivotNow(name, pv, s.follower(name)); !ok || crosses(p.cells, false, from, to, op.kind == 'i') {
			return errUpgrade // the full editor refuses it
		}
	}
	// Dynamic arrays on the sheet: their results would need moving cell
	// by cell, with their metadata.
	if len(sh.Spills) > 0 {
		return errUpgrade
	}
	if len(s.edits[strings.ToLower(name)]) > 0 {
		// New rows take the looks of the rows next to them as they are
		// now, and those of cells written are worked out when saving.
		return errUpgrade
	}
	var look *rowSpec
	if op.kind == 'i' {
		var ok bool
		if look, ok = s.between(name, op.at-1, op.at); !ok || !sh.Outline.Above && s.folded(name, op.at, op.at) {
			return errUpgrade
		}
		look.level = s.levelAt(name, op.at-1)
		if look.level > 0 && len(sh.Outline.FoldedRows) > 0 {
			return errUpgrade // a folded group it is in loses its mark
		}
	} else if op.kind == 'd' && s.folded(name, op.from, op.to) {
		return errUpgrade
	}
	hit := func(rg grid.Range) bool { return parted(rg.R1, rg.R2, op.at, op.n, grid.MaxRows) }
	if op.kind == 'd' {
		hit = func(rg grid.Range) bool { return rg.R1 <= op.to && rg.R2 >= op.from }
	}
	move := func(r, c int) (int, int, bool) {
		switch op.kind {
		case 'i':
			if r >= op.at {
				r += op.n
			}
			if r > grid.MaxRows {
				return 0, 0, false
			}
		case 'd':
			switch {
			case r > op.to:
				r -= op.to - op.from + 1
			case r >= op.from:
				return 0, 0, false
			}
		}
		return r, c, true
	}
	return s.applyLines(lineImpact{target: name, hit: hit, move: move}, op, look, nil, nil)
}

// applyLines moves the cells and determines which formulas to compute
// again, once even for many runs taken out together.
func (s *StreamEditor) applyLines(change lineImpact, op streamOp, look *rowSpec, runs []grid.Run, rows *grid.Deletions) error {
	name, move := change.target, change.move
	sh := s.wb.Sheet(name)
	rs := s.resolver()
	var before []*formulaAt
	if !s.plainRows || len(s.edits) > 0 {
		before = s.formulasNow().list
		if len(s.ops) == 0 && len(before) == 0 && len(s.edits) == 0 {
			s.plainRows = true
		}
	}
	if rows == nil && op.kind == 'd' {
		if n := len(s.ops); n == 0 {
			op.deleted = op.to - op.from + 1
		} else if last := s.ops[n-1]; last.deleted != 0 && last.sheet == name && op.to < last.from {
			op.deleted = last.deleted + op.to - op.from + 1
		}
	}
	if len(before) > 0 {
		change.beyond(s.usedNow(name))
	}
	if rows == nil {
		s.ops = append(s.ops, op)
	} else {
		s.deleted = rows
		n := 0
		for _, r := range runs {
			n += r.To - r.From + 1
			s.ops = append(s.ops, streamOp{sheet: name, kind: 'd', from: r.From, to: r.To, deleted: n})
		}
	}
	s.moveSpecs(name, move)
	delete(s.appended, strings.ToLower(name))
	if op.kind == 'i' {
		for r := op.at; r < op.at+op.n; r++ {
			s.setSpec(name, r, look)
		}
	}
	// What the session tracks moves with its rows.
	rekey := func(k cellKey) (cellKey, bool) {
		if k.sheet != strings.ToLower(name) {
			return k, true
		}
		r, c, ok := move(k.row, k.col)
		k.row, k.col = r, c
		return k, ok
	}
	recompute := map[cellKey]bool{}
	for k := range s.recompute {
		if k2, ok := rekey(k); ok {
			recompute[k2] = true
		}
	}
	reach := make([]bool, len(before))
	sideBySide(len(before), func(from, to int) {
		for i := from; i < to; i++ {
			if i&255 == 0 {
				work.Poll()
			}
			f := before[i]
			same, grows := false, false
			if change.past || op.top {
				var m string
				if rows != nil {
					m = formula.DeleteRows(f.text, f.sheet, name, rows)
				} else {
					m = op.moved(f.text, f.sheet)
				}
				same, grows = m == f.text, op.top && op.grown(m, f.sheet) != m
			}
			reach[i] = grows || change.reaches(rs, f, false, same)
		}
	})
	for i, f := range before {
		if !reach[i] {
			continue
		}
		if k2, ok := rekey(keyOf(f.sheet, f.row, f.col)); ok {
			recompute[k2] = true
		}
	}
	var changed Marks
	for k, v := range s.changed.all() {
		if k2, ok := rekey(k); ok {
			changed.add(k2, v)
		}
	}
	s.recompute, s.changed, s.typedAs = recompute, changed, s.typedAs.moved(rekey)
	for k, cells := range s.edits {
		moved := map[[2]int]*streamCell{}
		for pos, c := range cells {
			if c.v.Formula != "" {
				home := k
				if h := s.wb.Sheet(k); h != nil {
					home = h.Name
				}
				c.v.Formula = op.formula(c.v.Formula, home)
			}
			if k == strings.ToLower(name) {
				r, col, ok := move(pos[0], pos[1])
				if !ok {
					continue
				}
				pos = [2]int{r, col}
			}
			moved[pos] = c
		}
		s.edits[k] = moved
	}
	if x, ok := s.extent[strings.ToLower(name)]; ok {
		if y, ok := s.areaOp(x, op); ok {
			s.extent[strings.ToLower(name)] = y
		} else {
			s.extent[strings.ToLower(name)] = grid.Range{R1: 1, C1: 1}
		}
	}
	if s.plainRows {
		return nil
	}
	// Formulas filled down on the sheet, or reading it from elsewhere,
	// are written out each with its formula.
	s.expand[strings.ToLower(name)] = s.expand[strings.ToLower(name)] || hasShared(sh)
	for _, other := range s.wb.Sheets {
		if s.expand[strings.ToLower(other.Name)] || !hasShared(other) {
			continue
		}
		other.Each(other.Used(), func(_, _ int, c *grid.Cell) {
			if c.Shared && formula.RefersToSheet(c.Formula, name) {
				s.expand[strings.ToLower(other.Name)] = true
			}
		})
	}
	return nil
}

func (s *StreamEditor) areaOp(r grid.Range, op streamOp) (grid.Range, bool) {
	text := op.moved(r.String(), op.sheet)
	if strings.Contains(text, "#REF!") {
		return grid.Range{}, false
	}
	x, err := grid.ParseRange(text)
	return x, err == nil
}

func hasShared(sh *grid.Sheet) bool {
	found := false
	sh.Each(sh.Used(), func(_, _ int, c *grid.Cell) { found = found || c.Shared })
	return found
}

// ExtendTable makes the charts, Excel table, recorded styling, conditional
// formats and validations of a table whose data is body take in n rows
// written right below it.
func (s *StreamEditor) ExtendTable(sheet string, body grid.Range, n int) {
	name, err := s.sheetName(sheet)
	if err != nil {
		return
	}
	s.lookAppended(name, body, n)
	op := streamOp{kind: 'x', sheet: name, r1: body.R1, from: body.R2, to: body.R2 + n, c1: body.C1, c2: body.C2}
	// A formula that takes in the new rows can change even where they are
	// empty: MAX(B2:B9-D2:D9) then has a 0 among its values.
	for _, f := range s.formulasNow().list {
		if op.formula(f.text, f.sheet) != f.text {
			s.recompute[keyOf(f.sheet, f.row, f.col)] = true
		}
	}
	s.ops = append(s.ops, op)
}

// References lists the formula cells on other sheets that refer to sheet,
// by its name or its Excel tables' names, in sheet and row order, and the
// names that do (see Editor.References).
func (s *StreamEditor) References(sheet string) []string {
	var tables []*regexp.Regexp
	for _, t := range s.tablesNow(sheet) {
		tables = append(tables, regexp.MustCompile(`(?i)(^|[^`+formula.NameChars+`])`+regexp.QuoteMeta(t.name)+`($|[^(`+formula.NameChars+`])`))
	}
	refers := func(f string) bool {
		if formula.RefersToSheet(f, sheet) {
			return true
		}
		for _, re := range tables {
			if re.MatchString(f) {
				return true
			}
		}
		return false
	}
	all := s.formulasNow().list
	var fs []*formulaAt
	for _, f := range all {
		if !strings.EqualFold(f.sheet, sheet) && refers(f.text) {
			fs = append(fs, f)
		}
	}
	sort.Slice(fs, func(i, j int) bool {
		a, b := fs[i], fs[j]
		if a.sheet != b.sheet {
			return s.sheetOrder(a.sheet) < s.sheetOrder(b.sheet)
		}
		if a.row != b.row {
			return a.row < b.row
		}
		return a.col < b.col
	})
	var refs []string
	for _, f := range fs {
		refs = append(refs, grid.FormatRef(f.sheet, grid.Range{R1: f.row, C1: f.col, R2: f.row, C2: f.col}))
	}
	for _, n := range s.wb.Names {
		if refers(s.nameNow(n.Ref)) {
			refs = append(refs, "name "+n.Name)
		}
	}
	return refs
}

// SheetList is the sheet order, hidden sheets marked.
func (s *StreamEditor) SheetList() []string {
	var out []string
	for _, sh := range s.wb.Sheets {
		n := sh.Name
		if sh.Hidden {
			n += " (hidden)"
		}
		out = append(out, n)
	}
	return out
}

// Warnings lists problems noticed while editing that did not stop it.
func (s *StreamEditor) Warnings() []string { return s.warnings }

// Evaluate is a formula's result as saved, or why there is none (see
// Editor.Evaluate); before saving it is not known.
func (s *StreamEditor) Evaluate(sheet string, row, col int) (grid.Cell, string, bool) {
	if s.res == nil {
		return grid.Cell{}, "computed when the file is saved", false
	}
	if sh := s.wb.Sheet(sheet); sh != nil {
		if rg, in := sh.WhatIfAt(row, col); in {
			if v := sh.Get(row, col); !v.Pending && v.Kind != grid.Empty && s.res.dropped[keyOf(sheet, rg.R1, rg.C1)] == "" {
				return v, "", true
			}
			return grid.Cell{}, whatIfNote, false
		}
	}
	if s.res.unsure[keyOf(sheet, row, col)] {
		return grid.Cell{}, whenExcel(s.res.dropped[keyOf(sheet, row, col)]), false
	}
	if v, ok := s.res.results[strings.ToLower(sheet)][grid.CellName(row, col)]; ok {
		note := s.res.dropped[keyOf(sheet, row, col)]
		if v.Kind == grid.Empty {
			note = whenExcel(note)
		}
		return v, note, v.Kind != grid.Empty
	}
	c := s.cellNow(sheet, row, col)
	if c.Unprefixed {
		return grid.Cell{}, unprefixedNote(c.Formula), false
	}
	if c.Pending {
		return grid.Cell{}, "Excel computes it on open", false
	}
	return valueOf(c), "", true
}

// Close releases resources.
func (s *StreamEditor) Close() error { return nil }
