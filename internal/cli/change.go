package cli

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"fmt"
	"maps"
	"regexp"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/lint"
	"github.com/eemax/sheets/internal/xlsx"
)

// The short form of the change report, after every changing command: the
// cells it wrote, the computed values downstream that moved, the errors and
// unknown values it brought, the features it lost and how the lint
// findings changed. It is built from what the edit worked out anyway (the
// results its save recomputed, before and after: see xlsx.Effects), so it
// costs no second calculation; the features are read off the file before
// and after, and the lint is run on both when the workbook is small enough
// for that to be quick. It is at most a handful of lines, whatever the
// edit; sheets check --against gives the whole report.

// changeReport is the short form.
type changeReport struct {
	Cleanup   []string `json:"cleanup,omitempty"`
	Unchanged bool     `json:"unchanged,omitempty"`
	// ValuesOnly: a CSV file, which holds values; only cells written are
	// counted.
	ValuesOnly bool `json:"values_only,omitempty"`
	// Uncounted: an undo, which restores the file as it was and does not
	// compare the cells (the counts are left out, not given as 0); the
	// features lost and the lint are compared.
	Uncounted bool `json:"counts_omitted,omitempty"`
	// Cells is the number of cells the command wrote (set, cleared, pasted,
	// sorted into place).
	Cells int `json:"cells"`
	// sorted: formulas among them went with their rows in a sort, and may give another result
	// where they are now (a running total), which Moved does not count.
	sorted bool
	// Moved are the computed values the command did not write whose stored
	// results changed: what it moved downstream.
	Moved     int           `json:"moved"`
	MovedList []changeValue `json:"moved_values,omitempty"`
	// Errors are formulas showing an error they did not show before.
	Errors    int           `json:"new_errors"`
	ErrorList []changeValue `json:"errors,omitempty"`
	// Unknown are formulas that had a result before (or were written) and
	// have none sheets can stand by now, grouped by why.
	Unknown     int             `json:"new_unknown"`
	UnknownList []changeUnknown `json:"unknown,omitempty"`
	// FeaturesLost: charts, validations, conditional formats, shapes,
	// pictures, names and tables the file had and no longer has.
	FeaturesLost     int           `json:"features_lost"`
	FeaturesLostList []lostFeature `json:"features_lost_list,omitempty"`
	// FeaturesChanged: validations and conditional formats the command
	// replaced on the same cells with another of their kind (a dropdown's
	// items, a bound, a threshold): edited, not lost.
	FeaturesChanged     int              `json:"features_changed,omitempty"`
	FeaturesChangedList []changedFeature `json:"features_changed_list,omitempty"`
	// RulesNotCompared: the validations and conditional formats were too
	// many to compare after every edit (that many, at most, on the larger
	// side); the other features were.
	RulesNotCompared int         `json:"rules_not_compared,omitempty"`
	Lint             *changeLint `json:"lint,omitempty"`
	// Did says what the command did by itself, as Excel would: an Excel
	// table that took in a row typed below it, calculated columns filled.
	Did []string `json:"as_excel,omitempty"`
	// Formats are the new cells whose number format is not their column's,
	// and the new rows that look like a header.
	Formats *changeFormats `json:"formats,omitempty"`
	// Unlike are the cells typed or appended below a plain range that are
	// not as Excel leaves what a person types there, by what differs.
	Unlike []unlikeExcel `json:"unlike_excel,omitempty"`
	// OutOfSight are the cells it changed, deleted or copied where nobody sees them: rows a
	// filter hides, those folded away, a hidden sheet.
	OutOfSight []outOfSight `json:"out_of_sight,omitempty"`
	// Kept are the cells that do not show what was typed in them, for the
	// number format they keep, a run at a time.
	Kept []keptCells `json:"kept_formats,omitempty"`
	// MoreKept is how many such cells are not listed.
	MoreKept int `json:"more_kept_formats,omitempty"`
	// ToFinish is what the command, or batch, left to be done, each with the
	// command that does it.
	ToFinish []toFinish `json:"to_finish,omitempty"`
	// ToCheck are what only who asked can settle: a value its cell's own
	// check refuses.
	ToCheck []string `json:"to_check,omitempty"`
	// NotLookedAt is what was not searched for things to finish, and why.
	NotLookedAt []string `json:"not_looked_at,omitempty"`
	// locked is said in the command's own warnings (see change_locked.go).
	locked   string
	features []xlsx.Feature // of the file now
	took     []string       // lines that took a look whole
}

type changeFormats struct {
	Cells int `json:"cells,omitempty"`
	// Unlike lists them, a run of a column at a time.
	Unlike []unlikeCells `json:"unlike,omitempty"`
	// HeaderRows are new rows that took the header's look, being right
	// below it.
	HeaderRows []headerRows `json:"header_rows,omitempty"`
	// MoreHeaderRows is how many such blocks of rows are not listed.
	MoreHeaderRows int `json:"more_header_rows,omitempty"`
}

// unlikeCells are new cells of a column showing the format Has, where the
// column's shows Column.
type unlikeCells struct {
	Range  string `json:"range"`
	Has    string `json:"format"`
	Column string `json:"column_format"`
	n      int
}

type headerRows struct {
	Range  string `json:"range"`
	Header string `json:"header"`
	Fix    string `json:"fix"` // the command giving them the data's look
}

// MarshalJSON leaves the counts out of an undo's report.
func (r changeReport) MarshalJSON() ([]byte, error) {
	if !r.Uncounted {
		type plain changeReport
		return marshalPlain(plain(r))
	}
	return marshalPlain(struct {
		Uncounted           bool             `json:"counts_omitted"`
		FeaturesLost        int              `json:"features_lost"`
		FeaturesLostList    []lostFeature    `json:"features_lost_list,omitempty"`
		FeaturesChanged     int              `json:"features_changed,omitempty"`
		FeaturesChangedList []changedFeature `json:"features_changed_list,omitempty"`
		RulesNotCompared    int              `json:"rules_not_compared,omitempty"`
		Lint                *changeLint      `json:"lint,omitempty"`
	}{true, r.FeaturesLost, r.FeaturesLostList, r.FeaturesChanged, r.FeaturesChangedList, r.RulesNotCompared, r.Lint})
}

type changeValue struct {
	Cell   string `json:"cell"`
	Before string `json:"before"` // "" when the formula was written, had no result, or one the file marks as out of date
	After  string `json:"after"`
	// NoResultBefore: the formula stored no result before, so whether it
	// showed this error already is not known.
	NoResultBefore bool `json:"no_result_before,omitempty"`
}

type changeUnknown struct {
	Why   string   `json:"why"`
	Count int      `json:"count"`
	Cells []string `json:"cells"`
}

// changeLint is how the lint findings changed, counted by cells.
type changeLint struct {
	Compared bool   `json:"compared"`
	Why      string `json:"why,omitempty"` // when not compared
	Errors   int    `json:"errors"`        // after less before
	Warnings int    `json:"warnings"`
	Notes    int    `json:"notes"`
	// Added and Removed count the findings that rose and fell, by severity,
	// rule by rule (Errors and the others net them: a new finding of one
	// rule does not hide behind one that went away in another).
	Added   lintCounts `json:"added"`
	Removed lintCounts `json:"removed"`
	// Rules are the rules whose counts changed, those that rose first.
	Rules []changeRule `json:"rules,omitempty"`
}

type lintCounts struct {
	Errors   int `json:"errors"`
	Warnings int `json:"warnings"`
	Notes    int `json:"notes"`
}

func (c *lintCounts) add(sev lint.Severity, n int) {
	switch sev {
	case lint.Error:
		c.Errors += n
	case lint.Warning:
		c.Warnings += n
	default:
		c.Notes += n
	}
}

type changeRule struct {
	Rule     string        `json:"rule"`
	Severity lint.Severity `json:"severity"`
	Before   int           `json:"before"`
	After    int           `json:"after"`
	// Message is a finding of the rule now that was not there before.
	Message string `json:"message,omitempty"`
}

const (
	changeListed = 5 // values, errors, cells per reason, features
	changeWhys   = 3 // reasons for unknown values
	changeRules  = 3 // lint rules
	// lintBytes bounds the sheets' XML linted before and after an edit:
	// reading and linting a side takes about 34 ms per MB (both sides run
	// side by side, on an M4), which on a streaming edit of 10,000 rows
	// of four columns (1.5 MB) was 1.7 times the time without it. At
	// 512 KB (about 3,500 such rows) it is about 17 ms. Larger workbooks
	// say so, and sheets lint does it.
	lintBytes = 512 << 10
	// featureRules bounds the validations and conditional formats read
	// before and after an edit: reading a rule takes about 10 µs, which
	// on a sheet with one validation per cell (tens of thousands) was
	// 5 times the time of the edit. More rules than this on either side
	// are not compared, and the report says so; sheets check --against
	// compares them.
	featureRules = 1000
)

// cellPos is a cell where it stands now; sheet lower-cased.
type cellPos struct {
	sheet    string
	row, col int
}

type resultTrack struct {
	sheet   string // as spelled
	written bool
	carried bool // written, an error it showed where it came from
	blank   bool // written, over a formula that had no result
	reached bool // the change reached it (not only computed for lack of a result)
	before  grid.Cell
	was     bool
	stale   bool // a result was stored but stale when opened
	after   grid.Cell
	now     bool
	why     string
}

// session follows a file through the editing sessions of one command (a
// batch's steps, the streaming editor and the full one it hands over to),
// keeping each cell's first result before and last result after.
type session struct {
	sorted     bool // formulas went with their rows in a sort
	path       string
	before     []byte // the file before the command; nil when it is new
	after      []byte
	started    bool
	valuesOnly bool
	cells      xlsx.CellSet // what it wrote of a sheet of values, by Effects.Cells
	uncounted  bool         // an undo: nothing counted, only features and lint compared
	written    xlsx.Marks
	perScript  *xlsx.Marks // only when a held script follows other writes
	results    map[cellPos]*resultTrack
	ops        []xlsx.LineOp
	order      []string                 // sheet names, in order, for listing
	apart      map[cellPos]xlsx.Apart   // cells below a plain range not as Excel leaves them
	looks      map[cellPos]xlsx.NewLook // new cells unlike their column; col 0: a row like its header
	kept       map[cellPos]xlsx.Kept    // cells that do not show what was typed
	did        []string
	parts      int           // the editing sessions taken in
	names      []xlsx.NameOp // names renamed, in order
	typed      map[cellPos]xlsx.TypedCell
	given      []xlsx.Given // cells it changed otherwise
	deleted    []outOfSight // hidden cells before their lines went
	hides      bool         // something may be hidden in the file
	went       []xlsx.Went
	took       []Took // see tookColumn
	// held: of a workbook a program holds. Its files before and after are
	// asked for by the report alone (see held.go); tried is what a dry run of a
	// batch would have left.
	held     bool
	tried    *xlsx.State
	restyled bool // cells were given a look
}

func newSession(path string) *session {
	return &session{path: path, results: map[cellPos]*resultTrack{}, looks: map[cellPos]xlsx.NewLook{}, apart: map[cellPos]xlsx.Apart{}, kept: map[cellPos]xlsx.Kept{}}
}

// batchSession follows a batch (sheets do, sheets script) from the file as
// it began.
func batchSession(path string, start []byte) *session {
	s := newSession(path)
	s.before, s.started = start, true
	return s
}

// begins follows a batch from the file as it began; on a workbook a program
// holds, it goes on in the session of the whole change.
func (a *app) begins(path string, b *xlsx.Batch) {
	if a.session == nil || !a.session.held {
		a.session = batchSession(path, b.Start())
	}
}

// ended closes a batch's session on the file it left: none when it saved
// nothing.
func (a *app) ended(b *xlsx.Batch) {
	if a.session == nil {
		return
	}
	b.DiscardEmpty(&a.session.written)
	if a.session.held {
		if b.Changed() {
			a.session.tried = b.State() // what a dry run reports on
		} else {
			a.session.after = nil
		}
		return
	}
	if !b.Changed() {
		a.session = nil
		return
	}
	a.session.after = b.Data()
	a.changed = nil
}

// add takes in what an editor did, once it saved (or rendered, in a dry
// run).
func (s *session) add(ed book.Editor) {
	t, ok := ed.(book.Tracked)
	if !ok {
		return
	}
	if !s.started {
		s.before, s.started = t.Before(), true
	}
	if out := t.After(); out != nil || !s.held {
		s.after = out
	}
	if vo, ok := ed.(book.ValuesOnly); ok && vo.HoldsValues() {
		s.valuesOnly = true
	}
	if wb := ed.Workbook(); wb != nil {
		s.order = wb.SheetNames()
		for _, sh := range wb.Sheets {
			s.hides = s.hides || sh.Hidden || len(sh.HiddenRows)+len(sh.HiddenCols) > 0
		}
	}
	for _, ef := range t.Effects() {
		s.effects(ef)
	}
}

func movedWrites(marks *xlsx.Marks, op xlsx.LineOp) xlsx.Marks {
	var written xlsx.Marks
	for key, cells := range marks.Sheets() {
		sheet := marks.Name(key)
		for row, col := range cells.All() {
			if q, name, ok := opMove(op, cellPos{key, row, col}, sheet); ok {
				written.Add(q.sheet, name, q.row, q.col)
			}
		}
	}
	return written
}

// effects takes in one part of a session: its moves of rows, columns and
// sheets carry what earlier parts found to where it is now.
func (s *session) effects(ef xlsx.Effects) {
	if ef.DeletedFrom != nil {
		s.deleted = append(s.deleted, s.deletedOutOfSight(ef.DeletedFrom, ef.Ops)...)
	}
	s.went = append(s.went, ef.Went...)
	for _, op := range ef.Names {
		s.nameRenamed(op)
	}
	for _, op := range ef.Ops {
		s.ops = append(s.ops, op)
		s.given = op.MoveGiven(s.given)
		if s.cells.Len() > 0 {
			sheet := strings.ToLower(op.Sheet)
			s.cells = s.cells.Moved(func(row, col int) (int, int, bool) {
				q, _, ok := opMove(op, cellPos{sheet, row, col}, op.Sheet)
				return q.row, q.col, ok
			})
		}
		written := movedWrites(&s.written, op)
		if s.perScript != nil {
			*s.perScript = movedWrites(s.perScript, op)
		}
		results := map[cellPos]*resultTrack{}
		for p, r := range s.results {
			if q, name, ok := opMove(op, p, r.sheet); ok {
				r.sheet = name
				results[q] = r
			}
		}
		typed := map[cellPos]xlsx.TypedCell{}
		for p, c := range s.typed {
			if p.sheet == "" {
				typed[p] = c
			} else if q, _, ok := opMove(op, p, p.sheet); ok {
				typed[q] = c
			}
		}
		s.written, s.results, s.typed = written, results, typed
		looks := map[cellPos]xlsx.NewLook{}
		for p, l := range s.looks {
			q, name, ok := opMove(op, p, l.Sheet)
			if l.Header && ok {
				var head cellPos
				head, _, ok = opMove(op, cellPos{p.sheet, l.From, 0}, l.Sheet)
				l.From = head.row
			}
			if ok {
				l.Sheet, l.Row, l.Col = name, q.row, q.col
				looks[q] = l
			}
		}
		s.looks = looks
		apart := map[cellPos]xlsx.Apart{}
		for p, a := range s.apart {
			if q, name, ok := opMove(op, p, a.Sheet); ok {
				a.Sheet, a.Row, a.Col = name, q.row, q.col
				apart[q] = a
			}
		}
		s.apart = apart
		kept := map[cellPos]xlsx.Kept{}
		for p, c := range s.kept {
			if q, name, ok := opMove(op, p, c.Sheet); ok {
				c.Sheet, c.Row, c.Col = name, q.row, q.col
				kept[q] = c
			}
		}
		s.kept = kept
	}
	s.cells.Join(&ef.Cells)
	s.given, s.hides = append(s.given, ef.Given...), s.hides || ef.Hid
	maps.DeleteFunc(s.typed, func(p cellPos, _ xlsx.TypedCell) bool { return ef.Written.Has(p.sheet, p.row, p.col) })
	for _, c := range ef.Typed {
		if s.typed == nil {
			s.typed = map[cellPos]xlsx.TypedCell{}
		}
		s.typed[cellPos{c.Sheet, c.Row, c.Col}] = c
	}
	// Left empty before, and written since.
	maps.DeleteFunc(s.apart, func(p cellPos, _ xlsx.Apart) bool { return ef.Written.Has(p.sheet, p.row, p.col) })
	maps.DeleteFunc(s.kept, func(p cellPos, _ xlsx.Kept) bool { return ef.Written.Has(p.sheet, p.row, p.col) })
	for _, c := range ef.Kept {
		s.kept[cellPos{strings.ToLower(c.Sheet), c.Row, c.Col}] = c
	}
	for _, a := range ef.Apart {
		s.apart[cellPos{strings.ToLower(a.Sheet), a.Row, a.Col}] = a
	}
	s.parts++
	s.did = append(s.did, ef.Did...)
	for _, l := range ef.Looks {
		s.looks[cellPos{strings.ToLower(l.Sheet), l.Row, l.Col}] = l
	}
	mine := map[cellPos]bool{}
	for _, rc := range ef.Results {
		p := cellPos{strings.ToLower(rc.Sheet), rc.Row, rc.Col}
		mine[p] = true
		if r := s.results[p]; r != nil {
			r.after, r.now, r.why = rc.After, rc.Now, rc.Why
			if rc.Written {
				r.carried, r.blank = rc.Carried, rc.Blank
			}
			r.written = r.written || rc.Written
			r.reached = r.reached || rc.Reached
			continue
		}
		s.results[p] = &resultTrack{sheet: rc.Sheet, written: rc.Written, carried: rc.Carried, blank: rc.Blank, reached: rc.Reached, before: rc.Before, was: rc.Was, stale: rc.Stale, after: rc.After, now: rc.Now, why: rc.Why}
	}
	s.written.Join(&ef.Written)
	if s.perScript != nil {
		s.perScript.Join(&ef.Written)
	}
	// Written over with something else: what it computed before is gone with it.
	maps.DeleteFunc(s.results, func(p cellPos, _ *resultTrack) bool {
		return !mine[p] && ef.Written.Has(p.sheet, p.row, p.col)
	})
}

// follows tells whether the session holds a result for the cell (s may be
// nil).
func (s *session) follows(sheet string, row, col int) bool {
	if s == nil {
		return false
	}
	_, ok := s.results[cellPos{strings.ToLower(sheet), row, col}]
	return ok
}

// opMove is where a change of lines puts a cell (false: it took it).
func opMove(op xlsx.LineOp, p cellPos, sheet string) (cellPos, string, bool) {
	if op.Move {
		// Cut and pasted: the cells of the source go with it; those it was
		// pasted over are gone.
		switch {
		case p.sheet == strings.ToLower(op.Sheet) && op.Src.Contains(p.row, p.col):
			return cellPos{strings.ToLower(op.To), p.row + op.DR, p.col + op.DC}, op.To, true
		case p.sheet == strings.ToLower(op.To) && movedTo(op).Contains(p.row, p.col):
			return p, sheet, false
		}
		return p, sheet, true
	}
	if p.sheet != strings.ToLower(op.Sheet) {
		return p, sheet, true
	}
	switch {
	case op.Gone:
		return p, sheet, false
	case op.Rename != "":
		p.sheet = strings.ToLower(op.Rename)
		return p, op.Rename, true
	}
	if op.R2 > 0 && (p.row < op.R1 || p.row > op.R2) || op.C2 > 0 && (p.col < op.C1 || p.col > op.C2) {
		return p, sheet, true
	}
	at := &p.row
	if op.Cols {
		at = &p.col
	}
	n, ok := lineMove(op, *at)
	*at = n
	return p, sheet, ok
}

// movedTo is where cells cut and pasted went.
func movedTo(op xlsx.LineOp) grid.Range {
	return grid.Range{R1: op.Src.R1 + op.DR, C1: op.Src.C1 + op.DC, R2: op.Src.R2 + op.DR, C2: op.Src.C2 + op.DC}
}

// movedCells tells the command's session of cells cut and pasted (sheets
// move): what an earlier step found in them is where they went, and the
// features they carried are found there.
func (a *app) movedCells(path, from string, src grid.Range, to string, dr, dc int) {
	if a.session == nil {
		a.session = newSession(path)
	}
	a.session.effects(xlsx.Effects{Ops: []xlsx.LineOp{{Sheet: from, Move: true, Src: src, To: to, DR: dr, DC: dc}}})
}

// lineMove is where a change of lines puts line n.
func lineMove(op xlsx.LineOp, n int) (int, bool) {
	switch {
	case op.N > 0 && n >= op.At:
		return n + op.N, true
	case op.N < 0 && n >= op.At-op.N:
		return n + op.N, true
	case op.N < 0 && n >= op.At:
		return 0, false
	}
	return n, true
}

// shiftRef gives a reference of the file before (a range or cell, perhaps
// with its sheet; unqualified ones are on home) where the session's lines
// moved it: "" when they took it.
func (s *session) shiftRef(home, ref string) string {
	sheet, body, qualified := home, ref, false
	if i := strings.LastIndex(ref, "!"); i >= 0 {
		if strings.Contains(ref[:i], ":") {
			// A span follows renames of either end, not the lines
			// inserted or removed on any one sheet of it.
			for _, op := range s.ops {
				if op.Rename != "" {
					ref = formula.RenameSheet(ref, op.Sheet, op.Rename)
				}
			}
			return ref
		}
		sheet, body, qualified = strings.Trim(ref[:i], "'"), ref[i+1:], true
		sheet = strings.ReplaceAll(sheet, "''", "'")
	}
	rg, err := grid.ParseRange(strings.ReplaceAll(body, "$", ""))
	if err != nil {
		return ref
	}
	was, renamed, across := rg, false, false
	for _, op := range s.ops {
		if !strings.EqualFold(op.Sheet, sheet) {
			continue
		}
		switch {
		case op.Move:
			// Cut and pasted whole, it went with the cells; else it stays.
			if op.Src.Contains(rg.R1, rg.C1) && op.Src.Contains(rg.R2, rg.C2) {
				rg.R1, rg.C1, rg.R2, rg.C2 = rg.R1+op.DR, rg.C1+op.DC, rg.R2+op.DR, rg.C2+op.DC
				if !strings.EqualFold(op.To, sheet) {
					sheet, renamed, across = op.To, true, true
				}
			}
			continue
		case op.Gone:
			return ""
		case op.Rename != "":
			sheet, renamed = op.Rename, true
			continue
		}
		if op.R2 > 0 && (rg.R1 < op.R1 || rg.R2 > op.R2) || op.C2 > 0 && (rg.C1 < op.C1 || rg.C2 > op.C2) {
			continue // not wholly in the rows that moved
		}
		lo, hi, top := &rg.R1, &rg.R2, grid.MaxRows
		if op.Cols {
			lo, hi, top = &rg.C1, &rg.C2, grid.MaxCols
		}
		if *lo == 1 && *hi == top {
			continue // whole columns (or rows) stay whole
		}
		a, okA := lineMove(op, *lo)
		if !okA {
			a = op.At // the first line left after the ones deleted
		}
		b, okB := lineMove(op, *hi)
		if !okB {
			b = op.At - 1
		}
		if b < a {
			return ""
		}
		*lo, *hi = a, b
	}
	if rg == was && !renamed {
		return ref
	}
	out := rg.String()
	if rg == was {
		out = strings.ReplaceAll(body, "$", "")
	} else if rg.R1 == rg.R2 && rg.C1 == rg.C2 && !strings.Contains(body, ":") {
		out = grid.CellName(rg.R1, rg.C1)
	}
	if qualified || across {
		return grid.QuoteSheet(sheet) + "!" + out
	}
	return out
}

// renamed maps each sheet of the file before (lower-cased) to its name now,
// "" for one deleted.
func (s *session) renamed() map[string]string {
	out := map[string]string{}
	now := map[string]string{} // name now (lower-cased) → first name, lower-cased
	for _, op := range s.ops {
		if op.Move {
			continue
		}
		k := strings.ToLower(op.Sheet)
		first, ok := now[k]
		if !ok {
			first = k
		}
		switch {
		case op.Gone:
			out[first] = ""
			delete(now, k)
		case op.Rename != "":
			out[first] = op.Rename
			delete(now, k)
			now[strings.ToLower(op.Rename)] = first
		}
	}
	return out
}

// report works out the short form.
func (s *session) report() *changeReport {
	r := &changeReport{sorted: s.sorted, ValuesOnly: s.valuesOnly, Uncounted: s.uncounted, Cells: s.written.Len()}
	defer func() {
		for _, w := range s.went {
			if msg := partialSort(w); msg != "" && !slices.Contains(r.ToCheck, msg) {
				r.ToCheck = append(r.ToCheck, msg)
			}
		}
	}()
	if s.valuesOnly {
		var cells xlsx.CellSet // s stays as it is: others may be reading it
		cells.Join(&s.cells)
		for _, own := range s.written.Sheets() { // by a step of the full editor
			cells.Join(own)
		}
		r.Cells = cells.Len()
		return r
	}
	order := map[string]int{}
	for i, n := range s.order {
		order[strings.ToLower(n)] = i + 1
	}
	var keys []cellPos
	for p := range s.results {
		keys = append(keys, p)
	}
	sort.Slice(keys, func(i, j int) bool {
		a, b := keys[i], keys[j]
		if a.sheet != b.sheet {
			oa, ob := order[a.sheet], order[b.sheet]
			if oa == 0 || ob == 0 || oa == ob {
				return oa != 0 && ob == 0 || (oa == 0) == (ob == 0) && a.sheet < b.sheet
			}
			return oa < ob
		}
		if a.row != b.row {
			return a.row < b.row
		}
		return a.col < b.col
	})
	whys := map[string]*changeUnknown{}
	var whyOrder []string
	for _, p := range keys {
		t := s.results[p]
		w := t.written || s.written.Has(p.sheet, p.row, p.col)
		ref := grid.FormatRef(t.sheet, grid.Range{R1: p.row, C1: p.col, R2: p.row, C2: p.col})
		before := ""
		if !w && t.was {
			before = showCell(t.before)
		}
		cv := changeValue{Cell: ref, Before: before, After: showCell(t.after)}
		switch {
		case !t.now:
			if !w && !t.was || w && t.blank {
				// Nothing known before, or a formula that had no result
				// and still has none: nothing new.
				continue
			}
			r.Unknown++
			root, _ := rootReason(t.why)
			u := whys[root]
			if u == nil {
				u = &changeUnknown{Why: root}
				whys[root] = u
				whyOrder = append(whyOrder, root)
			}
			u.Count++
			if len(u.Cells) < changeListed {
				u.Cells = append(u.Cells, ref)
			}
			continue
		case !w && (t.was || t.stale && t.reached) && !xlsx.SameResult(t.before, t.after):
			r.Moved++
			if len(r.MovedList) < changeListed {
				r.MovedList = append(r.MovedList, cv)
			}
		}
		// An error is new unless the formula showed one before: where it
		// came from (a sort or move), or the result it had before a rewrite.
		// A formula the change reached that stored no result (openpyxl's
		// and XlsxWriter's) shows one now: nothing says it showed one
		// before, so it is counted, and told so.
		if t.after.Kind == grid.Error && !t.carried && (w || t.was || t.reached) && !(t.was && t.before.Kind == grid.Error) {
			r.Errors++
			if !w && !t.was && !t.stale {
				cv.NoResultBefore = true
			}
			if len(r.ErrorList) < changeListed {
				r.ErrorList = append(r.ErrorList, cv)
			}
		}
	}
	sort.SliceStable(whyOrder, func(i, j int) bool { return whys[whyOrder[i]].Count > whys[whyOrder[j]].Count })
	for _, w := range whyOrder {
		r.UnknownList = append(r.UnknownList, *whys[w])
	}
	r.Did = s.tookIn()
	r.Unlike = groupApart(s.apart, order)
	r.Kept, r.MoreKept = s.keptFormats(order)
	before, after := s.compare(r)
	r.OutOfSight = slices.Concat(s.deleted, s.outOfSight(order, after))
	r.Formats = s.formats(order, before, after)
	s.underHeaders(r)
	r.Did = append(slices.DeleteFunc(slices.Clip(r.took), func(string) bool { return false }), r.Did...)
	return r
}

// tookIn is what the command did by itself, an Excel table's range being the
// one the last step left.
func (s *session) tookIn() []string {
	if s.parts < 2 && len(s.ops) == 0 || !slices.ContainsFunc(s.did, tableGrew.MatchString) {
		return s.did
	}
	at, err := xlsx.TableRanges(s.after)
	if err != nil {
		return s.did
	}
	out := make([]string, len(s.did))
	for i, d := range s.did {
		if g := tableGrew.FindStringSubmatch(d); g != nil {
			if now, ok := at[strings.ToLower(g[2])]; ok {
				d = g[1] + now
			} else { // gone since
				d = strings.TrimSuffix(g[1], ": it is now ")
			}
		}
		out[i] = d
	}
	return out
}

var tableGrew = regexp.MustCompile(`^(Excel table (\S+) took in .*: it is now )\S+$`)

// formats groups what is so of new cells' looks in the file the command
// left. Where both versions were read (before and after, nil when too large
// to), it is judged on them, as check --against judges two files: steps
// that fill, clear or format the same cells do not matter then. Otherwise
// it is what each step noted, less what a later one put right.
func (s *session) formats(order map[string]int, before, after *grid.Workbook) *changeFormats {
	var looks []xlsx.NewLook
	judged, ok := s.judge(before, after)
	for _, l := range s.looks {
		if !ok || l.Header { // a new row still empty is not told from any other in the file
			looks = append(looks, l)
		}
	}
	if s.parts > 1 {
		// A later step may have formatted them.
		if now, err := xlsx.RecheckLooks(s.after, looks); err == nil {
			looks = now
		}
	}
	for _, l := range judged {
		if !l.Header || !slices.ContainsFunc(looks, func(o xlsx.NewLook) bool { return o.Header && o.Sheet == l.Sheet && o.Row == l.Row }) {
			looks = append(looks, l)
		}
	}
	return groupLooks(looks, order, s.path, changeListed)
}

// deletedRows identifies whole rows of one sheet deleted from the bottom
// up. A report should no more replay those moves per cell than an editor.
func (s *session) deletedRows() (string, *grid.Deletions) {
	if len(s.ops) < 2 {
		return "", nil
	}
	var runs []grid.Run
	for i, op := range s.ops {
		if op.N >= 0 || op.Cols || op.C2 != 0 || op.R2 != 0 || op.Sheet != s.ops[0].Sheet ||
			i > 0 && op.At-op.N > s.ops[i-1].At {
			return "", nil
		}
		runs = append(runs, grid.Run{From: op.At, To: op.At - op.N - 1})
	}
	return strings.ToLower(s.ops[0].Sheet), grid.Deleted(runs)
}

// judgeMoves bounds the work of following the cells of the file before
// through the session's moves (cells times moves): about 0.2 s.
const judgeMoves = 10_000_000

// judge finds the new cells unlike their column, and the new rows like a
// header, on the two versions; false when it cannot.
func (s *session) judge(before, after *grid.Workbook) ([]xlsx.NewLook, bool) {
	if before == nil || after == nil || s.uncounted {
		return nil, false
	}
	cells := 0
	for _, sa := range before.Sheets {
		sa.Each(sa.Used(), func(_, _ int, _ *grid.Cell) { cells++ })
	}
	if cells*len(s.ops) > judgeMoves {
		return nil, false
	}
	target, deleted := s.deletedRows()
	had, rows := map[cellPos]bool{}, map[cellPos]bool{}
	names := map[string]bool{}
	for _, sa := range before.Sheets {
		sa.Each(sa.Used(), func(row, col int, c *grid.Cell) {
			if c.IsEmpty() {
				return
			}
			p, name, ok := cellPos{strings.ToLower(sa.Name), row, col}, sa.Name, true
			if deleted != nil {
				if p.sheet == target {
					if p.row, ok = deleted.Now(p.row); !ok {
						return
					}
				}
			} else {
				for _, op := range s.ops {
					if p, name, ok = opMove(op, p, name); !ok {
						return
					}
				}
			}
			names[p.sheet], had[p], rows[cellPos{p.sheet, p.row, 0}] = true, true, true
		})
	}
	var out []xlsx.NewLook
	for _, sb := range after.Sheets {
		k := strings.ToLower(sb.Name)
		if !names[k] || sb.Used().Empty() {
			continue
		}
		more, err := xlsx.LooksAgainst(s.after, after, sb,
			func(row, col int) bool { return had[cellPos{k, row, col}] },
			func(row int) bool { return rows[cellPos{k, row, 0}] })
		if err != nil {
			return nil, false
		}
		out = append(out, more...)
	}
	return out, true
}

// groupLooks lists looks a run of a column (or of rows) at a time: nil for
// none.
func groupLooks(looks []xlsx.NewLook, order map[string]int, path string, most int) *changeFormats {
	if len(looks) == 0 {
		return nil
	}
	sort.Slice(looks, func(i, j int) bool {
		a, b := looks[i], looks[j]
		if a.Sheet != b.Sheet {
			return order[strings.ToLower(a.Sheet)] < order[strings.ToLower(b.Sheet)]
		}
		if a.Col != b.Col {
			return a.Col < b.Col
		}
		return a.Row < b.Row
	})
	out := &changeFormats{}
	for i := 0; i < len(looks); {
		a, j := looks[i], i+1
		for j < len(looks) {
			b := looks[j]
			b.Row -= j - i
			if b != a {
				break
			}
			j++
		}
		if a.Header {
			rows, below := lineRange(a.Sheet, a.Row, a.Row+j-i-1, false), a.Row+j-i
			out.HeaderRows = append(out.HeaderRows, headerRows{rows, lineRange(a.Sheet, a.From, a.From, false),
				fmt.Sprintf("sheets copy %s %s %s --look", shellQuote(path), shellQuote(fmt.Sprintf("%s!%d:%d", grid.QuoteSheet(a.Sheet), below, below)), shellQuote(rowsSpec(rows)))})
		} else {
			out.Cells += j - i
			if len(out.Unlike) < most {
				out.Unlike = append(out.Unlike, unlikeCells{grid.FormatRef(a.Sheet, grid.Range{R1: a.Row, C1: a.Col, R2: a.Row + j - i - 1, C2: a.Col}), a.Has, a.Want, j - i})
			}
		}
		i = j
	}
	if n := len(out.HeaderRows) - most; n > 0 {
		out.HeaderRows, out.MoreHeaderRows = out.HeaderRows[:most], n
	}
	return out
}

// rowsSpec is a reference to one row as the commands read a range: 2:2.
func rowsSpec(rows string) string {
	sheet, row, _ := strings.Cut(rows[strings.LastIndex(rows, "!")+1:], ":")
	if row == "" {
		row = sheet
	}
	return rows[:strings.LastIndex(rows, "!")+1] + sheet + ":" + row
}

func itsColumn(cells int) string {
	if cells == 1 {
		return "its column"
	}
	return "their column"
}

// printFormats prints them: one line for rows, one for cells.
func (a *app) printFormats(f *changeFormats) {
	if f == nil {
		return
	}
	if f.MoreHeaderRows > 0 {
		a.printf("formats: and %s like the header above\n", plural(f.MoreHeaderRows, "more place"))
	}
	if f.Cells == 0 {
		return
	}
	var parts []string
	listed := 0
	for _, u := range f.Unlike {
		parts = append(parts, fmt.Sprintf("%s %s, column %s", u.Range, u.Has, u.Column))
		listed += u.n
	}
	a.printf("formats: %s unlike %s: %s%s\n", plural(f.Cells, "new cell"), itsColumn(f.Cells),
		strings.Join(parts, "; "), more(f.Cells, listed))
}

// compare reads the features lost and the lint off the file before and
// after, side by side. It returns the two as read for the lint, nil where
// they were not.
func (s *session) compare(r *changeReport) (before, after *grid.Workbook) {
	if s.after == nil || !isXLSX(s.after) {
		return nil, nil
	}
	var wg fault.Group
	var fa, fb []xlsx.Feature
	var na, nb int // rules past the bound, on each side
	var lintA, lintB []lint.Finding
	lintable := sheetBytes(s.before) <= lintBytes && sheetBytes(s.after) <= lintBytes
	run := func(fn func()) {
		wg.Go("comparing two versions", fn)
	}
	old, saved := xlsx.Unpack(s.before), xlsx.Unpack(s.after)
	if s.before != nil && isXLSX(s.before) {
		run(func() { fa, na, _ = old.FeaturesWithin(featureRules) })
		if !s.uncounted {
			run(func() { r.Cleanup = old.InheritedCleanup() })
		}
		if lintable {
			run(func() {
				if wb, err := xlsx.ReadBytes(s.before); err == nil {
					before = wb
					lintA = lint.Check(wb, lint.Options{Rules: ruleFormulas(old)})
				}
			})
		}
	}
	run(func() { fb, nb, _ = saved.FeaturesWithin(featureRules) })
	failed := false
	if lintable {
		run(func() {
			wb, err := xlsx.ReadBytes(s.after)
			if err != nil {
				failed = true
				return
			}
			after = wb
			lintB = lint.Check(wb, lint.Options{Rules: ruleFormulas(saved)})
		})
	}
	put := s.added()
	var was, now *xlsx.Lines
	if s.finishes() {
		sheets, long := put.Sheets(), put.Long()
		run(func() { now = saved.Lines(sheets, long...) })
		run(func() {
			named := func(names []string) []string {
				out := make([]string, len(names))
				for i, n := range names {
					out[i] = put.Named(n)
				}
				return out
			}
			was = old.Lines(named(sheets), named(long)...)
		})
	}
	wg.Wait()
	r.locked = s.lockedEdits(old, saved)
	if was != nil {
		s.finish(r, was, now, put, fb)
	}
	if na > 0 || nb > 0 {
		// Rules are compared on both sides or on neither.
		fa, fb = withoutRules(fa), withoutRules(fb)
		r.RulesNotCompared = max(na, nb)
	}
	if len(fa) > 0 {
		for _, op := range s.names {
			fa = renameFeatures(fa, op)
		}
		// Feature comparison supplies the current home of an unqualified
		// reference. Replay the session from its original sheet, including
		// any line edits made before the sheet was renamed.
		renamed := s.renamed()
		original := map[string]string{}
		for first, now := range renamed {
			if now != "" {
				original[strings.ToLower(now)] = first
			}
		}
		shift := func(home, ref string) string {
			if first, ok := original[strings.ToLower(home)]; ok {
				home = first
			}
			return s.shiftRef(home, ref)
		}
		lost, changed := compareFeaturesAcross(fa, fb, renamed, tableRenames(fa, fb, renamed), shift, s.uncounted)
		if s.uncounted && len(lost) > 0 {
			// An undo: what the edit it undid renamed or moved (a sheet, the
			// lines a chart stands on) is not the session's to follow, so the
			// two versions are paired as check --against pairs them.
			// What either way finds is there: the pairing by what the sheets
			// hold takes cells cut and pasted to another sheet for a sheet
			// renamed and a column inserted, which moves a chart that stayed.
			if l, c, ok := alignedFeatures(s.before, s.after, fa, fb, true); ok {
				lost, changed = foundByEither(lost, changed, l, c)
			}
		}
		if slices.ContainsFunc(fa, func(f xlsx.Feature) bool { return f.Kind == xlsx.FeaturePivot }) {
			// A source is still checked when the file was too large to lint.
			a, b := before, after
			if a == nil {
				a, _ = xlsx.ReadBytes(s.before)
			}
			if b == nil {
				b, _ = xlsx.ReadBytes(s.after)
			}
			l, c := pivotChanges(a, b, s.renamed())
			lost, changed = append(l, lost...), append(c, changed...)
		}
		r.Did = append(slices.Clip(r.Did), s.leftBehind(fa, fb)...)
		r.FeaturesLost = len(lost)
		r.FeaturesLostList = lost[:min(len(lost), changeListed)]
		if len(changed) > 0 {
			r.FeaturesChanged = len(changed)
			r.FeaturesChangedList = changed[:min(len(changed), changeListed)]
		}
	}
	switch {
	case !lintable:
		r.Lint = &changeLint{Why: "the workbook is too large to lint after every edit; sheets lint " + shellQuote(s.path) + " does"}
	case failed:
		r.Lint = &changeLint{Why: "the file saved could not be read back"}
	default:
		r.Lint = lintDelta(lintA, lintB)
	}
	s.staleFilters(r, before, after)
	return before, after
}

// foundByEither combines two comparisons of the same two versions' features
// (the session's, with the lines and sheets it knows moved, and the pairing
// of the versions as check --against does): a feature is lost only when
// neither finds it, and a rule one finds edited is changed. The second's
// changed list is the one given; the first's has what the second lost.
func foundByEither(lost1 []lostFeature, changed1 []changedFeature, lost2 []lostFeature, changed2 []changedFeature) ([]lostFeature, []changedFeature) {
	key := func(f lostFeature) string { return f.Kind + "\x00" + f.Where + "\x00" + f.What }
	both := map[string]bool{}
	for _, f := range lost1 {
		both[key(f)] = true
	}
	lost := []lostFeature{}
	changed := changed2
	for _, f := range lost2 {
		if both[key(f)] {
			lost = append(lost, f)
			continue
		}
		for _, c := range changed1 {
			if c.Kind == f.Kind && c.Where == f.Where {
				changed = append(changed, c)
				break
			}
		}
	}
	return lost, changed
}

// withoutRules is the features less the validations and conditional formats.
func withoutRules(fs []xlsx.Feature) []xlsx.Feature {
	var out []xlsx.Feature
	for _, f := range fs {
		if f.Kind != xlsx.FeatureValidation && f.Kind != xlsx.FeatureCond {
			out = append(out, f)
		}
	}
	return out
}

// lintDelta compares two lint runs, rule by rule, by the cells found.
func lintDelta(before, after []lint.Finding) *changeLint {
	type count struct {
		sev           lint.Severity
		before, after int
		msg           string
	}
	cells := func(f lint.Finding) int { return max(1, len(f.Cells)) }
	seen := map[string]bool{}
	by := map[string]*count{}
	var rules []string
	at := func(f lint.Finding) *count {
		c := by[f.Rule]
		if c == nil {
			c = &count{sev: f.Severity}
			by[f.Rule] = c
			rules = append(rules, f.Rule)
		}
		return c
	}
	stale := func(f lint.Finding) bool { return f.Rule == "stale-filter" } // told with what is to finish
	before, after = slices.DeleteFunc(slices.Clone(before), stale), slices.DeleteFunc(slices.Clone(after), stale)
	for _, f := range before {
		at(f).before += cells(f)
		seen[f.Rule+"\x00"+f.Sheet+"\x00"+f.Message] = true
	}
	for _, f := range after {
		c := at(f)
		c.after += cells(f)
		if c.msg == "" && !seen[f.Rule+"\x00"+f.Sheet+"\x00"+f.Message] {
			c.msg = f.Message
			if f.Sheet != "" && len(f.Cells) > 0 {
				c.msg = grid.QuoteSheet(f.Sheet) + "!" + f.Cells[0] + ": " + f.Message
			}
		}
	}
	out := &changeLint{Compared: true}
	for _, rule := range rules {
		c := by[rule]
		d := c.after - c.before
		if d == 0 {
			continue
		}
		(&out.Added).add(c.sev, max(d, 0))
		(&out.Removed).add(c.sev, max(-d, 0))
		switch c.sev {
		case lint.Error:
			out.Errors += d
		case lint.Warning:
			out.Warnings += d
		default:
			out.Notes += d
		}
		cr := changeRule{Rule: rule, Severity: c.sev, Before: c.before, After: c.after}
		if d > 0 {
			cr.Message = c.msg
		}
		out.Rules = append(out.Rules, cr)
	}
	sort.SliceStable(out.Rules, func(i, j int) bool {
		a, b := out.Rules[i], out.Rules[j]
		if (a.After > a.Before) != (b.After > b.Before) {
			return a.After > a.Before
		}
		return a.Severity > b.Severity
	})
	if len(out.Rules) > changeRules {
		out.Rules = out.Rules[:changeRules]
	}
	return out
}

// isXLSX tells a workbook package from a CSV file's bytes.
func isXLSX(b []byte) bool { return bytes.HasPrefix(b, []byte("PK")) }

// sheetBytes is the size of a package's worksheets, unpacked: what reading
// it for the lint costs.
func sheetBytes(b []byte) uint64 {
	if b == nil {
		return 0
	}
	zr, err := zip.NewReader(bytes.NewReader(b), int64(len(b)))
	if err != nil {
		return 0
	}
	var n uint64
	for _, f := range zr.File {
		if strings.HasPrefix(strings.ToLower(f.Name), "xl/worksheets/") {
			n += f.UncompressedSize64
		}
	}
	return n
}

// track takes in what an editor did, once it saved: a command's own
// session, or the batch's when the command is one of its steps.
func (a *app) track(path string, ed book.Editor) {
	if a.session == nil {
		a.session = newSession(path)
	}
	a.session.add(ed)
	if wb := ed.Workbook(); wb != nil {
		a.wrong(path, wb)
	}
	a.changed = nil
}

// trackBytes takes in a change made without an editor (fmt, check --fix):
// the file before and after, and the results it stored.
func (a *app) trackBytes(path string, before, after []byte, results ...xlsx.ResultChange) {
	if a.session == nil {
		a.session = newSession(path)
	}
	s := a.session
	if !s.started {
		s.before, s.started = before, true
	}
	s.after = after
	s.valuesOnly = !isXLSX(after)
	s.effects(xlsx.Effects{Results: results})
	a.changed = nil
}

// gave tells the session of cells a change made without an editor gave something,
// their ranges apart by blanks.
func (a *app) gave(sheet, ranges string) {
	for _, r := range strings.Fields(ranges) {
		if rg, err := grid.ParseRange(r); err == nil {
			a.session.given = append(a.session.given, xlsx.Given{Sheet: sheet, Range: rg})
		}
	}
	a.session.hides = true
}

var filledColumn = regexp.MustCompile(`(?:^|, )([A-Z]{1,3}) =`)

// filledColumns are the columns of "D =[@Price]*2, F =B{r}": "D F".
func filledColumns(s string) string {
	var cols []string
	for _, m := range filledColumn.FindAllStringSubmatch(s, -1) {
		cols = append(cols, m[1])
	}
	return strings.Join(cols, " ")
}

const noChangeLine = "change: nothing changed\n"

// printChange prints the short form: at most 13 lines (the head, what
// moved, the new errors, three reasons for unknowns and the rest counted,
// the features lost, those changed, the rules not compared, three lint
// rules), under what it did by itself and the looks it left.
func (a *app) printChange(r *changeReport) {
	if r != nil && r.Unchanged {
		a.printf(noChangeLine)
		return
	}
	if r == nil {
		return
	}
	did := r.Did
	if len(a.filled) > 0 { // printWrite said it
		did = slices.DeleteFunc(slices.Clone(did), func(d string) bool {
			return strings.HasPrefix(d, "filled the calculated") && slices.Contains(a.filled, filledColumns(d[strings.Index(d, ": ")+2:]))
		})
	}
	for i, d := range did {
		if i == changeListed {
			a.printf("as Excel does: %d more like these\n", len(did)-i)
			break
		}
		a.printf("%s\n", d)
	}
	if len(r.Cleanup) > 0 {
		a.printf("also removed from the original file: %s\n", strings.Join(r.Cleanup, ", "))
	}
	a.printUnlike(r.Unlike)
	a.printFormats(r.Formats)
	a.printOutOfSight(r.OutOfSight)
	a.printKept(r.Kept, r.MoreKept)
	if r.locked != "" {
		a.printf("warning: %s\n", r.locked)
	}
	head := "change: " + plural(r.Cells, "cell") + " written"
	if r.ValuesOnly && !r.Uncounted {
		a.printf("%s (a CSV file holds values only)\n", head)
		return
	}
	lost := plural(r.FeaturesLost, "feature") + " lost"
	if r.FeaturesChanged > 0 {
		lost += fmt.Sprintf(" (%d changed)", r.FeaturesChanged)
	}
	if r.Uncounted {
		head = "change: cells not compared (an undo restores the file as it was), " + lost
	} else {
		beyond := ""
		if r.sorted {
			beyond = " beyond those"
		}
		if r.Cells == 0 {
			head = "change: "
		} else {
			head += ", "
		}
		head += fmt.Sprintf("%s moved"+beyond+", %s, %s, %s", plural(r.Moved, "value"), plural(r.Errors, "new error"), plural(r.Unknown, "new unknown"), lost)
	}
	if r.RulesNotCompared > 0 {
		head += " (rules not compared)"
	}
	if l := r.Lint; l != nil {
		head += ", lint " + lintHead(l)
	}
	a.printf("%s\n", head)
	if len(r.MovedList) > 0 {
		var parts []string
		unsaid := ""
		for _, v := range r.MovedList {
			if v.Before == "" {
				parts = append(parts, v.Cell+" → "+v.After)
				unsaid = "; no value before the arrow: the file marks its old result as out of date"
				continue
			}
			parts = append(parts, fmt.Sprintf("%s %s → %s", v.Cell, v.Before, v.After))
		}
		a.printf("moved: %s%s%s\n", strings.Join(parts, ", "), more(r.Moved, len(r.MovedList)), unsaid)
	}
	if len(r.ErrorList) > 0 {
		var parts []string
		for _, v := range r.ErrorList {
			p := v.Cell + " " + v.After
			if v.Before != "" {
				p += " (was " + v.Before + ")"
			} else if v.NoResultBefore {
				p += " (no result stored before)"
			}
			parts = append(parts, p)
		}
		a.printf("new errors: %s%s\n", strings.Join(parts, ", "), more(r.Errors, len(r.ErrorList)))
	}
	for i, u := range r.UnknownList {
		if i == changeWhys {
			rest := 0
			for _, v := range r.UnknownList[i:] {
				rest += v.Count
			}
			a.printf("unknown: %d more for other reasons\n", rest)
			break
		}
		a.printf("unknown: %s%s: %s\n", strings.Join(u.Cells, ", "), more(u.Count, len(u.Cells)), u.Why)
	}
	if len(r.FeaturesLostList) > 0 {
		var parts []string
		for _, f := range r.FeaturesLostList {
			p := strings.ReplaceAll(f.Kind, "_", " ") + " " + f.Where
			if f.What != "" {
				p += " (" + f.What + ")"
			}
			parts = append(parts, p)
		}
		a.printf("lost: %s%s\n", strings.Join(parts, ", "), more(r.FeaturesLost, len(r.FeaturesLostList)))
	}
	if len(r.FeaturesChangedList) > 0 {
		var parts []string
		for _, f := range r.FeaturesChangedList {
			before, after := grid.CutApart(f.Before, f.After, 60)
			parts = append(parts, fmt.Sprintf("%s %s (%s → %s)", strings.ReplaceAll(f.Kind, "_", " "), f.Where, before, after))
		}
		a.printf("changed: %s%s\n", strings.Join(parts, ", "), more(r.FeaturesChanged, len(r.FeaturesChangedList)))
	}
	if r.RulesNotCompared > 0 {
		a.printf("lost: validations and conditional formats not compared (%s, more than %s: sheets check --against compares them)\n", plural(r.RulesNotCompared, "rule"), grid.FormatNumber(featureRules))
	}
	if l := r.Lint; l != nil {
		if !l.Compared {
			a.printf("lint: not compared: %s\n", l.Why)
		}
		for _, c := range l.Rules {
			line := fmt.Sprintf("lint: %s %d → %d", c.Rule, c.Before, c.After)
			if c.Message != "" {
				line += ": " + grid.Truncate(c.Message, 120)
			}
			a.printf("%s\n", line)
		}
	}
}

// lintHead says how the lint changed, in a few words.
func lintHead(l *changeLint) string {
	if !l.Compared {
		return "not compared"
	}
	var parts []string
	for _, side := range []struct {
		sign string
		c    lintCounts
	}{{"+", l.Added}, {"-", l.Removed}} {
		for _, x := range []struct {
			n    int
			word string
		}{{side.c.Errors, "error"}, {side.c.Warnings, "warning"}, {side.c.Notes, "note"}} {
			if x.n != 0 {
				parts = append(parts, side.sign+plural(x.n, x.word))
			}
		}
	}
	if len(parts) == 0 {
		return "as before"
	}
	return strings.Join(parts, " ")
}

func abs(n int) int {
	if n < 0 {
		return -n
	}
	return n
}

// more says how many were not listed.
func more(total, listed int) string {
	if total > listed {
		return fmt.Sprintf(" and %s more", grid.FormatNumber(float64(total-listed)))
	}
	return ""
}

// withChange adds the short form to a command's JSON object as "change".
func withChange(v any, r *changeReport) any {
	if r == nil {
		return v
	}
	b, err := marshalPlain(v)
	if err != nil || len(b) < 2 || b[0] != '{' {
		return v
	}
	c, err := marshalPlain(r)
	if err != nil {
		return v
	}
	if r.locked != "" {
		b = withWarning(b, r.locked)
	}
	var out []byte
	out = append(out, b[:len(b)-1]...)
	if len(b) > 2 {
		out = append(out, ',')
	}
	out = append(out, `"change":`...)
	out = append(out, c...)
	out = append(out, '}')
	return json.RawMessage(out)
}

// withWarning adds one to the "warnings" of a JSON object, which it may not have yet.
func withWarning(b []byte, warning string) []byte {
	said, err := marshalPlain(warning)
	var has struct {
		Warnings []json.RawMessage `json:"warnings"`
	}
	if err != nil || json.Unmarshal(b, &has) != nil {
		return b
	}
	if len(has.Warnings) == 0 {
		sep := ","
		if len(b) == 2 {
			sep = ""
		}
		return slices.Concat(b[:len(b)-1], []byte(sep+`"warnings":[`), said, []byte("]}"))
	}
	// The object's own warnings go on, where they stand.
	dec := json.NewDecoder(bytes.NewReader(b))
	for deep := 0; ; {
		tok, err := dec.Token()
		if err != nil {
			return b
		}
		switch tok {
		case json.Delim('{'), json.Delim('['):
			deep++
			continue
		case json.Delim('}'), json.Delim(']'):
			deep--
			continue
		}
		if deep != 1 {
			continue
		}
		if tok != "warnings" { // a key: its value goes by whole
			var v json.RawMessage
			if dec.Decode(&v) != nil {
				return b
			}
			continue
		}
		var v json.RawMessage
		if dec.Decode(&v) != nil {
			return b
		}
		end := int(dec.InputOffset()) - 1 // its ]
		return slices.Concat(b[:end], []byte(","), said, b[end:])
	}
}

// changeReport is nil for a read or a step of a batch. An edit that
// left the file alone says so instead of reporting attempted writes.
func (a *app) changeReport() *changeReport {
	if a.batch {
		return nil
	}
	if a.unchanged {
		return &changeReport{Unchanged: true}
	}
	if a.session == nil || !a.session.started {
		return nil
	}
	if a.changed == nil {
		s := a.session
		// A thin command prints its report before the outer commit.
		// Otherwise ask the claim whether there was a write.
		empty := false
		if !a.held && !a.dryRun && !s.uncounted && a.claims != nil {
			if a.thin {
				empty = xlsx.SameSave(s.path, s.before, s.after)
			} else {
				empty = a.claims.unchanged(s.path)
			}
		}
		if empty {
			a.changed = &changeReport{Unchanged: true}
		} else {
			a.changed = s.report()
		}
	}
	return a.changed
}

// marshalPlain is JSON as printJSON writes it: <, > and & as they are.
func marshalPlain(v any) ([]byte, error) {
	var buf bytes.Buffer
	enc := json.NewEncoder(&buf)
	enc.SetEscapeHTML(false)
	if err := enc.Encode(v); err != nil {
		return nil, err
	}
	return bytes.TrimRight(buf.Bytes(), "\n"), nil
}
