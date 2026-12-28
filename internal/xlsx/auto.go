package xlsx

import (
	"errors"
	"fmt"
	"os"
	"strconv"
	"time"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// Auto edits a large workbook with the streaming editor for as long as it
// can (see stream.go), and with the full editor from the first thing it
// cannot do: the edits made so far are saved into memory and the full
// editor opens that.
type Auto struct {
	path     string
	s        *StreamEditor
	e        *Editor
	warnings []string // from the streaming part of the session
	// data is the file as opened, and handed what the streaming part of
	// the session did, once the full editor took over (see effects.go).
	data   []byte
	handed *Effects
	// typed are the cells typed so far into a workbook with dynamic arrays. The streaming
	// editor takes them where none is in the way, and only a save tells whether what reads
	// them comes to one: then the full editor has them typed again, from the start.
	typed []func(*Editor) error
}

// StreamFrom is the file size from which edits stream; -1 when they never
// do. They do by default: the streaming editor is faster at every size,
// and hands over to the full editor for what it does not do.
// SHEETS_STREAM=never turns it off (for comparing, say), or sets a size
// in bytes.
func StreamFrom() int64 {
	switch v := os.Getenv("SHEETS_STREAM"); v {
	case "never", "off":
		return -1
	default:
		if n, err := strconv.ParseInt(v, 10, 64); err == nil && n >= 0 {
			return n
		}
		return 0 // "", "always"
	}
}

// OpenAuto opens a workbook for editing, streaming while it can; data is
// the file.
func OpenAuto(path string, data []byte) (*Auto, error) {
	s, err := openStream(path, data)
	if err != nil {
		return nil, err
	}
	a := &Auto{path: path, s: s, data: data}
	if s.prefixed() || s.wb.Respelled || s.anyWhatIf() {
		// Only the full editor reads the model inputs of a what-if table.
		// <x:row>, <row r='1'>: the streaming editor reads sheets as Excel writes them.
		if _, err := a.full(); err != nil {
			return nil, err
		}
	}
	return a, nil
}

// Streaming tells whether no edit has needed the full editor so far.
func (a *Auto) Streaming() bool { return a.e == nil }

// allow gives saving its time to compute results; 0: the usual.
func (e *Editor) allow(budget time.Duration) { e.budget = budget }

// leftLate tells whether what was saved, or rendered, leaves out results for want of time.
func (a *Auto) leftLate() bool {
	if a.e != nil {
		return a.e.leftLate()
	}
	return a.s.res != nil && a.s.res.late
}

func (e *Editor) leftLate() bool { return e.res != nil && e.res.late }

func (a *Auto) allow(budget time.Duration) {
	if a.s != nil {
		a.s.budget = budget
	}
	if a.e != nil {
		a.e.allow(budget)
	}
}

// full hands the session to the full editor.
func (a *Auto) full() (*Editor, error) {
	if a.e != nil {
		return a.e, nil
	}
	if typed := a.typed; len(typed) > 0 {
		a.typed = nil
		if err := a.afresh(); err != nil {
			return nil, err
		}
		e, err := a.full()
		for _, set := range typed {
			if err == nil {
				err = set(e)
			}
		}
		return e, err
	}
	if e, err := a.thin(); e != nil || err != nil {
		return e, err
	}
	if err := a.s.settle(); err != nil {
		return nil, err
	}
	data, odd := a.s.data, a.s.wb.Respelled
	// Nothing edited yet: the workbook as read, which the full editor takes over.
	read := func() (*grid.Workbook, map[string]*layout) {
		if a.s.shared {
			a.s.wb = ownCells(a.s.wb) // the editor changes them
		}
		a.s.wb.Path = ""
		return a.s.wb, a.s.laid()
	}
	if len(a.s.ops) > 0 || a.s.changed.Len() > 0 || a.s.filtered != nil {
		var err error
		a.s.laysOut, a.s.written = true, map[cellKey]bool{}
		if data, err = a.s.Render(); err != nil {
			return nil, err
		}
		a.warnings = append(a.warnings, a.s.warnings...)
		ef := a.s.effects()
		a.handed, read = &ef, nil
	} else if odd {
		// What the full editor does not write anew it edits as text, too.
		data, read = spelledSheets(data), nil
	}
	e, err := openEditorOn(a.path, data, read)
	if err != nil {
		return nil, err
	}
	e.budget = a.s.budget
	if a.handed == nil {
		e.reads = a.s.st.told()
	} else {
		if len(a.handed.Ops) > 0 {
			// A row and then its sheet may go. Report all deletions
			// together, before either change moved the hidden cells.
			e.hiddenBefore = hiddenSheets(a.s.wb)
			if e.hiddenBefore != nil {
				e.hiddenBefore.Earlier = a.handed.Ops
			}
			a.handed.DeletedFrom = nil
		}
		// What the streaming part wrote is still this session's.
		e.appended, e.handed = a.s.appended, a.s.changed
		e.typed, e.settled = a.s.typedCells(e), map[cellKey]bool{}
		e.blanks = Marks{}
		for sheet, cells := range a.s.edits {
			for pos, c := range cells {
				e.dates.typed(cellKey{sheet, pos[0], pos[1]}, c.v)
				if sh := e.wb.Sheet(sheet); sh != nil && c.v.Kind == grid.Number {
					id, err := e.styleAt(sh.Name, pos[0], pos[1])
					if err != nil {
						return nil, err
					}
					if text, ok := e.xfsNow().textUnder(id, c.v, e.wb.Date1904); ok {
						if err := e.Set(sh.Name, pos[0], pos[1], text); err != nil {
							return nil, err
						}
						e.noteText(sh.Name, pos[0], pos[1], c.v, text)
						continue
					}
					k := cellKey{sheet, pos[0], pos[1]}
					if stayed, ok := a.s.written[k]; stayed {
						e.noteOwn(k, c.v, id, id)
					} else if ok {
						e.noteOwn(k, c.v, 0, id)
					}
				}
				if c.blank {
					e.blanks.Add(sheet, sheet, pos[0], pos[1])
				}
			}
		}
		for sheet, rows := range a.s.specs {
			for r := range rows {
				e.settled[cellKey{sheet, r, 0}] = true
			}
		}
	}
	a.e, a.s = e, nil
	return e, nil
}

// afresh has the session as it was opened.
func (a *Auto) afresh() error {
	var b *Auto
	var err error
	if a.s.st != nil {
		b, err = OpenState(a.path, a.s.st)
	} else {
		b, err = OpenAuto(a.path, a.data)
	}
	if err != nil {
		return err
	}
	b.allow(a.s.budget)
	a.s, a.e, a.data = b.s, b.e, b.data
	return nil
}

// thin hands the session to the full editor without the rows of the workbook; nil where it
// has to have them.
func (a *Auto) thin() (*Editor, error) {
	by := thinOf(a.path)
	if by == nil || a.s.st == nil || by.Why() != "" {
		return nil, nil
	}
	if why := thinNoCells(a.s.wb); why != "" { // told of what is read, before more is worked out
		by.not(why)
		return nil, nil
	}
	if len(a.s.ops)+a.s.changed.Len() > 0 || a.s.filtered != nil || a.s.sorted != nil {
		by.whole("the edit began with rows")
		return nil, nil
	}
	e, err := thinly(a.path, a.s.st, by)
	if e == nil || err != nil {
		return nil, err
	}
	if b := held(a.path); b != nil {
		e.thin.files = b.files
	}
	e.budget, e.reads = a.s.budget, a.s.st.told()
	a.e, a.s = e, nil
	return e, nil
}

// Fully hands the session to the full editor now, where that goes without the rows of the
// workbook: what it does in the end alone is best begun with it, as it has no rows to be
// told of then. With them it costs more than streaming, which goes on.
func (a *Auto) Fully() error {
	if a.e != nil {
		return nil
	}
	_, err := a.thin()
	return err
}

// try runs fn on the streaming editor, and on the full editor when it
// cannot.
func (a *Auto) try(stream func(*StreamEditor) error, full func(*Editor) error) error {
	if a.e == nil && len(a.typed) == 0 {
		if err := stream(a.s); !errors.Is(err, errUpgrade) {
			return err
		}
	}
	e, err := a.full()
	if err != nil {
		return err
	}
	return full(e)
}

// on runs fn on the full editor, which asks excelize about the cells of these
// sheets: only what does, as a sheet excelize has read it writes anew.
func (a *Auto) on(sheets []string, fn func(*Editor) error) error {
	e, err := a.full()
	if err != nil {
		return err
	}
	e.ready(sheets...)
	return fn(e)
}

func (a *Auto) Workbook() *grid.Workbook {
	if a.e != nil {
		return a.e.Workbook()
	}
	return a.s.Workbook()
}

func (a *Auto) Created() bool { return false }

func (a *Auto) EnsureSheet(name string) (sheet string, created bool, err error) {
	if a.e == nil && len(a.typed) > 0 { // a sheet there is changes nothing
		if sheet, created, err = a.s.EnsureSheet(name); !errors.Is(err, errUpgrade) {
			return
		}
	}
	err = a.try(func(s *StreamEditor) error {
		sheet, created, err = s.EnsureSheet(name)
		return err
	}, func(e *Editor) error {
		sheet, created, err = e.EnsureSheet(name)
		return err
	})
	return
}

func (a *Auto) Set(sheet string, row, col int, v input.Value) error {
	return a.typing(func(s *StreamEditor) error { return s.Set(sheet, row, col, v) },
		func(e *Editor) error { return e.Set(sheet, row, col, v) })
}

// typing is try for a cell typed (see Auto.typed).
func (a *Auto) typing(stream func(*StreamEditor) error, full func(*Editor) error) error {
	if a.e == nil {
		err := stream(a.s)
		if err == nil && a.s.anySpills() {
			a.typed = append(a.typed, full)
		}
		if !errors.Is(err, errUpgrade) {
			return err
		}
	}
	e, err := a.full()
	if err != nil {
		return err
	}
	return full(e)
}

func (a *Auto) SetLike(sheet string, row, col, from int, v input.Value) error {
	return a.typing(func(s *StreamEditor) error { return s.SetLike(sheet, row, col, from, v) },
		func(e *Editor) error { return e.SetLike(sheet, row, col, from, v) })
}

func (a *Auto) Evaluate(sheet string, row, col int) (grid.Cell, string, bool) {
	if a.e != nil {
		return a.e.Evaluate(sheet, row, col)
	}
	return a.s.Evaluate(sheet, row, col)
}

func (a *Auto) InsertRows(sheet string, at, n int) error {
	return a.try(func(s *StreamEditor) error { return s.InsertRows(sheet, at, n) },
		func(e *Editor) error { return e.InsertRows(sheet, at, n) })
}

func (a *Auto) DeleteRows(sheet string, from, to int) error {
	return a.try(func(s *StreamEditor) error { return s.DeleteRows(sheet, from, to) },
		func(e *Editor) error { return e.DeleteRows(sheet, from, to) })
}

func (a *Auto) ExtendTable(sheet string, body grid.Range, n int) {
	if a.e == nil && (a.s.wroteBelow(sheet, body, n) || a.s.anySpills() || a.s.sorted != nil || a.s.filtered != nil) {
		// Rows written before the table took them in, rows sorted or filtered, or
		// dynamic arrays, whose results the full editor lays out.
		if _, err := a.full(); err != nil {
			a.warnings = append(a.warnings, "could not extend the table: "+err.Error())
			return
		}
	}
	if a.e != nil {
		a.e.ExtendTable(sheet, body, n)
		return
	}
	a.s.ExtendTable(sheet, body, n)
}

func (a *Auto) References(sheet string) []string {
	if a.e != nil {
		return a.e.References(sheet)
	}
	return a.s.References(sheet)
}

func (a *Auto) SheetList() []string {
	if a.e != nil {
		return a.e.SheetList()
	}
	return a.s.SheetList()
}

// Records lists the recorded styling; before any edit, straight from the
// package.
func (a *Auto) Records() []Record {
	if a.e == nil && len(a.s.ops) == 0 && a.s.filtered == nil {
		if recs, _, err := rawRecords(a.s.data); err == nil {
			return recs
		}
	}
	e, err := a.full()
	if err != nil {
		return nil
	}
	return e.Records()
}

func (a *Auto) Save(dryRun bool) error {
	if a.e == nil {
		err := a.s.Save(dryRun)
		if !errors.Is(err, errUpgrade) {
			return err
		}
		if _, err := a.full(); err != nil {
			return err
		}
	}
	return a.e.Save(dryRun)
}

func (a *Auto) Render() ([]byte, error) {
	if a.e == nil {
		b, err := a.s.Render()
		if !errors.Is(err, errUpgrade) {
			return b, err
		}
		if _, err := a.full(); err != nil {
			return nil, err
		}
	}
	return a.e.Render()
}

func (a *Auto) Close() error {
	if a.e != nil {
		return a.e.Close()
	}
	return nil
}

func (a *Auto) Warnings() []string {
	if a.e != nil {
		return append(append([]string{}, a.warnings...), a.e.Warnings()...)
	}
	return append(append([]string{}, a.warnings...), a.s.Warnings()...)
}

// What only the full editor does.

func (a *Auto) Clear(sheet string) error {
	return a.on([]string{sheet}, func(e *Editor) error { return e.Clear(sheet) })
}
func (a *Auto) InsertCols(sheet string, at, n int) error {
	return a.on([]string{sheet}, func(e *Editor) error { return e.InsertCols(sheet, at, n) })
}
func (a *Auto) DeleteCols(sheet string, from, to int) error {
	return a.on([]string{sheet}, func(e *Editor) error { return e.DeleteCols(sheet, from, to) })
}
func (a *Auto) InsertTableRows(sheet string, all grid.Range, at, n int) error {
	return a.on([]string{sheet}, func(e *Editor) error { return e.InsertTableRows(sheet, all, at, n) })
}
func (a *Auto) DeleteTableRows(sheet string, all grid.Range, from, to int) error {
	if a.e == nil && a.s.nothingBeside(sheet, all) && a.s.sameDeleted(sheet, all, from, to) {
		return a.DeleteRows(sheet, from, to) // the same, and streaming
	}
	return a.on([]string{sheet}, func(e *Editor) error { return e.DeleteTableRows(sheet, all, from, to) })
}
func (a *Auto) AddSheet(name, before, after string) error {
	return a.on(nil, func(e *Editor) error { return e.AddSheet(name, before, after) })
}
func (a *Auto) RenameSheet(from, to string) error {
	return a.on(nil, func(e *Editor) error { return e.RenameSheet(from, to) })
}
func (a *Auto) DeleteSheet(name string) error {
	return a.on(nil, func(e *Editor) error { return e.DeleteSheet(name) })
}
func (a *Auto) CopySheet(from, to string) (notes []string, err error) {
	err = a.on([]string{from}, func(e *Editor) error { notes, err = e.CopySheet(from, to); return err })
	return
}
func (a *Auto) BringSheet(other Other, sheet, to string) (notes []string, err error) {
	err = a.on(nil, func(e *Editor) error { notes, err = e.BringSheet(other, sheet, to); return err })
	return
}
func (a *Auto) MoveSheet(name, before, after string, first, last bool) error {
	return a.on(nil, func(e *Editor) error { return e.MoveSheet(name, before, after, first, last) })
}
func (a *Auto) SetVisible(name string, visible bool) error {
	return a.on(nil, func(e *Editor) error { return e.SetVisible(name, visible) })
}
func (a *Auto) AddChart(spec ChartSpec) error {
	return a.on(nil, func(e *Editor) error { return e.AddChart(spec) })
}
func (a *Auto) Spans(sheet string, row, col, width, height int) (r grid.Range) {
	if err := a.on(nil, func(e *Editor) error { r = e.Spans(sheet, row, col, width, height); return nil }); err != nil {
		return grid.Range{R1: row, C1: col, R2: row, C2: col}
	}
	return r
}
func (a *Auto) Style(sheet string, r grid.Range, l *Look) (res StyleResult, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { res, err = e.Style(sheet, r, l); return err })
	return
}
func (a *Auto) Unrecord(seqs []int) error {
	return a.on(nil, func(e *Editor) error { return e.Unrecord(seqs) })
}
func (a *Auto) Cond(sheet string, r grid.Range, ws []string) (ref string, err error) {
	err = a.on(nil, func(e *Editor) error { ref, err = e.Cond(sheet, r, ws); return err })
	return
}
func (a *Auto) CondFormats(sheet string) (cfs []CondFormat, err error) {
	err = a.on(nil, func(e *Editor) error { cfs, err = e.CondFormats(sheet); return err })
	return
}
func (a *Auto) ClearCond(sheet string, r *grid.Range) (res CondCleared, err error) {
	err = a.on(nil, func(e *Editor) error { res, err = e.ClearCond(sheet, r); return err })
	return
}
func (a *Auto) Validate(sheet string, r grid.Range, rule ValidationRule) (ref string, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { ref, err = e.Validate(sheet, r, rule); return err })
	return
}
func (a *Auto) Validations(sheet string) (vs []Validation, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { vs, err = e.Validations(sheet); return err })
	return
}
func (a *Auto) ClearValidation(sheet string, r *grid.Range) (n int, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { n, err = e.ClearValidation(sheet, r); return err })
	return
}
func (a *Auto) View(sheet string, o ViewOptions) error {
	return a.on([]string{sheet}, func(e *Editor) error { return e.View(sheet, o) })
}
func (a *Auto) ViewOf(sheet string) (v ViewState, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { v, err = e.ViewOf(sheet); return err })
	return
}
func (a *Auto) Looks(sheet string, r grid.Range) (runs []LookRun, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { runs, err = e.Looks(sheet, r); return err })
	return
}
func (a *Auto) ClearRange(sheet string, r grid.Range, w ClearWhat) (res RangeResult, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { res, err = e.ClearRange(sheet, r, w); return err })
	return
}
func (a *Auto) CopyRange(from string, src grid.Range, to string, at grid.Range, o CopyOptions) (res RangeResult, err error) {
	err = a.on([]string{from, to}, func(e *Editor) error { res, err = e.CopyRange(from, src, to, at, o); return err })
	return
}
func (a *Auto) Fill(sheet string, start grid.Range, o FillOptions) (res FillResult, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { res, err = e.Fill(sheet, start, o); return err })
	return
}
func (a *Auto) Filter(sheet string, o FilterOptions) (res FilterResult, err error) {
	err = a.try(func(s *StreamEditor) error { res, err = s.Filter(sheet, o); return err },
		func(e *Editor) error { e.ready(sheet); res, err = e.Filter(sheet, o); return err })
	return
}
func (a *Auto) MoveRange(from string, src grid.Range, to string, at grid.Range) (res RangeResult, err error) {
	err = a.on([]string{from, to}, func(e *Editor) error { res, err = e.MoveRange(from, src, to, at); return err })
	return
}
func (a *Auto) SortRange(sheet string, r grid.Range, keys []SortKey) (res SortResult, err error) {
	err = a.try(func(s *StreamEditor) error { res, err = s.SortRange(sheet, r, keys); return err },
		func(e *Editor) error { res, err = e.SortRange(sheet, r, keys); return err })
	return
}
func (a *Auto) Replace(sheet string, r *grid.Range, fn func(string) (string, bool), formulas bool) (out []Replacement, unknown []string, err error) {
	err = a.on(nil, func(e *Editor) error { out, unknown, err = e.Replace(sheet, r, fn, formulas); return err })
	return
}
func (a *Auto) SetNote(sheet string, row, col int, text, author string) error {
	return a.on([]string{sheet}, func(e *Editor) error { return e.SetNote(sheet, row, col, text, author) })
}
func (a *Auto) SetLink(sheet string, row, col int, l *grid.Link, text string) error {
	return a.on([]string{sheet}, func(e *Editor) error { return e.SetLink(sheet, row, col, l, text) })
}

func (a *Auto) SetArray(sheet string, rg grid.Range, text string) error {
	if err := formula.Enterable(text); err != nil {
		return fmt.Errorf("%s: %w", grid.FormatRef(sheet, rg), formula.Explain(text, err))
	}
	return a.on([]string{sheet}, func(e *Editor) error { return e.SetArray(sheet, rg, text) })
}

func (a *Auto) AddTableColumn(table, name, before, text string) (res TableColumn, err error) {
	err = a.on(nil, func(e *Editor) error { res, err = e.AddTableColumn(table, name, before, text); return err })
	return
}
func (a *Auto) DeleteTableColumn(table, name string) (res TableColumn, err error) {
	err = a.on(nil, func(e *Editor) error { res, err = e.DeleteTableColumn(table, name); return err })
	return
}
func (a *Auto) SetName(name, sheet, ref, comment string) (ch NameChange, err error) {
	err = a.on(nil, func(e *Editor) error { ch, err = e.SetName(name, sheet, ref, comment); return err })
	return
}
func (a *Auto) RenameName(name, sheet, to string) (ch NameChange, err error) {
	err = a.on(nil, func(e *Editor) error { ch, err = e.RenameName(name, sheet, to); return err })
	return
}
func (a *Auto) DeleteName(name, sheet string) (ch NameChange, err error) {
	err = a.on(nil, func(e *Editor) error { ch, err = e.DeleteName(name, sheet); return err })
	return
}
func (a *Auto) NameUses(name, sheet string) (uses []NameUse, err error) {
	err = a.on(nil, func(e *Editor) error { uses, err = e.NameUses(name, sheet); return err })
	return
}
func (a *Auto) AddTable(sheet string, r grid.Range, o TableOptions) (res TableChange, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { res, err = e.AddTable(sheet, r, o); return err })
	return
}
func (a *Auto) ResizeTable(table string, r grid.Range) (res TableChange, err error) {
	err = a.on(nil, func(e *Editor) error { res, err = e.ResizeTable(table, r); return err })
	return
}
func (a *Auto) RenameTable(table, to string) (res TableChange, err error) {
	err = a.on(nil, func(e *Editor) error { res, err = e.RenameTable(table, to); return err })
	return
}
func (a *Auto) SetTotals(table string, on bool, fns []ColumnTotal) (res TableChange, err error) {
	err = a.on(nil, func(e *Editor) error { res, err = e.SetTotals(table, on, fns); return err })
	return
}
func (a *Auto) SetTableStyle(table, style string) (res TableChange, err error) {
	err = a.on(nil, func(e *Editor) error { res, err = e.SetTableStyle(table, style); return err })
	return
}
func (a *Auto) RemoveTable(table string) (res TableChange, err error) {
	err = a.on(nil, func(e *Editor) error { res, err = e.RemoveTable(table); return err })
	return
}
func (a *Auto) Group(sheet string, cols bool, from, to int, before *bool) (res GroupResult, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { res, err = e.Group(sheet, cols, from, to, before); return err })
	return
}
func (a *Auto) Ungroup(sheet string, cols bool, from, to int) (res GroupResult, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { res, err = e.Ungroup(sheet, cols, from, to); return err })
	return
}
func (a *Auto) Fold(sheet string, cols bool, from, to int, fold bool) (res GroupResult, err error) {
	err = a.on([]string{sheet}, func(e *Editor) error { res, err = e.Fold(sheet, cols, from, to, fold); return err })
	return
}
