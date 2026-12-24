package sheets

import (
	"fmt"
	"slices"
	"strings"
	"sync/atomic"

	"github.com/eemax/sheets/internal/delim"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// Begin opens a workbook without waiting for all of it: it returns once the sheets
// are known, some milliseconds, and the rest is read behind it.
//
// The Workbook is the one Open gives, and every method answers as it does there.
// One that is asked for what is not read yet waits for that, and for no more:
// Cells for the rows asked about, View for its sheet, and whatever else looks at the
// workbook as a whole (Run, Used, Bytes of a change) for all of it. A program that
// must not wait asks Has first. First gives what is known of a sheet's look at once.
// So a program draws its first screen with First and Cells, and once more with View.
//
// A .csv file tells its sheet at once and its cells together: only the last row
// says whether 1,5 is a number in it.
//
// What is wrong with a file is told by Begin where it shows at once (no workbook at
// all, a password). A fault further on (a part broken off, a cell past a sheet's
// end) is told by Wait, and by whatever returns an error; Cells and the like give
// nothing from then on, and Has is false. What they gave before was in the file.
// Two kinds of file Open takes are refused by Wait, since rows were given already: a
// sheet that comes back to rows it had before, as no program should write it, and one
// whose part ends after a row, where more may have followed.
func Begin(name string, data []byte) (*Workbook, error) {
	w, err := New(name)
	if err != nil {
		return nil, err
	}
	w.state = xlsx.NewState(data)
	w.state.Follow(nil)
	if w.kind != "xlsx" {
		w.values.reading = &atomic.Bool{}
		w.values.reading.Store(true)
		fault.Go("reading a .csv file", func() { _, _ = w.grid() }, func(f *fault.Fault) {
			w.values.Lock()
			defer w.values.Unlock()
			if w.values.csv == nil && w.values.err == nil {
				w.values.err = f
			}
			w.values.reading.Store(false)
		})
		return w, nil
	}
	w.state.BeginReading()
	if _, err := w.state.Names(); err != nil {
		return nil, fmt.Errorf("%s: %w", w.name, err)
	}
	return w, nil
}

// Wait waits until all of a workbook that Begin gave is read, and tells what is wrong
// with its file, if anything. Of any other Workbook it is nil at once.
func (w *Workbook) Wait() error {
	if _, err := w.grid(); err != nil {
		return fmt.Errorf("%s: %w", w.name, err)
	}
	return nil
}

// Has tells whether what the cells of an area hold is known by now, so that asking
// for them waits for nothing. It is always so but while a workbook is read that
// Begin gave, and after that failed.
func (w *Workbook) Has(a Area) (has bool) {
	defer w.met(func() { has = false })
	if w.state == nil {
		return true
	}
	if w.kind != "xlsx" {
		if r := w.values.reading; r != nil && r.Load() {
			return false
		}
		_, err := w.grid()
		return err == nil
	}
	for row := max(min(a.Row2, w.state.EarlyEnd(a.Sheet)), 1); row >= max(a.Row1, 1); row-- {
		_, _, cells, known, early := w.state.EarlyRow(a.Sheet, row, false)
		if !early {
			return known && !w.state.Broken()
		}
		for col := max(a.Col1, 1); col <= min(a.Col2, len(cells)); col++ {
			if !w.state.EarlyValue(a.Sheet, row, col, &cells[col-1]) {
				_, _, _, known, early := w.state.EarlyRow(a.Sheet, row, false)
				return !early && known && !w.state.Broken() // it was read meanwhile
			}
		}
	}
	return true
}

// First is View without the wait for the end of a sheet that is being read (see
// Begin): what is known of its look as soon as its first rows are there. It is the
// View itself, Read being 0, once that can be had.
//
// Else Read says how far the sheet is read, and Rows lists no row after it. A sheet's file has its
// merged cells, filter, links, validations, sparklines and conditional formats after
// the cells: Merged, Filter, Links, Validations, Sparklines and Rules are then empty because they
// are not known yet, as are Charts, Drawings and Notes. Whether the sheet is protected
// stands there too: Protected is false, and ProtectedUnread true. The rest holds. Look answers as
// ever, and waits for a row that is not read; Seen gives the look without what
// conditional formats may paint over it, and says so in Why.
func (w *Workbook) First(sheet string) (v *View, err error) {
	defer w.caught(&err)
	if w.state != nil && w.kind == "xlsx" {
		if v, ok, err := w.early(sheet, false); ok {
			return v, err
		}
	}
	return w.View(sheet)
}

// early is the View of a sheet while the workbook is read; ok is false when it is
// read by now, or has no such sheet.
func (w *Workbook) early(sheet string, whole bool) (v *View, ok bool, err error) {
	names, err := w.state.Names()
	if err != nil {
		return nil, true, err
	}
	if !slices.ContainsFunc(names, func(n string) bool { return strings.EqualFold(n, sheet) }) {
		return nil, true, w.noSheet(sheet, names) // which is known before any is read
	}
	s, rules, read, ended, ok, err := w.state.EarlySight(sheet, whole)
	if !ok || err != nil {
		return nil, ok, err
	}
	if v, err = w.viewOf(s, s.Sheets[0].Name, rules); err == nil && !ended {
		v.Read = read - 1 // what a table draws under a row depends on the next
		v.ProtectedUnread = true
		for n := len(v.Rows); n > 0 && v.Rows[n-1].To > v.Read; n-- {
			if v.Rows[n-1].From <= v.Read {
				v.Rows[n-1].To = v.Read
				break
			}
			v.Rows = v.Rows[:n-1]
		}
	}
	return v, true, err
}

// whole is the View a first one becomes.
func (v *View) whole() *View {
	v.rest.once.Do(func() {
		var err error
		v.rest.view, err = v.w.View(v.Sheet)
		must(err)
	})
	return v.rest.view
}

const notReadYet = "the sheet's conditional formats are not read yet"

// row gives the cells of a row while the workbook is read, where they are all that
// is needed. Else, and always once it is read, grid has them.
func (w *Workbook) row(sheet string, row int) (wb *grid.Workbook, name string, cells []grid.Cell, ok bool) {
	if w.state == nil || w.kind != "xlsx" {
		return nil, "", nil, false
	}
	wb, name, cells, _, ok = w.state.EarlyRow(sheet, row, true)
	return wb, name, cells, ok
}

// csvSheet is the name of a .csv file's sheet.
func (w *Workbook) csvSheet() string { return delim.SheetName(w.name) }
