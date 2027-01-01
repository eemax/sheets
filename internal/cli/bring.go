package cli

import (
	"errors"
	"fmt"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/delim"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// bringSheet is sheet copy --from: args are the file, the sheet of the other
// workbook, and maybe a name for it here.
func (a *app) bringSheet(from string, args []string) error {
	file, to := args[0], ""
	if from == "" {
		return errors.New("--from takes the workbook the sheet is in")
	}
	if len(args) == 3 {
		if to = args[2]; to == "" {
			return errors.New("the new sheet needs a name")
		}
	}
	if a.files == nil && sameFile(from, file) || a.files != nil && from == a.files.name {
		return fmt.Errorf("%s is the workbook itself: leave --from out to copy a sheet within it", from)
	}
	other, err := a.otherBook(from)
	if err != nil {
		return err
	}
	return a.edit(file, false, func(ed book.Editor, res *structResult) error {
		was := len(ed.Workbook().Sheets)
		notes, err := ed.BringSheet(other, args[1], to)
		if err != nil {
			return err
		}
		sheets := ed.Workbook().Sheets
		if len(sheets) != was+1 {
			return errors.New("internal error: the sheet brought is not there")
		}
		name := sheets[was].Name
		res.Done = fmt.Sprintf("copied %s from %s", grid.QuoteSheet(args[1]), from)
		if to == "" {
			res.Done = fmt.Sprintf("copied %s from %s", grid.QuoteSheet(name), from)
		} else if !strings.EqualFold(name, args[1]) {
			res.Done += " to " + grid.QuoteSheet(name)
		}
		res.Warnings = append(res.Warnings, notes...)
		res.Sheets = a.sheetList(ed)
		return nil
	})
}

// otherBook reads a workbook or CSV file a command takes a sheet from.
func (a *app) otherBook(from string) (o xlsx.Other, err error) {
	kind, err := book.FormatOf(from)
	if err != nil {
		return o, err
	}
	data, err := a.readFile(from)
	if err != nil {
		return o, err
	}
	o = xlsx.Other{Name: from, Data: data}
	if kind == "csv" {
		wb, err := book.OpenBytes(from, data)
		if err != nil {
			return o, err
		}
		if err := closed(from, wb); err != nil {
			return o, err
		}
		a.wrong(from, wb)
		if notice := delim.NameNotice(from); notice != "" {
			a.fileNotes(from, []string{notice})
		}
		for _, s := range wb.Sheets {
			if warning := enterNumbers(s, s.Used()); warning != "" {
				a.fileNotes(from, []string{warning})
			}
		}
		if o.Data, err = xlsx.ValuePackage(wb); err != nil {
			return o, fmt.Errorf("%s: %w", from, err)
		}
		o.Values = true
	}
	return o, nil
}
