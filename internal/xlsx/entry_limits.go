package xlsx

import (
	"errors"
	"fmt"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// EntryError names the file whose limits the command has met. It may
// already have been named, for instance by a line in a batch.
func EntryError(file string, err error) error {
	if errors.Is(err, excelize.ErrTotalSheetHyperlinks) {
		err = grid.Limitf("this sheet already has at least %d hyperlinks; remove some in Excel or split the sheet", maxLinks)
	}
	if file != "" && errors.As(err, &grid.EntryLimit{}) && !strings.Contains(err.Error(), file) {
		return fmt.Errorf("%s: %w", file, err)
	}
	return err
}

// Excelize cuts both the author and the text without an error. It counts
// a rich note over its runs, not one run at a time.
func noteFits(sheet string, c excelize.Comment) error {
	if n := grid.Units(c.Author); n > excelize.MaxFieldLength {
		return grid.Limitf("%s!%s: the note's author has %d characters; shorten it to %d at most", grid.QuoteSheet(sheet), c.Cell, n, excelize.MaxFieldLength)
	}
	n := grid.Units(c.Text)
	for _, run := range c.Paragraph {
		n += grid.Units(run.Text)
	}
	if n > maxCellText {
		return grid.Limitf("%s!%s: the note has %d characters; shorten it to %d at most", grid.QuoteSheet(sheet), c.Cell, n, maxCellText)
	}
	return nil
}

// CheckLink checks a new hyperlink before its label is written. The
// label is checked as a cell, not as an address.
func CheckLink(sheet, cell string, l *grid.Link) error {
	const maxAddress, maxTip = 2079, 255
	if n := max(grid.Units(l.URL), grid.Units(l.Location)); n > maxAddress {
		return grid.Limitf("%s!%s: the link address has %d characters; shorten it to %d at most or enter it as plain text", grid.QuoteSheet(sheet), cell, n, maxAddress)
	}
	if n := grid.Units(l.Tooltip); n > maxTip {
		return grid.Limitf("%s!%s: the link tip has %d characters; shorten it to %d at most or use a note", grid.QuoteSheet(sheet), cell, n, maxTip)
	}
	return nil
}

// Excelize stops at a lower number of styles than Excel, but only on an
// exact match. Some producers have made more. A style already in the
// workbook may still be reused.
const maxCellStyles = 65490

func styleLimit(count, limit int) error {
	return grid.Limitf("this would take %d cell styles; the limit here is %d: reuse existing styles or remove unused ones in Excel", count, limit)
}

func newCellStyle(f *excelize.File, style *excelize.Style) (int, error) {
	id, err := f.NewStyle(style)
	if errors.Is(err, excelize.ErrCellStyles) {
		return 0, styleLimit(excelize.MaxCellStyles+1, excelize.MaxCellStyles)
	}
	if err == nil && id >= maxCellStyles {
		return 0, styleLimit(id+1, maxCellStyles)
	}
	return id, err
}

const maxLinks = excelize.TotalSheetHyperlinks + 1 // excelize checks before appending

// CheckLinkCount refuses more links than fit on one sheet.
func CheckLinkCount(sheet string, n int) error {
	if n > maxLinks {
		return grid.Limitf("sheet %s would have %d hyperlinks, above %d: remove some links or split the sheet", grid.QuoteSheet(sheet), n, maxLinks)
	}
	return nil
}

func (b *bringing) checkNotesAndLinks() error {
	if err := CheckLinkCount(b.own, len(b.sheet.Links)); err != nil {
		return err
	}
	for i := range b.sheet.Links {
		l := &b.sheet.Links[i]
		if err := CheckLink(b.own, grid.CellName(l.Row, l.Col), l); err != nil {
			return err
		}
	}
	for _, n := range b.sheet.Notes {
		if !n.Thread {
			if err := noteFits(b.own, excelize.Comment{Cell: grid.CellName(n.Row, n.Col), Author: n.Author, Text: n.Text}); err != nil {
				return err
			}
		}
	}
	return nil
}

func entryText(s string) error {
	if err := checkText(s); err != nil {
		return grid.Limitf("%w", err)
	}
	return nil
}
