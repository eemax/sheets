package xlsx

import (
	"bytes"
	"fmt"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// sheetScanner reads the cells of a sheet.
type sheetScanner struct {
	*scanner
	sst    *sharedTexts
	held   []string // of sst, as many as were read when last asked
	shared map[string]sharedFormula
	sheet  *grid.Sheet
	base   int // the row before the sheet's first: it may be a piece of one
	// reading leaves out what only editing needs (see parseFor).
	reading  bool
	date1904 bool
	torn     bool // see grid.Workbook.Torn
	tags     []string
	depth    int

	// The row being read, stored in the sheet once it is whole, and room
	// for the rows to come.
	row   int
	cells []grid.Cell
	room  []grid.Cell

	texts                  map[string]string
	value, formula, inline []byte // the texts of a cell, as they are read
}

// Neither the plain scanner nor RawToken pairs tags. Do that as we read,
// without giving up the cells of a broken sheet. Keep the names at each
// depth: a million rows of c, v, /v, /c need only the first two strings.
func (x *sheetScanner) match() {
	switch x.kind {
	case startToken:
		if x.depth == len(x.tags) {
			x.tags = append(x.tags, string(x.qualified))
		} else if x.tags[x.depth] != string(x.qualified) {
			x.tags[x.depth] = string(x.qualified)
		}
		x.depth++
	case endToken:
		if x.depth == 0 {
			x.torn = true
			return
		}
		x.depth--
		x.torn = x.torn || x.tags[x.depth] != string(x.qualified)
	}
}

// set stores a cell of the sheet.
func (x *sheetScanner) set(row, col int, c grid.Cell) error {
	if row < 1 || row > grid.MaxRows || col > grid.MaxCols {
		return fmt.Errorf("the file is damaged: it has a cell at row %d, column %d, and a sheet ends at row %d, column %d", row, col, grid.MaxRows, grid.MaxCols)
	}
	if row != x.row {
		x.endRow()
		// A row stored before, in a file that comes back to it.
		x.row, x.cells = row, append(x.cells[:0], x.sheet.Row(row-x.base)...)
	}
	for len(x.cells) < col {
		x.cells = append(x.cells, grid.Cell{})
	}
	x.cells[col-1] = c
	return nil
}

func (x *sheetScanner) endRow() {
	n := len(x.cells)
	if n == 0 {
		return
	}
	if len(x.room) < n {
		x.room = make([]grid.Cell, max(n, min(grid.Room, 2*x.sheet.Rows()*n)))
	}
	copy(x.room, x.cells)
	// Capped, so growing a row copies it instead of overwriting the next.
	x.sheet.SetRow(x.row-x.base, x.room[:n:n])
	x.room, x.cells, x.row = x.room[n:], x.cells[:0], 0
}

// keep is b as a string, one for all cells that hold the same short text.
func (x *sheetScanner) keep(b []byte) string {
	if len(b) > 64 {
		return string(b)
	}
	if s, ok := x.texts[string(b)]; ok {
		return s
	}
	s := string(b)
	if x.texts == nil {
		x.texts = map[string]string{}
	}
	if len(x.texts) < 1<<16 {
		x.texts[s] = s
	}
	return s
}

type cellType uint8

const (
	numberCell cellType = iota // and any type unknown
	sharedCell
	stringCell
	inlineCell
	boolCell
	errorCell
	dateCell
)

func cellTypeOf(t []byte) cellType {
	switch string(t) {
	case "s":
		return sharedCell
	case "str":
		return stringCell
	case "inlineStr":
		return inlineCell
	case "b":
		return boolCell
	case "e":
		return errorCell
	case "d":
		return dateCell
	}
	return numberCell
}

// styleIndex reads the style of a cell: 0 for none, less than 0 for one that
// is no number.
func styleIndex(v []byte) int {
	if len(v) == 0 {
		return 0
	}
	n, err := strconv.Atoi(string(v))
	if err != nil || n == 0 && len(v) > 1 {
		return -1
	}
	return n
}

// cell consumes the children of a <c> element.
// It also returns the ref of an array formula (the range a dynamic array
// spills into), and that of a what-if data table.
func (x *sheetScanner) cell(typ cellType, row, col int) (c grid.Cell, arrayRef, whatIf string, err error) {
	const (
		nowhere = iota
		inValue
		inFormula
		inText
	)
	var (
		where              = nowhere // element whose text we are collecting
		hasV, hasF         bool
		fType, fSI, fRef   string
		inRPh              int
		inInline           bool
		value, ftxt, plain = x.value[:0], x.formula[:0], x.inline[:0]
	)
loop:
	for {
		if err := x.next(); err != nil {
			return c, "", "", err
		}
		x.match()
		switch x.kind {
		case startToken:
			x.torn = x.torn || where != nowhere // within a value, a formula or a text
			switch string(x.name) {
			case "c", "row":
				x.torn = true
			case "v":
				x.torn = x.torn || hasV
				where, hasV = inValue, true
			case "f":
				x.torn = x.torn || hasF
				where, hasF = inFormula, true
				fType, fSI, fRef = "", "", ""
				if len(x.attrs) > 0 {
					fType, fSI, fRef = string(x.attr("t")), string(x.attr("si")), string(x.attr("ref"))
				}
			case "is":
				inInline = true
			case "t":
				if inInline && inRPh == 0 {
					where = inText
				}
			case "rPh":
				inRPh++
			}
		case endToken:
			switch string(x.name) {
			case "c":
				x.torn = x.torn || where != nowhere
				break loop
			case "row", "sheetData":
				x.torn = true
			case "v":
				x.torn = x.torn || where != inValue
			case "f":
				x.torn = x.torn || where != inFormula
			case "rPh":
				inRPh--
			case "is":
				inInline = false
			}
			where = nowhere
		case textToken:
			switch where {
			case inValue:
				value = append(value, x.text...)
			case inFormula:
				ftxt = append(ftxt, x.text...)
			case inText:
				plain = append(plain, x.text...)
			}
		}
	}
	x.value, x.formula, x.inline = value, ftxt, plain // their room, for the next cell
	if hasF {
		text := string(ftxt)
		switch fType {
		case "shared":
			if text != "" {
				x.shared[fSI] = sharedFormula{row, col, text}
			} else if m, ok := x.shared[fSI]; ok {
				text = formula.Shift(m.text, row-m.row, col-m.col)
			}
		case "dataTable":
			text = ""
		}
		// Stored formulas carry _xlfn./_xlpm. prefixes; show them as typed.
		c.Formula = formula.FromFile(text)
		c.Shared = fType == "shared" && text != ""
		c.Unprefixed = len(formula.Unprefixed(text)) > 0
	}
	switch typ {
	case sharedCell:
		v := bytes.TrimSpace(value)
		if i, err := strconv.Atoi(string(v)); err == nil && i >= 0 {
			if i >= len(x.held) {
				if x.held, err = x.sst.upTo(i); err != nil {
					return c, "", "", err
				}
			}
			if i < len(x.held) {
				c.Kind, c.Text = grid.Text, x.held[i]
				break
			}
		}
		c.Pending = x.sst != nil && len(v) > 0 // it names a text that is not there
	case stringCell:
		if hasV {
			c.Kind, c.Text = grid.Text, grid.UnescapedText(x.keep(value))
		}
	case inlineCell:
		c.Kind, c.Text = grid.Text, grid.UnescapedText(x.keep(plain))
	case boolCell:
		if hasV {
			c.Kind, c.Bool = grid.Bool, truthy(string(bytes.TrimSpace(value)))
		}
	case errorCell:
		c.Kind, c.Text = grid.Error, x.keep(value)
	case dateCell:
		if v := strings.TrimSpace(string(value)); v != "" {
			if n, ok := isoSerial(v, x.date1904); ok {
				c.Kind, c.Num = grid.Number, n
			} else {
				c.Pending = true // something is there, and what cannot be told
			}
		}
	default:
		if v := bytes.TrimSpace(value); len(v) > 0 {
			if n, err := strconv.ParseFloat(string(v), 64); err == nil {
				c.Kind, c.Num = grid.Number, n
			} else {
				c.Pending = true
			}
		}
	}
	if c.Formula != "" && !hasV || c.Unprefixed {
		c.Pending = true
	}
	switch fType {
	case "array":
		return c, fRef, "", nil
	case "dataTable":
		return c, "", fRef, nil
	}
	return c, "", "", nil
}

// isoSerial is the number of a day, a moment or a time of day as ISO 8601 writes it
// (openpyxl does where it is told to). A zone is passed over: Excel has none.
func isoSerial(v string, date1904 bool) (float64, bool) {
	for _, form := range []string{"15:04:05", "15:04"} { // a fraction of a second is taken unasked
		if t, err := time.Parse(form, strings.TrimSuffix(v, "Z")); err == nil {
			of := t.Sub(time.Date(0, 1, 1, 0, 0, 0, 0, time.UTC))
			return float64(of) / float64(24*time.Hour), true
		}
	}
	for _, form := range []string{time.RFC3339, "2006-01-02T15:04:05", "2006-01-02T15:04", "2006-01-02"} {
		t, err := time.Parse(form, v)
		if err != nil {
			continue
		}
		n := grid.TimeToSerial(t)
		if date1904 {
			n -= 1462
		}
		return n, n >= 0 && t.Year() <= 9999
	}
	return 0, false
}
