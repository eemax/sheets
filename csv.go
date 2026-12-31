package sheets

import (
	"github.com/eemax/sheets/internal/delim"
	"github.com/eemax/sheets/internal/work"
)

// CSV is how a delimited file is written, before its fields are taken for
// dates, numbers and the like. It belongs to one version of the workbook.
type CSV struct {
	DecimalComma bool // 1,25 rather than 1.25, as read and written by this version
	file         *delim.File
	w            *Workbook
}

// CSVField is one field as written, in the file's decoded text.
type CSVField struct {
	Raw  string // including quotes, doubled quotes and line breaks as written
	Text string // unquoted, with CRLF read as LF, before any conversion to a value
}

// CSV gives the spellings the workbook was read from, without reading the
// file again. It is nil for an Excel workbook or a file not yet made.
// A CSV converted to Excel has no spellings of its own.
func (w *Workbook) CSV() (csv *CSV, err error) {
	defer w.caught(&err)
	if w.kind != "csv" || w.state == nil {
		return nil, nil
	}
	wb, err := w.grid()
	if err != nil {
		return nil, err
	}
	f := wb.CSV.(*delim.File)
	return &CSV{DecimalComma: f.DecimalComma(), file: f, w: w}, nil
}

// Field gives one field, counting rows and columns from 1. A present but
// empty field has ok true; a short row has no field beyond its last.
func (c *CSV) Field(row, col int) (field CSVField, ok bool) {
	if c == nil || c.file == nil {
		return CSVField{}, false
	}
	defer c.w.met(func() { field, ok = CSVField{}, false })
	field.Raw, field.Text, ok = c.file.Spelling(row, col)
	return field, ok
}

// Row gives the fields in one row, counting rows from 1 as in Place. A
// blank or missing row gives no fields; a trailing separator gives one more
// empty field. A quoted field may itself take several lines of the file.
func (c *CSV) Row(row int) (fields []CSVField) {
	if c == nil || c.file == nil || row < 1 {
		return nil
	}
	defer c.w.met(func() { fields = nil })
	c.file.Spellings(row-1, func(raw, text string) {
		if len(fields)%1024 == 0 {
			work.Poll()
		}
		fields = append(fields, CSVField{raw, text})
	})
	return fields
}
