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

// CSV reads the file's spellings once for a program that wants them. Keep
// the result to ask for several rows. It is nil for an Excel workbook or a
// file not yet made. A CSV converted to Excel has no spellings of its own.
func (w *Workbook) CSV() (csv *CSV, err error) {
	defer w.caught(&err)
	if w.kind != "csv" || w.state == nil {
		return nil, nil
	}
	data, err := w.state.Data()
	if err != nil {
		return nil, err
	}
	// Use the very dialect the grid uses. The last edit may have taken
	// away the only number that showed which decimal mark the file uses.
	known, _ := w.state.Manner().(*delim.Dialect)
	f, err := delim.ParseAs(data, w.name, known)
	if err != nil {
		return nil, err
	}
	return &CSV{DecimalComma: f.Dialect.DecimalComma, file: f, w: w}, nil
}

// Row gives the fields in one row, counting rows from 1 as in Place. A
// blank or missing row gives no fields; a trailing separator gives one more
// empty field. A quoted field may itself take several lines of the file.
func (c *CSV) Row(row int) (fields []CSVField) {
	defer c.w.met(func() { fields = nil })
	if row > 0 {
		c.file.Spellings(row-1, func(raw, text string) {
			if len(fields)%1024 == 0 {
				work.Poll()
			}
			fields = append(fields, CSVField{raw, text})
		})
	}
	return fields
}
