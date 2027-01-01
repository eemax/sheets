package grid

import (
	"bufio"
	"bytes"
	"encoding/binary"
	"encoding/gob"
	"errors"
	"fmt"
	"io"
	"math"
)

// The binary form of a workbook, for caching parsed files: a gob header
// with everything but the cells, a table of the distinct strings, then the
// cells row by row, each a varint of flags followed by the fields it has.
// Large sheets decode from it many times faster than from their xlsx.

type header struct {
	ChartSheets                   []string
	Format                        string
	Names                         []DefinedName
	Formats                       []Format
	Date1904                      bool
	PrecisionAsDisplayed, Iterate bool
	Late                          bool
	Styled                        int
	Told                          []string
	OpenQuote                     int
	Sheets                        []sheetHeader
}

type sheetHeader struct {
	Name                   string
	Hidden                 bool
	Merges                 []Range
	Tables                 []NamedTable
	Charts                 []Chart
	HiddenRows, HiddenCols []Run
	FlatRows               []Run
	Outline                Outline
	Filter                 Range
	FilterMode             bool
	FilterChoice           bool
	FilterXML              string
	Notes                  []Note
	Links                  []Link
	Spills                 []Range
	Arrays                 []Range
	WhatIf                 []Range
	Pivots                 []Pivot
	Rows, Cells            int // stored rows, and cells in them
	MaxCol                 int
}

// Cell flags; the low three bits are the Kind.
const (
	flagBool = 1 << (3 + iota)
	flagPending
	flagComputed
	flagShared
	flagFmt
	flagNum
	flagText
	flagFormula
	flagUnprefixed
)

// MarshalBinary encodes the sheets, names and formats. Path, Size and
// Resolver are not kept.
func (w *Workbook) MarshalBinary() ([]byte, error) {
	var out bytes.Buffer
	err := w.WriteBinary(&out)
	return out.Bytes(), err
}

// WriteBinary writes what MarshalBinary gives, a piece at a time: a large
// workbook is not held once more to be written.
func (w *Workbook) WriteBinary(to io.Writer) error {
	h := header{ChartSheets: w.ChartSheets, PrecisionAsDisplayed: w.PrecisionAsDisplayed, Iterate: w.Iterate, Late: w.Late,
		Format: w.Format, Names: w.Names, Formats: w.Formats, Date1904: w.Date1904, Styled: w.Styled, Told: w.Told, OpenQuote: w.OpenQuote}
	strs := map[string]uint64{}
	var table []string
	index := func(s string) {
		if _, ok := strs[s]; !ok && s != "" {
			strs[s] = uint64(len(table))
			table = append(table, s)
		}
	}
	for _, s := range w.Sheets {
		sh := sheetHeader{Name: s.Name, Hidden: s.Hidden, Merges: s.Merges, Tables: s.Tables, Charts: s.Charts,
			HiddenRows: s.HiddenRows, FlatRows: s.FlatRows, HiddenCols: s.HiddenCols, Outline: s.Outline, Filter: s.Filter, FilterMode: s.FilterMode, FilterChoice: s.FilterChoice, FilterXML: s.FilterXML, Notes: s.Notes, Links: s.Links, Spills: s.Spills, Arrays: s.Arrays, WhatIf: s.WhatIf, Pivots: s.Pivots, Rows: len(s.rows), MaxCol: s.maxCol}
		for _, row := range s.rows {
			sh.Cells += len(row)
			for i := range row {
				index(row[i].Text)
				index(row[i].Formula)
			}
		}
		h.Sheets = append(h.Sheets, sh)
	}

	var head bytes.Buffer
	if err := gob.NewEncoder(&head).Encode(h); err != nil {
		return err
	}
	out := bufio.NewWriterSize(to, 64<<10) // it keeps the first error for Flush
	var tmp [binary.MaxVarintLen64]byte
	put := func(v uint64) { out.Write(tmp[:binary.PutUvarint(tmp[:], v)]) }
	put(uint64(head.Len()))
	out.Write(head.Bytes())
	put(uint64(len(table)))
	for _, s := range table {
		put(uint64(len(s)))
	}
	for _, s := range table {
		out.WriteString(s)
	}
	for _, s := range w.Sheets {
		for _, row := range s.rows {
			put(uint64(len(row)))
			for i := range row {
				c := &row[i]
				f := uint64(c.Kind)
				if c.Bool {
					f |= flagBool
				}
				if c.Pending {
					f |= flagPending
				}
				if c.Computed {
					f |= flagComputed
				}
				if c.Shared {
					f |= flagShared
				}
				if c.Unprefixed {
					f |= flagUnprefixed
				}
				if c.Fmt != 0 {
					f |= flagFmt
				}
				if c.Num != 0 || math.Signbit(c.Num) {
					f |= flagNum
				}
				if c.Text != "" {
					f |= flagText
				}
				if c.Formula != "" {
					f |= flagFormula
				}
				put(f)
				if c.Fmt != 0 {
					put(uint64(c.Fmt))
				}
				if f&flagNum != 0 {
					binary.LittleEndian.PutUint64(tmp[:], math.Float64bits(c.Num))
					out.Write(tmp[:8])
				}
				if c.Text != "" {
					put(strs[c.Text])
				}
				if c.Formula != "" {
					put(strs[c.Formula])
				}
			}
		}
	}
	return out.Flush()
}

var errCorrupt = errors.New("corrupt workbook encoding")

// decoder reads varints, remembering the first error.
type decoder struct {
	b   []byte
	err error
}

func (d *decoder) uvarint() uint64 {
	if d.err != nil {
		return 0
	}
	v, n := binary.Uvarint(d.b)
	if n <= 0 {
		d.err = errCorrupt
		return 0
	}
	d.b = d.b[n:]
	return v
}

// count reads a length no larger than limit.
func (d *decoder) count(limit int) int {
	v := d.uvarint()
	if limit < 0 || v > uint64(limit) {
		d.err = errCorrupt
		return 0
	}
	return int(v)
}

func (d *decoder) bytes(n int) []byte {
	if d.err != nil || n > len(d.b) {
		d.err = errCorrupt
		return nil
	}
	b := d.b[:n]
	d.b = d.b[n:]
	return b
}

// UnmarshalBinary decodes what MarshalBinary wrote, checking it as it goes:
// damaged input gives an error, never a wrong workbook or a panic.
func (w *Workbook) UnmarshalBinary(data []byte) error {
	d := &decoder{b: data}
	head := d.bytes(d.count(len(data)))
	if d.err != nil {
		return d.err
	}
	var h header
	if err := gob.NewDecoder(bytes.NewReader(head)).Decode(&h); err != nil {
		return fmt.Errorf("%w: %v", errCorrupt, err)
	}

	// Strings are slices of one string holding them all.
	n := d.count(len(d.b))
	lens := make([]int, n)
	total := 0
	for i := range lens {
		lens[i] = d.count(len(d.b))
		total += lens[i]
	}
	all := string(d.bytes(total))
	if d.err != nil {
		return d.err
	}
	table := make([]string, n)
	for i, l := range lens {
		table[i], all = all[:l], all[l:]
	}
	str := func() string {
		i := d.uvarint()
		if i >= uint64(len(table)) {
			d.err = errCorrupt
			return ""
		}
		return table[i]
	}

	sheets := make([]*Sheet, 0, len(h.Sheets))
	for _, sh := range h.Sheets {
		// Every row and cell takes at least a byte, which bounds the
		// allocations a damaged header could ask for.
		if sh.Rows < 0 || sh.Cells < 0 || sh.Rows+sh.Cells > len(d.b) || sh.MaxCol < 0 || sh.MaxCol > MaxCols {
			return errCorrupt
		}
		s := &Sheet{Name: sh.Name, Hidden: sh.Hidden, Merges: sh.Merges, Tables: sh.Tables, Charts: sh.Charts,
			HiddenRows: sh.HiddenRows, FlatRows: sh.FlatRows, HiddenCols: sh.HiddenCols, Outline: sh.Outline, Filter: sh.Filter, FilterMode: sh.FilterMode, FilterChoice: sh.FilterChoice, FilterXML: sh.FilterXML, Notes: sh.Notes, Links: sh.Links, Spills: sh.Spills, Arrays: sh.Arrays, WhatIf: sh.WhatIf, Pivots: sh.Pivots, maxCol: sh.MaxCol, finds: &finds{}}
		s.rows = make([][]Cell, sh.Rows)
		cells := make([]Cell, sh.Cells)
		for r := range s.rows {
			k := d.count(len(cells))
			if k > 0 {
				// Capped, so growing a row copies it instead of
				// overwriting the next.
				s.rows[r] = cells[:k:k]
				cells = cells[k:]
			}
			for i := 0; i < k && d.err == nil; i++ {
				c := &s.rows[r][i]
				f := d.uvarint()
				if f >= flagUnprefixed<<1 || Kind(f&7) > Picture {
					return errCorrupt
				}
				c.Kind = Kind(f & 7)
				c.Bool = f&flagBool != 0
				c.Pending = f&flagPending != 0
				c.Computed = f&flagComputed != 0
				c.Shared = f&flagShared != 0
				c.Unprefixed = f&flagUnprefixed != 0
				if f&flagFmt != 0 {
					c.Fmt = uint16(d.count(len(h.Formats) - 1))
				}
				if f&flagNum != 0 {
					if b := d.bytes(8); b != nil {
						c.Num = math.Float64frombits(binary.LittleEndian.Uint64(b))
					}
				}
				if f&flagText != 0 {
					c.Text = str()
				}
				if f&flagFormula != 0 {
					c.Formula = str()
				}
			}
			if d.err != nil {
				return d.err
			}
		}
		if len(cells) != 0 {
			return errCorrupt
		}
		sheets = append(sheets, s)
	}
	if len(d.b) != 0 {
		return errCorrupt
	}
	w.ChartSheets = h.ChartSheets
	w.PrecisionAsDisplayed, w.Iterate, w.Late = h.PrecisionAsDisplayed, h.Iterate, h.Late
	w.Format, w.Names, w.Formats, w.Date1904, w.Styled, w.Told, w.OpenQuote, w.Sheets = h.Format, h.Names, h.Formats, h.Date1904, h.Styled, h.Told, h.OpenQuote, sheets
	return nil
}
