// Package delim reads and writes delimited text files (CSV, TSV) as
// workbooks of one sheet. It keeps what a file looks like: its delimiter,
// encoding, byte order mark, line endings and decimal comma, and rows an
// edit left alone stay exactly as they were.
package delim

import (
	"bytes"
	"fmt"
	"math"
	"path/filepath"
	"runtime"
	"strings"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"golang.org/x/text/encoding"
	"golang.org/x/text/encoding/charmap"
	"golang.org/x/text/encoding/unicode"
)

// Dialect is how a file writes its rows.
type Dialect struct {
	Comma        rune
	guess        string // how an uncertain separator was read
	Tabs         bool   // its name (.tsv) says that tabs stand between its fields
	CRLF         bool
	CR           bool // lines end with a carriage return alone, as on old Macs
	BOM          bool
	Encoding     string // utf-8, utf-16le, utf-16be or windows-1252
	DecimalComma bool   // numbers are written 1.234,56 (with ; between fields)
	FinalNewline bool   // the last row ends with a line break
	// Plain writes numbers without thousands separators or currency
	// symbols, as sheets shows them (ISO dates, 12%): for data to hand to
	// other programs. Otherwise they are written as typed (1,200, $5.50).
	Plain bool
}

// File is a delimited file as read. A blank line is an empty row, as in
// Excel. It keeps the file's text and where its rows are in it: a row's
// fields are split again when they are wanted (see split.go).
type File struct {
	Dialect Dialect
	// Broken: its text holds characters cut in half, as UTF-16 can, which are
	// read as U+FFFD. Rewriting them would lose bytes, so edits are refused.
	Broken bool
	// Open is the line on which a quote opens that is never closed, else 0. All that comes
	// after it is one field, as in Excel, so such a file is read and not written again.
	Open int
	// Odd is the line of the first byte that is no character of the file's encoding, else 0.
	// Such bytes stay as they are.
	Odd    int
	text   string
	in     input.Fields
	rows   []span
	tail   string // blank lines after the last row
	width  int    // the usual number of fields in a row
	used   int    // the last column with a field that is not empty
	offset bool   // a timestamp with a UTC offset
	// The sep= line belongs to the file, not the sheet. Keep its
	// spelling and line break even when the first row changes.
	directive string
	// sheet and looks are its values, once made to be edited (Editing), and
	// the format each was written in, by its cell's Fmt. Encode compares
	// with them: nothing may change them.
	sheet *grid.Sheet
	looks []grid.Format
}

// span is a row in a file's text, its line break included, and how many
// fields it has.
type span struct{ from, to, fields int }

// Told is what is uncertain or wrong with the file, for people.
func (f *File) Told() (out []string) {
	if f.Dialect.guess != "" {
		out = append(out, f.Dialect.guess)
	}
	if f.Open > 0 {
		out = append(out, fmt.Sprintf("a quote opens on line %d and is never closed: all after it is read as one value, as in Excel. Close it before the file is edited or counted on", f.Open))
	}
	if f.Odd > 0 {
		out = append(out, fmt.Sprintf("line %d holds a byte that is no UTF-8, as the rest of the file is: it stays as it is, and shows as \uFFFD", f.Odd))
	}
	if f.offset {
		out = append(out, "timestamps with a UTC offset are text: they sort by spelling, not by instant")
	}
	return out
}

// Len is the number of rows, and Row the fields of one, from 0.
func (f *File) Len() int           { return len(f.rows) }
func (f *File) Cols() int          { return f.used } // up to the last field that holds something
func (f *File) Row(i int) []string { return f.fields(i, nil) }

// FieldCount counts the fields as written, including empty ones.
func (f *File) FieldCount() int {
	n := 0
	for _, row := range f.rows {
		n += row.fields
	}
	return n
}

// Spelling gives a field as written (quotes included) and as read before
// type inference. Both are in the decoded text. Rows and columns start at 1;
// an empty field is present, a missing field on a short row isn't.
func (f *File) Spelling(row, col int) (raw, field string, ok bool) {
	if row < 1 || row > len(f.rows) || col < 1 || col > f.rows[row-1].fields {
		return "", "", false
	}
	f.in.Each(f.raw(row-1), func(r, s string) bool {
		col--
		if col != 0 {
			return true
		}
		raw, field, ok = r, s, true
		return false
	})
	return
}

// DecimalComma tells which decimal mark was used to read the fields.
func (f *File) DecimalComma() bool { return f.Dialect.DecimalComma }

func (f *File) fields(i int, buf []string) []string {
	sp := f.rows[i]
	if sp.fields == 0 {
		return buf[:0]
	}
	buf = buf[:0]
	f.in.Each(f.text[sp.from:sp.to], func(_, field string) bool { buf = append(buf, field); return true })
	return buf
}

// raws adds the fields of row i to buf as they stand in the file, quotes and all, and gives
// the line break after them.
func (f *File) raws(i int, buf []string) (_ []string, body, end string) {
	s := f.raw(i)
	if f.in.Break(s) > 0 {
		return buf, "", s
	}
	stop, _, _ := f.in.Each(s, func(raw, _ string) bool { buf = append(buf, raw); return true })
	return buf, s[:stop], s[stop:]
}

// mostFields is the last column with a name of four letters, ZZZZ: far past a
// sheet's last (XFD), and the end of what can be read.
const mostFields = 26 + 26*26 + 26*26*26 + 26*26*26*26

func (f *File) raw(i int) string { return f.text[f.rows[i].from:f.rows[i].to] }

// DefaultDialect is the dialect of a new file at path: tabs for .tsv,
// commas otherwise; UTF-8 without a byte order mark; LF line breaks.
func DefaultDialect(path string) Dialect {
	d := Dialect{Comma: ',', Encoding: "utf-8", FinalNewline: true, Tabs: strings.EqualFold(filepath.Ext(path), ".tsv")}
	if d.Tabs {
		d.Comma = '\t'
	}
	return d
}

// Parse reads a delimited file. path's extension decides between commas
// and tabs (.tsv); a .csv file using semicolons, tabs or pipes instead is
// recognised by its first lines.
func Parse(data []byte, path string) (*File, error) { return ParseAs(data, path, nil) }

// ParseAs reads a file whose dialect is known, as that of the version it was
// written over: what is left in it may no longer show it. nil: it is not.
func ParseAs(data []byte, path string, known *Dialect) (*File, error) {
	if is := foreign(data); is != "" {
		return nil, fmt.Errorf("%s is %s, whatever its name says: give it the extension %s", path, is, foreignExt[is])
	}
	text, enc, bom, err := decode(data, known)
	if err != nil {
		return nil, err
	}
	f := &File{Dialect: Dialect{Encoding: enc, BOM: bom}, text: text, in: input.Fields{CR: input.BareCR(text)}}
	switch {
	case enc == "utf-16le" || enc == "utf-16be":
		again, err := f.Dialect.bytes([]byte(text))
		f.Broken = err != nil || !bytes.Equal(again, data)
		if f.Broken && !bom {
			return nil, fmt.Errorf("the file looks like UTF-16 without a byte order mark, but has broken characters: save it as UTF-8 or UTF-16 with a byte order mark")
		}
	case enc == "utf-8":
		if at := oddByte(text); at >= 0 {
			f.Odd = f.in.LineOf(text, at)
		}
	}
	if known != nil {
		f.Dialect = *known
		f.Dialect.Encoding, f.Dialect.BOM = enc, bom
	} else {
		f.Dialect.Tabs = strings.EqualFold(filepath.Ext(path), ".tsv")
	}
	at := 0
	if sep, skip := input.Separator(text); !f.Dialect.Tabs && skip > 0 {
		f.Dialect.Comma, f.Dialect.guess = sep, ""
		f.directive, at = text[:skip], skip
	} else if known == nil || known.guess != "" {
		// An edit does not turn a guess into knowledge. The next version
		// may still be ambiguous, or its new rows may settle the question.
		f.Dialect.Comma, f.Dialect.guess = sniff(text, f.Dialect.Tabs)
	}
	f.in.Sep = string(f.Dialect.Comma)
	f.Dialect.FinalNewline = text == "" || strings.HasSuffix(text, "\n") || strings.HasSuffix(text, "\r")
	widths := map[int]int{}
	for {
		// A blank line is an empty row, but after the last one.
		blanks := len(f.rows)
		from := at
		for n := f.in.Break(text[at:]); n > 0; n = f.in.Break(text[at:]) {
			f.rows = append(f.rows, span{from: at, to: at + n})
			at += n
		}
		if at == len(text) {
			f.rows = f.rows[:blanks] // after the last row
			f.tail = text[from:]
			break
		}
		n := 0
		_, next, open := f.in.Each(text[at:], func(_, field string) bool {
			if n++; field != "" {
				f.used = max(f.used, n)
				if !f.offset && input.OffsetTime(field) {
					f.offset = true
				}
			}
			return n <= mostFields
		})
		if n > mostFields {
			return nil, fmt.Errorf("%s has a line of more than %d columns, and a sheet holds %d: is it the right file, with the right delimiter?", path, mostFields, grid.MaxCols)
		}
		if open >= 0 {
			f.Open = f.in.LineOf(text, at+open)
		}
		f.rows = append(f.rows, span{at, at + next, n})
		at += next
		widths[n]++
	}
	if known == nil {
		end := f.tail
		if len(f.rows) > 0 {
			_, _, end = f.raws(0, nil)
		}
		if end == "" && f.directive != "" {
			end = f.directive[4+len(f.in.Sep):]
		}
		end = end[:f.in.Break(end)]
		f.Dialect.CRLF, f.Dialect.CR = end == "\r\n", end == "\r"
	}
	if known == nil || known.Comma != f.Dialect.Comma {
		f.Dialect.DecimalComma = f.Dialect.Comma == ';' && f.decimalComma()
	}
	for w, n := range widths {
		if n > widths[f.width] || n == widths[f.width] && w > f.width {
			f.width = w
		}
	}
	return f, nil
}

// foreign tells what a file is that is no text at all, "" for one that may be.
func foreign(data []byte) string {
	switch {
	case bytes.HasPrefix(data, []byte("PK\x03\x04")):
		return "an Excel workbook"
	case bytes.HasPrefix(data, []byte("\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1")):
		return "an old Excel workbook"
	}
	return ""
}

var foreignExt = map[string]string{"an Excel workbook": ".xlsx", "an old Excel workbook": ".xls, and save it as .xlsx in Excel"}

// decode turns a file's bytes into text: UTF-8 (with or without a byte
// order mark), UTF-16, or else Windows-1252, the usual encoding
// of CSV files Excel saves on Windows, which it stays where it is known to be:
// one without a letter beyond ASCII left reads as UTF-8 too. UTF-8 with a bad byte in it is
// still that where most of what is beyond ASCII is well formed, which other text never is.
func decode(data []byte, known *Dialect) (text, enc string, bom bool, err error) {
	switch {
	case bytes.HasPrefix(data, []byte{0xEF, 0xBB, 0xBF}):
		return string(data[3:]), "utf-8", true, nil
	case bytes.HasPrefix(data, []byte{0xFF, 0xFE}):
		b, err := unicode.UTF16(unicode.LittleEndian, unicode.ExpectBOM).NewDecoder().Bytes(data)
		return string(b), "utf-16le", true, err
	case bytes.HasPrefix(data, []byte{0xFE, 0xFF}):
		b, err := unicode.UTF16(unicode.BigEndian, unicode.ExpectBOM).NewDecoder().Bytes(data)
		return string(b), "utf-16be", true, err
	case known != nil && (known.Encoding == "utf-16le" || known.Encoding == "utf-16be"):
		enc = known.Encoding
	case bytes.IndexByte(data, 0) >= 0:
		enc = input.UnmarkedOrder(data)
		if enc == "" {
			return "", "", false, fmt.Errorf("zero bytes in the file but no clear UTF-16 byte order: save it as UTF-8 or UTF-16 with a byte order mark")
		}
	case known != nil && known.Encoding == "utf-8", (known == nil || known.Encoding != "windows-1252") && mostlyUTF8(data):
		return string(data), "utf-8", false, nil
	default:
		return fromANSI(data), "windows-1252", false, nil
	}
	order := unicode.LittleEndian
	if enc == "utf-16be" {
		order = unicode.BigEndian
	}
	b, err := unicode.UTF16(order, unicode.IgnoreBOM).NewDecoder().Bytes(data)
	return string(b), enc, false, err
}

// mostlyUTF8 tells whether data has more characters beyond ASCII that are well formed UTF-8
// than bytes that are not, or none of either. As many of each: where the characters are the
// letters of western Europe (é is Ã© in Windows-1252, and nobody writes that; ß« there is a
// letter of N'Ko in UTF-8, and nobody writes that).
func mostlyUTF8(data []byte) bool {
	good, bad, west := 0, 0, 0
	for i := 0; i < len(data); {
		if data[i] < utf8.RuneSelf {
			i++
			continue
		}
		r, n := utf8.DecodeRune(data[i:])
		if i += n; r == utf8.RuneError && n == 1 {
			bad++
		} else {
			good++
			if r >= 0xC0 && r <= 0xFF {
				west++
			}
		}
	}
	return bad == 0 || good > bad || good == bad && west == good
}

// oddByte is where the first byte stands that is no UTF-8, -1 for none.
func oddByte(s string) int {
	if utf8.ValidString(s) {
		return -1
	}
	for i := 0; i < len(s); {
		r, n := utf8.DecodeRuneInString(s[i:])
		if r == utf8.RuneError && n == 1 {
			return i
		}
		i += n
	}
	return -1
}

// fromANSI reads windows-1252 text. The five bytes it has no letter for are the
// control characters of their number, as Windows and Excel read them, so that they
// are written again as they were.
func fromANSI(data []byte) string {
	var b strings.Builder
	b.Grow(len(data) + len(data)/8)
	for _, c := range data {
		if r := charmap.Windows1252.DecodeByte(c); r != utf8.RuneError {
			b.WriteRune(r)
		} else {
			b.WriteRune(rune(c))
		}
	}
	return b.String()
}

// toANSI writes it; the first letter it has no byte for is given where there is one.
func toANSI(text []byte) (out []byte, no rune, ok bool) {
	out = make([]byte, 0, len(text))
	for len(text) > 0 {
		r, n := utf8.DecodeRune(text)
		text = text[n:]
		switch c, is := charmap.Windows1252.EncodeRune(r); {
		case is:
			out = append(out, c)
		case r >= 0x80 && r < 0xA0 && charmap.Windows1252.DecodeByte(byte(r)) == utf8.RuneError:
			out = append(out, byte(r))
		default:
			return nil, r, false
		}
	}
	return out, 0, true
}

func encoder(d Dialect) *encoding.Encoder {
	policy := unicode.IgnoreBOM
	if d.BOM {
		policy = unicode.UseBOM
	}
	switch d.Encoding {
	case "utf-16le":
		return unicode.UTF16(unicode.LittleEndian, policy).NewEncoder()
	case "utf-16be":
		return unicode.UTF16(unicode.BigEndian, policy).NewEncoder()
	}
	return nil
}

// separators are what may stand between the fields of a .csv file.
var separators = []rune{',', ';', '\t', '|'}

// sniff favours a separator that gives the same number of fields on many
// rows. A header without it counts against it (think of decimal commas
// under a header with semicolons). Commas are the .csv default; it takes
// more than a lone mark below the header to change that. Two marks
// in the same row can be a header below a title, even without data.
func sniff(text string, tabs bool) (rune, string) {
	if tabs {
		return '\t', ""
	}
	best, tied := candidates(text, false)
	if !best.first && best.split <= 1 && best.rows >= 10 {
		best, tied = candidates(text, true)
	}
	switch {
	case best.split == 0:
		return ',', ""
	case best.sep != ',' && !best.first && best.marks == 1 && best.quoted == 0:
		return ',', fmt.Sprintf("assumed one column: %q occurs outside quotes in only one row; quote the value if it is text, or use the separator in another row too", best.sep)
	case tied || !best.first && !best.titled || best.split == 1 && (best.rows > 1 || best.sep != ','):
		return best.sep, fmt.Sprintf("assumed %q separates fields; quote any value that contains it", best.sep)
	}
	return best.sep, ""
}

func candidates(text string, further bool) (best sample, tied bool) {
	for _, sep := range separators {
		s := sample{sep: sep}
		s.look(text, further)
		if best.sep == 0 || s.score > best.score || s.score == best.score && s.quoted > best.quoted {
			best, tied = s, false
		} else if s.score == best.score && s.quoted == best.quoted && s.score > 0 {
			tied = true
			// Two rows or two marks beat one stray mark under a title.
			if !s.first && !best.first && (s.split > best.split || best.marks == 1 && s.marks > 1) {
				best = s
			}
		}
	}
	return best, tied
}

// sample counts records, not physical lines: a quoted field may run over
// several. Only the first ten nonblank rows vote. If they show no header
// and at most one split, look further for a second row before deciding
// that a ragged file is one column.
type sample struct {
	sep                rune
	rows, split, score int
	first              bool
	marks              int  // separators outside quotes
	titled             bool // rows of equal width below a title
	quoted             int  // split rows with a quote next to a separator
}

func (s *sample) look(text string, further bool) {
	in := input.Fields{Sep: string(s.sep), CR: true}
	if further && !strings.Contains(text, in.Sep) {
		return
	}
	counts := map[int]int{}
	for text != "" && (s.rows < 10 || further && s.split < 2) {
		if n := in.Break(text); n > 0 {
			text = text[n:]
			continue
		}
		n, quoted := 0, false
		body, next, _ := in.Each(text, func(raw, _ string) bool {
			n++
			if strings.HasPrefix(raw, `"`) && (n > 1 || strings.HasSuffix(raw, `"`)) {
				quoted = true
			}
			return true
		})
		row := text[:body]
		text = text[next:]
		if strings.TrimSpace(row) == "" {
			continue
		}
		s.rows++
		if n > 1 {
			s.first = s.first || s.rows == 1
			s.marks += n - 1
			if quoted {
				s.quoted++
			}
			s.split++
			counts[n]++
			// Quoted fields identify the separator too, even where
			// rows differ in width and each quote holds a comma.
			s.score = max(s.score, counts[n], s.quoted)
		}
	}
	s.score = s.score * 100 / max(1, min(10, s.rows))
	if !s.first {
		s.titled = s.split > 1 && s.split == s.rows-1 && len(counts) == 1
		s.score /= 2
	}
}

// decimalComma tells whether numbers use a decimal comma: some fields read
// like 3,5 and none like 3.5. A mark followed by three digits (1,234 or
// 1.234) could group thousands either way, and tells nothing.
func (f *File) decimalComma() bool {
	comma := false
	var row []string
	for i := range f.rows {
		row = f.fields(i, row)
		for _, s := range row {
			if !strings.ContainsAny(s, ".,") {
				continue
			}
			if numberWith(s, ',', '.') {
				comma = true
			} else if numberWith(s, '.', ',') {
				return false
			}
		}
	}
	return comma
}

// numberWith tells whether s is a number with dec as its decimal mark (and
// group between thousands) whose decimal part is not three digits long.
func numberWith(s string, dec, group byte) bool {
	s = core(s)
	i := strings.LastIndexByte(s, dec)
	if i <= 0 || i == len(s)-1 || len(s)-i-1 == 3 || strings.IndexByte(s[:i], dec) >= 0 {
		return false
	}
	for _, r := range s[i+1:] {
		if r < '0' || r > '9' {
			return false
		}
	}
	for _, r := range s[:i] {
		if (r < '0' || r > '9') && byte(r) != group {
			return false
		}
	}
	return true
}

// Value reads a field as a typed value, the way sheets reads typed input:
// numbers, dates, percentages, currency. A field starting with = stays text:
// a CSV file holds values, not formulas.
func (d Dialect) Value(field string) input.Value {
	if d.DecimalComma {
		// Only a number reads with its marks swapped: 3.5.1 stays 3.5.1.
		if swapped := swapMarks(field); swapped != field {
			if v := input.Parse(swapped, false); v.Kind == grid.Number {
				return v
			}
		}
	}
	if field != "" && field[0] == '\'' { // which marks a text where one is typed, not in a file
		return input.Value{Kind: grid.Text, Text: field}
	}
	v := input.Parse(field, false)
	if v.Formula != "" {
		return input.Value{Kind: grid.Text, Text: field}
	}
	return v
}

// swapMarks turns 1.234,56 into 1,234.56 in a field that is a number (in
// a file with decimal commas), and leaves other fields alone.
func swapMarks(field string) string {
	if !strings.ContainsAny(field, ".,") {
		return field
	}
	if c := core(field); c == "" || strings.Trim(c, "0123456789.,") != "" {
		return field
	}
	return strings.NewReplacer(".", ",", ",", ".").Replace(field)
}

// core is what a field has between a sign or a currency and a % or a currency: the digits of
// one that is a number.
func core(field string) string {
	digit := func(r rune) bool { return r >= '0' && r <= '9' || r == '.' || r == ',' }
	i, j := strings.IndexFunc(field, digit), strings.LastIndexFunc(field, digit)
	if i < 0 || i > 8 || len(field)-j > 8 {
		return ""
	}
	if i > 0 && !beside(field[:i]) || j+1 < len(field) && !beside(field[j+1:]) {
		return ""
	}
	return field[i : j+1]
}

// beside tells whether text stands beside the digits of a number: a sign, a parenthesis, a %, a currency.
func beside(s string) bool {
	s = strings.Trim(s, "+-()% ")
	return s == "" || input.Symbol(s)
}

// Workbook is the file as a workbook of one sheet, named sheet.
func (f *File) Workbook(sheet string) *grid.Workbook {
	wb := f.workbook(sheet, false)
	wb.CSV = f
	return wb
}

// Editing is the file as a workbook to change and write back: a plain
// number also carries the decimals it was written with, which a new value
// in its cell keeps (see look). The cells stay the file's (Encode reads
// them): an editor copies a row before it changes it.
func (f *File) Editing(sheet string) *grid.Workbook {
	wb := f.workbook(sheet, true)
	f.sheet, f.looks = wb.Sheets[0], wb.Formats
	return wb
}

func (f *File) workbook(sheet string, decimals bool) *grid.Workbook {
	wb := &grid.Workbook{Format: "csv", Formats: []grid.Format{{}}}
	formats := map[grid.Format]uint16{{}: 0}
	s := grid.NewSheet(sheet)
	// Many rows are read side by side, some thousand at a time. A format has its
	// number by where it is first met, as if they were read one after the other.
	parts := make([]rowsMade, (len(f.rows)+rowsAtOnce-1)/rowsAtOnce)
	if len(parts) == 1 {
		parts[0] = f.make(0, len(f.rows), decimals)
	} else {
		var wg fault.Group
		turn := make(chan struct{}, runtime.GOMAXPROCS(0))
		for i := range parts {
			turn <- struct{}{}
			wg.Go("rows of a .csv file", func() {
				parts[i] = f.make(i*rowsAtOnce, min((i+1)*rowsAtOnce, len(f.rows)), decimals)
			}, func() { <-turn })
		}
		wg.Wait()
	}
	for i, p := range parts {
		now, same := make([]uint16, len(p.formats)), true
		for k, fm := range p.formats {
			n, ok := formats[fm]
			if !ok {
				n = uint16(len(wb.Formats))
				formats[fm] = n
				wb.Formats = append(wb.Formats, fm)
			}
			now[k], same = n, same && int(n) == k
		}
		for k, cells := range p.rows {
			if cells == nil {
				continue
			}
			for c := 0; !same && c < len(cells); c++ {
				cells[c].Fmt = now[cells[c].Fmt]
			}
			s.SetRow(i*rowsAtOnce+k+1, cells)
		}
	}
	wb.Sheets = []*grid.Sheet{s}
	return wb
}

var rowsAtOnce = 4096 // fewer in tests

// rowsMade are rows as cells, nil for one with nothing in it, and the formats their
// Fmt counts in.
type rowsMade struct {
	rows    [][]grid.Cell
	formats []grid.Format
}

// make reads rows from..to as cells.
func (f *File) make(from, to int, decimals bool) rowsMade {
	out := rowsMade{rows: make([][]grid.Cell, to-from), formats: []grid.Format{{}}}
	formats := map[grid.Format]uint16{{}: 0}
	var row []string
	var room []grid.Cell // for the rows to come: one allocation for many
	for r := from; r < to; r++ {
		row = f.fields(r, row)
		n := len(row)
		for n > 0 && row[n-1] == "" {
			n--
		}
		if n == 0 {
			continue
		}
		if len(room) < n {
			room = make([]grid.Cell, max(n, min(grid.Room, n*(to-r))))
		}
		cells := room[:n:n]
		room = room[n:]
		for c, field := range row[:n] {
			if field == "" {
				continue
			}
			v := f.Dialect.Value(field)
			cell := &cells[c]
			cell.Kind, cell.Text, cell.Num, cell.Bool = v.Kind, v.Text, v.Num, v.Bool
			fm := v.Fmt
			if decimals {
				fm = look(v)
			}
			if v.Kind == grid.Number && fm.Kind != grid.General {
				i, ok := formats[fm]
				if !ok {
					i = uint16(len(out.formats))
					formats[fm] = i
					out.formats = append(out.formats, fm)
				}
				cell.Fmt = i
			}
		}
		out.rows[r-from] = cells
	}
	return out
}

// look is the format a field shows its number in: as typed (1,200,
// $5.50, 12%), and a plain number with the decimals it was written with,
// so that a new value there keeps them (80,48 raised to 84,50, not 84,5).
func look(v input.Value) grid.Format {
	if v.Kind == grid.Number && v.Fmt.Kind == grid.General && v.Fmt.Decimals > 0 {
		if n := v.Fmt.Decimals; n < len(plainDecimals) {
			return plainDecimals[n]
		}
		return grid.ClassifyFormat("0." + strings.Repeat("0", v.Fmt.Decimals))
	}
	return v.Fmt
}

// plainDecimals are the formats of numbers with so many decimals, made once.
var plainDecimals = func() (fs [16]grid.Format) {
	for n := range fs {
		fs[n] = grid.ClassifyFormat("0." + strings.Repeat("0", n))
	}
	return fs
}()

// SheetName names the sheet of a file after it, as Excel does: its name
// without the extension, cut to 31 characters, without characters a sheet
// name cannot hold.
func SheetName(path string) string {
	name, _ := sheetName(path)
	return name
}

// NameNotice says when a file's name was too long to give its sheet.
func NameNotice(path string) string {
	name, n := sheetName(path)
	if n > 31 {
		return fmt.Sprintf("the name has %d characters, and a sheet name holds 31: shortened to %s; rename the file for another name", n, grid.QuoteSheet(name))
	}
	return ""
}

func sheetName(path string) (string, int) {
	base := strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
	base = strings.Map(func(r rune) rune {
		if strings.ContainsRune(`[]:*?/\`, r) {
			return '_'
		}
		return r
	}, base)
	base = strings.Trim(base, "'")
	// A supplementary character takes two places. Do not cut it in
	// half or leave an apostrophe at the new end of the name.
	end, n := len(base), 0
	for i, r := range base {
		n++
		if r > 0xffff {
			n++
		}
		if n > 31 && end == len(base) {
			end = i
		}
	}
	base = strings.TrimRight(base[:end], "'")
	if base == "" {
		base = "Sheet1"
	}
	return base, n
}

// Text writes a value as a field: the way sheets reads it back to the same
// value and format (ISO dates, 12%, $1,200.50).
func Text(v grid.Cell, f grid.Format, d Dialect, date1904 bool) string {
	switch v.Kind {
	case grid.Text, grid.Error:
		return v.Text
	case grid.Bool:
		if v.Bool {
			return "TRUE"
		}
		return "FALSE"
	case grid.Number:
	default:
		return ""
	}
	if f.Kind == grid.Date && v.Num > 0 && v.Num < 1 && !date1904 {
		return d.marked(grid.WholeNumber(v.Num)) // no date has it: a number typed where dates are
	}
	if f.Kind.IsTemporal() {
		return grid.ExactTemporal(v.Num, f, date1904)
	}
	// A number someone put there keeps every digit; a result has the noise of binary
	// arithmetic behind the 15th.
	digits := grid.WholeNumber
	if v.Formula != "" {
		digits = grid.FormatNumber
		if d.Plain {
			digits = grid.ShowNumber
		}
	}
	var t string
	switch {
	case f.Kind == grid.Percent && v.Formula == "":
		t = grid.WholePercent(v.Num) + "%"
	case f.Kind == grid.Percent:
		t = digits(v.Num*100) + "%"
	case d.Plain:
		t = digits(v.Num)
	default:
		t = numberText(v.Num, f, digits)
	}
	return d.marked(t)
}

// marked has a number's marks as the file has them.
func (d Dialect) marked(t string) string {
	if d.DecimalComma {
		return strings.NewReplacer(".", ",", ",", ".").Replace(t)
	}
	return t
}

func numberText(n float64, f grid.Format, digits func(float64) string) string {
	switch f.Kind {
	case grid.Integer, grid.Decimal:
		return spaced(digits(n), f.Decimals, groups(f))
	case grid.Currency:
		sym := f.Symbol
		if sym == "" {
			sym = "$"
		}
		body := spaced(digits(math.Abs(n)), f.Decimals, true)
		t := sym + body
		if !prefixSymbol[sym] {
			t = body + " " + sym
		}
		if n < 0 {
			t = "-" + t
		}
		return t
	}
	return digits(n)
}

// sameLook tells whether a field read as format a shows a value the way
// format b does.
func sameLook(a, b grid.Format, kind grid.Kind) bool {
	if kind != grid.Number {
		return true
	}
	return a.Kind == b.Kind && a.Decimals == b.Decimals && a.Symbol == b.Symbol && groups(a) == groups(b)
}

// groups tells whether a format writes thousands separators: one typed
// with them (1,200), or whose code has them (#,##0.00, not 0.00).
func groups(f grid.Format) bool {
	if f.Code == "" {
		return true
	}
	digit := func(c byte) bool { return c == '0' || c == '#' || c == '?' }
	for i := 1; i+1 < len(f.Code); i++ {
		if f.Code[i] == ',' && digit(f.Code[i-1]) && digit(f.Code[i+1]) {
			return true
		}
	}
	return false
}

// spaced gives the digits of a number at least so many decimals, and, grouped, thousands
// separators.
func spaced(s string, decimals int, grouped bool) string {
	if strings.ContainsAny(s, "eE") {
		return s
	}
	whole, frac, _ := strings.Cut(s, ".")
	if grouped {
		neg := strings.HasPrefix(whole, "-")
		whole = strings.TrimPrefix(whole, "-")
		var b strings.Builder
		for i, r := range whole {
			if i > 0 && (len(whole)-i)%3 == 0 {
				b.WriteByte(',')
			}
			b.WriteRune(r)
		}
		if whole = b.String(); neg {
			whole = "-" + whole
		}
	}
	for len(frac) < decimals {
		frac += "0"
	}
	if frac != "" {
		whole += "." + frac
	}
	return whole
}

// prefixSymbol are the currency symbols written before the number.
var prefixSymbol = map[string]bool{"$": true, "€": true, "£": true, "¥": true, "₹": true, "₽": true, "₩": true, "₺": true, "₪": true, "₫": true, "₱": true, "฿": true, "₴": true, "₦": true, "R$": true}
