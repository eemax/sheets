package xlsx

import (
	"archive/zip"
	"bufio"
	"bytes"
	"io"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// SheetRows are rows of sheets, by the sheet's name.
type SheetRows map[string]map[int]bool

// Add adds rows from..to of a sheet.
func (s SheetRows) Add(sheet string, from, to int) {
	if s[sheet] == nil {
		s[sheet] = map[int]bool{}
	}
	for r := from; r <= to; r++ {
		s[sheet][r] = true
	}
}

// RowsOnly gives a workbook as it is but for its rows: it holds those of
// keep. It is for looking at a part of a large workbook with what reads
// whole ones, never for saving, nor for computing a formula that reads other
// rows. A workbook whose rows cannot be told apart safely, or that has no
// others, it gives back as it is, and cut is false.
func RowsOnly(data []byte, keep SheetRows) (part []byte, cut bool) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return data, false
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, f := range zr.File {
		p.files[strings.ToLower(f.Name)] = f
	}
	_, _, sheets, err := p.workbookParts()
	if err != nil {
		return data, false
	}
	names := map[string]string{} // part, in lower case → sheet
	for name, part := range sheets {
		names[strings.ToLower(strings.TrimPrefix(part, "/"))] = name
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, f := range zr.File {
		name, isSheet := names[strings.ToLower(f.Name)]
		if !isSheet {
			if err := copyRaw(zw, f); err != nil {
				return data, false
			}
			continue
		}
		w, err := zw.CreateHeader(&zip.FileHeader{Name: f.Name, Method: zip.Store})
		if err != nil {
			return data, false
		}
		r, err := f.Open()
		if err != nil {
			return data, false
		}
		some, err := func() (bool, error) {
			from := readAhead(r)
			defer from.Close()
			return copyRows(w, from, keep[name])
		}()
		cut = cut || some
		r.Close()
		if err != nil {
			return data, false
		}
	}
	if zw.Close() != nil || !cut {
		return data, false
	}
	return out.Bytes(), true
}

// copyRows copies the XML of a sheet without the rows not in keep; cut tells
// that it left some out.
func copyRows(w io.Writer, r io.Reader, keep map[int]bool) (cut bool, err error) {
	bw := bufio.NewWriter(w)
	x := &scanner{r: r}
	last, leaveOut := 0, false
	for {
		err := x.next()
		if err == io.EOF {
			return cut, bw.Flush()
		}
		if err != nil {
			return cut, err
		}
		if x.kind == startToken && string(x.name) == "row" {
			// In order and numbered, or leaving one out renumbers others.
			n, err := strconv.Atoi(string(x.attr("r")))
			if err != nil || n <= last || n > grid.MaxRows {
				return cut, errOdd
			}
			last, leaveOut = n, !keep[n]
			cut = cut || leaveOut
			if leaveOut && !x.closing && bytes.HasPrefix(x.raw(), []byte("<row")) {
				if err := x.skipPast([]byte("</row")); err != nil {
					return cut, err
				}
				leaveOut = false
				continue
			}
		}
		if !leaveOut {
			if _, err := bw.Write(x.raw()); err != nil {
				return cut, err
			}
		}
		if x.kind == endToken && string(x.name) == "row" {
			leaveOut = false
		}
	}
}

// skipPast passes over all up to and with an element's end tag, unread, given
// without its >. In plain XML it stands nowhere else.
func (s *scanner) skipPast(end []byte) error {
	s.start = s.pos
	for {
		b := s.buf[s.pos:s.end]
		if i := bytes.Index(b, end); i >= 0 && i+len(end) < len(b) {
			if b[i+len(end)] != '>' || bytes.Contains(b[:i], []byte("<!")) {
				return errOdd
			}
			s.pos += i + len(end) + 1
			return nil
		}
		if s.readErr != nil || s.full() {
			return errOdd
		}
		s.fill()
	}
}
