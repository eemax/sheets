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
// rows. A workbook whose rows cannot be told apart safely it gives back as it
// is.
func RowsOnly(data []byte, keep SheetRows) []byte {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return data
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, f := range zr.File {
		p.files[strings.ToLower(f.Name)] = f
	}
	_, _, sheets, err := p.workbookParts()
	if err != nil {
		return data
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
			if err := zw.Copy(f); err != nil {
				return data
			}
			continue
		}
		w, err := zw.CreateHeader(&zip.FileHeader{Name: f.Name, Method: zip.Store})
		if err != nil {
			return data
		}
		r, err := f.Open()
		if err != nil {
			return data
		}
		from := readAhead(r)
		err = copyRows(w, from, keep[name])
		from.Close()
		r.Close()
		if err != nil {
			return data
		}
	}
	if zw.Close() != nil {
		return data
	}
	return out.Bytes()
}

// copyRows copies the XML of a sheet without the rows not in keep.
func copyRows(w io.Writer, r io.Reader, keep map[int]bool) error {
	bw := bufio.NewWriter(w)
	x := &scanner{r: r}
	last, leaveOut := 0, false
	for {
		at := x.pos
		err := x.next()
		if err == io.EOF {
			return bw.Flush()
		}
		if err != nil {
			return err
		}
		// What was read: from its start, which a refill moves to 0.
		if x.moved {
			at, x.moved = 0, false
		}
		raw := x.buf[at:x.pos]
		if x.kind == startToken && string(x.name) == "row" {
			// In order and numbered, or leaving one out renumbers others.
			n, err := strconv.Atoi(string(x.attr("r")))
			if err != nil || n <= last || n > grid.MaxRows {
				return errOdd
			}
			last, leaveOut = n, !keep[n]
			if leaveOut && !x.closing && bytes.HasPrefix(raw, []byte("<row")) {
				if err := x.skipPast([]byte("</row>")); err != nil {
					return err
				}
				leaveOut = false
				continue
			}
		}
		if !leaveOut {
			if _, err := bw.Write(raw); err != nil {
				return err
			}
		}
		if x.kind == endToken && string(x.name) == "row" {
			leaveOut = false
		}
	}
}

// skipPast passes over all up to and with the end of an element, unread. In
// plain XML its end tag stands nowhere else.
func (s *scanner) skipPast(end []byte) error {
	for {
		b := s.buf[s.pos:s.end]
		if i := bytes.Index(b, end); i >= 0 {
			if bytes.Contains(b[:i], []byte("<!")) {
				return errOdd
			}
			s.pos += i + len(end)
			return nil
		}
		if s.readErr != nil {
			return errOdd
		}
		s.fill()
	}
}
