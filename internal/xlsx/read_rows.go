package xlsx

import (
	"bytes"
	"encoding/xml"
	"errors"
	"io"
	"maps"
	"runtime"
	"sync"

	"github.com/eemax/sheets/internal/grid"
)

// The cells of a large sheet are read side by side: its part is cut before
// a row now and then, as it is inflated, and the pieces are read each on its
// own, as if the rows before had been read. Whatever makes a cut uncertain (a
// comment, rows that do not say their number, or are out of order) has
// the rest, or all of it, read in one go.

// rowsPiece is how much of a part is read at a time.
var rowsPiece = 256 << 10

// reading at once: pieces of all sheets, of all workbooks.
var rowsTurn = make(chan struct{}, runtime.GOMAXPROCS(0))

var errRowOrder = errors.New("rows out of order")

// rowsRead is what a piece of a sheet holds.
type rowsRead struct {
	sh      *grid.Sheet // its rows from base on
	lay     *layout
	base    int // the row before its first
	last    int // the last row wanted
	shared  map[string]sharedFormula
	pending bool
	err     error
}

// worksheet reads one sheet's XML into sh. It reports whether any formula
// value is pending. No row after last is read.
func (p *pkg) worksheet(name string, last int, sh *grid.Sheet, lay *layout, sst []string, xfFmt []uint16, rich map[int]string, stale func(row, col int) bool) (bool, error) {
	read := func(rd *rowsRead, s *scanner) error {
		rd.pending, rd.err = readRows(&sheetScanner{scanner: s, sst: sst, reading: p.reading}, rd, xfFmt, rich, stale)
		return rd.err
	}
	r, err := p.open(name)
	if err != nil {
		return false, err
	}
	defer r.Close()
	was, wasLay := *sh, *lay
	head := &rowsRead{sh: sh, lay: lay, last: last, shared: map[string]sharedFormula{}}
	pieces := []*rowsRead{head}
	var wg sync.WaitGroup
	defer wg.Wait()
	shared := head.shared // of the pieces before
	next := head
	var kept []byte // read, and not given to a piece
	left := p.size(name) + 1
	for {
		// The part's size is the file's word: a piece is read on whatever it says.
		buf := make([]byte, len(kept)+max(min(left, rowsPiece), 512))
		copy(buf, kept)
		n, err := io.ReadFull(r, buf[len(kept):])
		buf, left = buf[:len(kept)+n], left-n
		if err != nil && err != io.EOF && err != io.ErrUnexpectedEOF {
			wg.Wait()
			return false, err
		}
		at, defs, ok := 0, shared, false
		if err == nil {
			at, defs, ok = cutRows(buf, shared)
		}
		if !ok {
			rowsTurn <- struct{}{}
			if err != nil {
				read(next, scannerOf(buf))
			} else {
				a := readAhead(r)
				read(next, &scanner{r: io.MultiReader(bytes.NewReader(buf), a)})
				a.Close()
			}
			<-rowsTurn
			break
		}
		rd, b := next, buf[:at]
		rowsTurn <- struct{}{}
		wg.Go(func() {
			defer func() { <-rowsTurn }()
			read(rd, scannerOf(b))
		})
		kept, shared = buf[at:], defs
		first, _ := tagAttr(kept[:bytes.IndexByte(kept, '>')], "r")
		row := atoi(first)
		if row > last {
			break
		}
		next = &rowsRead{sh: grid.NewSheet(sh.Name), lay: &layout{spills: map[[2]int]grid.Range{}, looks: lay.looks.empty()}, base: row - 1, last: last, shared: maps.Clone(shared)}
		pieces = append(pieces, next)
	}
	wg.Wait()
	for _, rd := range pieces {
		if rd.err == errRowOrder || rd.err == errOdd || rd.err != nil && len(pieces) > 1 {
			// Read as it stands, and what is wrong with it is said as ever. The
			// styles are left to readStyles where the rows are out of order.
			looks := lay.looks.empty()
			for {
				var one *rowsRead
				err := p.readPart(name, func(s *scanner) error {
					*sh, *lay = was, wasLay
					lay.spills, lay.looks = map[[2]int]grid.Range{}, looks.empty()
					one = &rowsRead{sh: sh, lay: lay, last: last, shared: map[string]sharedFormula{}}
					return read(one, s)
				})
				if err != errRowOrder || looks == nil {
					return one != nil && one.pending, err
				}
				looks = nil
			}
		}
	}
	for _, rd := range pieces[1:] {
		head.pending = head.pending || rd.pending
		sh.Take(rd.sh, rd.base)
		lay.take(rd.lay)
		lay.looks.take(rd.lay.looks, rd.base)
	}
	return head.pending, head.err
}

// scannerOf reads a piece held whole.
func scannerOf(b []byte) *scanner { return &scanner{buf: b, end: len(b), readErr: io.EOF} }

func atoi(s string) int {
	n := 0
	for _, c := range []byte(s) {
		if c < '0' || c > '9' || n > grid.MaxRows {
			return 0
		}
		n = n*10 + int(c-'0')
	}
	return n
}

// cutRows finds the last row of a piece of a sheet to cut before, and the
// shared formulas a piece from there on has to know: those of the pieces
// before, and of this one.
func cutRows(b []byte, before map[string]sharedFormula) (at int, shared map[string]sharedFormula, ok bool) {
	if bytes.Contains(b, []byte("</sheetData")) || bytes.Contains(b, []byte("<!")) {
		return 0, nil, false
	}
	if at = bytes.LastIndex(b, []byte("<row ")); at <= 0 {
		return 0, nil, false
	}
	end := bytes.IndexByte(b[at:], '>')
	if end < 0 { // cut within its tag
		if at = bytes.LastIndex(b[:at], []byte("<row ")); at <= 0 {
			return 0, nil, false
		}
		end = bytes.IndexByte(b[at:], '>')
	}
	if n, has := tagAttr(b[at:at+end], "r"); !has || atoi(n) < 1 {
		return 0, nil, false
	}
	shared = before
	for i := 0; ; {
		k := bytes.Index(b[i:at], []byte("shared"))
		if k < 0 {
			return at, shared, true
		}
		i += k + len("shared")
		tag := bytes.LastIndexByte(b[:i], '<')
		if tag < 0 || !bytes.HasPrefix(b[tag:], []byte("<f")) {
			continue // a text
		}
		e := bytes.IndexByte(b[i:at], '>')
		if e < 0 {
			return 0, nil, false
		}
		if b[i+e-1] == '/' {
			continue
		}
		stop := bytes.Index(b[i:at], []byte("</f>"))
		cell := bytes.LastIndex(b[:tag], []byte("<c "))
		if stop < 0 || cell < 0 {
			return 0, nil, false
		}
		var f struct {
			T    string `xml:"t,attr"`
			SI   string `xml:"si,attr"`
			Text string `xml:",chardata"`
		}
		ref, _ := tagAttr(b[cell:cell+bytes.IndexByte(b[cell:], '>')], "r")
		row, col, is := grid.ParseCell(ref)
		if xml.Unmarshal(b[tag:i+stop+len("</f>")], &f) != nil || !is {
			return 0, nil, false
		}
		if f.T == "shared" && f.Text != "" {
			if len(shared) == len(before) {
				shared = maps.Clone(before)
			}
			shared[f.SI] = sharedFormula{row, col, f.Text}
		}
	}
}

// take adds what was read of the rows that follow.
func (l *layout) take(o *layout) {
	l.cells = append(l.cells, o.cells...)
	l.rows = append(l.rows, o.rows...)
	l.links = append(l.links, o.links...)
	maps.Copy(l.spills, o.spills)
	l.conds, l.styled, l.valueMeta = l.conds || o.conds, l.styled || o.styled, l.valueMeta || o.valueMeta
}
