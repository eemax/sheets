package xlsx

import (
	"bytes"
	"encoding/xml"
	"errors"
	"io"
	"maps"
	"regexp"
	"runtime"
	"strings"

	"github.com/eemax/sheets/internal/fault"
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

// beforePiece is called before a piece of a sheet is unpacked, in tests.
var beforePiece func(sheet string)

// Pieces has sheets read in pieces of a size, and before called ahead of each; what it
// gives puts that back. It is for tests.
func Pieces(size int, before func(sheet string)) (back func()) {
	was, wasBefore := rowsPiece, beforePiece
	rowsPiece, beforePiece = size, before
	return func() { rowsPiece, beforePiece = was, wasBefore }
}

var errRowOrder = errors.New("rows out of order")

// errOrderEarly is a sheet that comes back to a row whose cells may have been given
// before all of it was read: what was given may not be all there is.
var errOrderEarly = errors.New("its rows are not in order, which Excel would repair, and the first of them were given before that was known: open the file whole")

// rowsRead is what a piece of a sheet holds.
type rowsRead struct {
	sh    *grid.Sheet // its rows from base on
	lay   *layout
	base  int // the row before its first
	last  int // the last row wanted
	next  int // the first row in the next piece; zero at the end of the part
	sight *sightPart
	// For who reads the sheet before all of it is there (see early.go): its rows as
	// they were when it was read, and the last of them.
	cells   *grid.Sheet
	to      int
	shared  map[string]sharedFormula
	pending bool
	err     error
}

// inRowsTurn waits for a turn to read at, and gives it back whatever comes of it: the
// next workbook waits for one too.
func inRowsTurn(fn func()) {
	rowsTurn <- struct{}{}
	defer func() { <-rowsTurn }()
	fn()
}

// restMost is how much of a part that cannot be cut is held at once for its looks to be
// read too. A larger one is read as it comes, and its looks when they are asked for.
var restMost = 64 << 20

// worksheet reads one sheet's XML into sh. It reports whether any formula
// value is pending. No row after last is read.
func (p *pkg) worksheet(name string, last int, sh *grid.Sheet, lay *layout, sst *sharedTexts, xfFmt []uint16, rich map[int]grid.Cell, stale func(row, col int) bool, tell *earlySheet) (bool, error) {
	sighted, over := lay.sight != nil, false // over: too much to hold at once
	read := func(rd *rowsRead, s *scanner) error {
		rd.pending, rd.err = readRows(&sheetScanner{scanner: s, sst: sst, reading: p.reading, date1904: p.date1904}, rd, xfFmt, rich, stale)
		if s.dec != nil {
			rd.lay.respelled = rd.lay.respelled || p.oddlySpelled(name)
		} else if s.respelled {
			rd.lay.respelled = true
		}
		return rd.err
	}
	sum := p.sums[strings.ToLower(strings.TrimPrefix(name, "/"))].claim()
	defer sum.close()
	r, err := p.open(name)
	if err != nil {
		return false, err
	}
	defer r.Close()
	was, wasLay := *sh, *lay
	head := &rowsRead{sh: sh, lay: lay, last: last, shared: map[string]sharedFormula{}}
	pieces := []*rowsRead{head}
	var wg fault.Group
	defer wg.Wait()
	shared := head.shared // of the pieces before
	next := head
	every := false  // the rows the part does not list are hidden
	var kept []byte // read, and not given to a piece
	left := p.size(name) + 1
	for {
		// The part's size is the file's word: a piece is read on whatever it says.
		buf := make([]byte, len(kept)+max(min(left, rowsPiece), 512))
		copy(buf, kept)
		if beforePiece != nil {
			beforePiece(sh.Name)
		}
		n, err := io.ReadFull(r, buf[len(kept):])
		buf, left = buf[:len(kept)+n], left-n
		sum.add(buf[len(kept):], err == io.EOF || err == io.ErrUnexpectedEOF)
		if err != nil && err != io.EOF && err != io.ErrUnexpectedEOF {
			wg.Wait()
			return false, err
		}
		at, defs, ok := 0, shared, false
		if err == nil {
			at, defs, ok = cutRows(buf, shared)
		}
		if sighted && next == head {
			every = restHidden(buf)
		}
		if !ok {
			if err == nil && sighted { // the looks are read from it as well
				rest, restErr := io.ReadAll(io.LimitReader(r, int64(restMost)))
				if restErr != nil {
					wg.Wait()
					return false, restErr
				}
				if buf = append(buf, rest...); len(rest) < restMost {
					sum.add(rest, true)
					err = io.EOF
				} else {
					over = true
				}
			}
			inRowsTurn(func() {
				if err != nil {
					if read(next, scannerOf(buf)) == nil && sighted {
						next.sight = readSight(buf, next == head, next.base, every, true)
						if tell != nil && next.sight.err == nil {
							now := *next.sh
							next.cells, next.to = &now, grid.MaxRows // no row comes after
							tell.read(len(pieces)-1, next)
						}
					}
				} else {
					a := readAhead(r)
					defer a.Close()
					read(next, &scanner{r: io.MultiReader(bytes.NewReader(buf), a)})
				}
			})
			break
		}
		rd, b, n := next, buf[:at], len(pieces)-1
		kept, shared = buf[at:], defs
		first, _ := tagAttr(kept[:bytes.IndexByte(kept, '>')], "r")
		row := atoi(first)
		rd.next = row
		rowsTurn <- struct{}{}
		wg.Go("a piece of a sheet", func() {
			if read(rd, scannerOf(b)) != nil || !sighted {
				return
			}
			rd.sight = readSight(b, rd == head, rd.base, every, false)
			if tell != nil && rd.sight.err == nil && rd.base+rd.sh.Rows() < row {
				now := *rd.sh // the first goes on to take the others
				rd.cells, rd.to = &now, row-1
				tell.read(n, rd)
			}
		}, func() { <-rowsTurn })
		if row > last {
			break
		}
		next = &rowsRead{sh: grid.NewSheet(sh.Name), lay: &layout{spills: map[[2]int]grid.Range{}, looks: lay.looks.empty()}, base: row - 1, last: last, shared: maps.Clone(shared)}
		pieces = append(pieces, next)
	}
	wg.Wait()
	end := 0 // the last row of the pieces before
	for _, rd := range pieces {
		if rd.lay.looks != nil && rd.err == nil {
			if rd.base < end { // it goes back to rows before it
				rd.err = errRowOrder
			}
			end = max(end, rd.base+len(rd.lay.looks.rows))
		}
		if rd.err == errRowOrder || rd.err == errOdd || rd.err != nil && len(pieces) > 1 {
			if rd.err == errRowOrder && tell.given() {
				return false, errOrderEarly
			}
			// Read as it stands, and what is wrong with it is said as ever. The
			// styles are left to readStyles where the rows are out of order.
			looks := lay.looks.empty()
			for {
				var one *rowsRead
				var sight *sightPart
				if sighted && p.size(name) <= restMost {
					sight = p.sightPart(name)
				}
				err := p.readPart(name, func(s *scanner) error {
					*sh, *lay = was, wasLay
					lay.sight = sight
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
	if over {
		lay.sight = nil
	} else if sighted && head.err == nil {
		lay.sight = &sightPart{}
		for _, rd := range pieces {
			lay.sight.take(rd.sight)
		}
		lay.sight.close()
	}
	for _, rd := range pieces[1:] {
		head.pending = head.pending || rd.pending
		sh.Take(rd.sh, rd.base)
		lay.take(rd.lay)
		lay.looks.take(rd.lay.looks, rd.base)
	}
	return head.pending, head.err
}

// oddlySpelled tells whether a sheet's part that encoding/xml had to read is spelled as
// what edits its text does not expect. After its rows that is at home with more than
// the scanner is, as comments, but not with values in single quotes, or a blank beside their =.
func (p *pkg) oddlySpelled(name string) bool {
	if p.size(name) > restMost {
		return true
	}
	b, err := p.readSized(name)
	if err != nil {
		return true
	}
	end := bytes.Index(b, []byte("</sheetData>"))
	if end < 0 {
		end = bytes.Index(b, []byte("<sheetData/>"))
	}
	return end < 0 || !asExcel(b[:end]) || oddValue.Match(b[end:])
}

// oddValue is a value in single quotes, or with a blank beside its =.
var oddValue = regexp.MustCompile(`\s[\w:.-]+(?:='|\s+=\s*["']|=\s+["'])`)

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
		if end = bytes.IndexByte(b[at:], '>'); end < 0 { // as is this one: it is broken
			return 0, nil, false
		}
	}
	// A piece after the first has a positive base. A second row 1
	// must be read with what came before, not as another first piece.
	if n, has := tagAttr(b[at:at+end], "r"); !has || atoi(n) <= 1 {
		return 0, nil, false
	}
	shared = before
	own := false // shared is no longer that of the pieces before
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
		cell := bytes.LastIndex(b[:tag], []byte("<c"))
		if stop < 0 || cell < 0 || !bytes.HasPrefix(b[cell:], []byte("<c ")) { // one that does not say where it is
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
			if !own {
				shared, own = maps.Clone(before), true
			}
			shared[f.SI] = sharedFormula{row, col, f.Text}
		}
	}
}

// take adds what was read of the rows that follow.
func (l *layout) take(o *layout) {
	if n := len(l.cells); n > 0 && len(o.cells) > 0 && l.cells[n-1].R1 > o.cells[0].R1 {
		l.jumbled = true
	}
	l.jumbled = l.jumbled || o.jumbled
	l.cells = append(l.cells, o.cells...)
	l.rows = append(l.rows, o.rows...)
	l.links = append(l.links, o.links...)
	maps.Copy(l.spills, o.spills)
	l.conds, l.styled, l.valueMeta = l.conds || o.conds, l.styled || o.styled, l.valueMeta || o.valueMeta
	l.extra = l.extra || o.extra
	if l.extension == "" {
		l.extension = o.extension
	}
	l.unread.take(o.unread, "")
	l.respelled, l.torn = l.respelled || o.respelled, l.torn || o.torn
}
