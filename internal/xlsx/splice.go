package xlsx

import (
	"archive/zip"
	"bytes"
	"cmp"
	"compress/flate"
	"crypto/sha256"
	"errors"
	"hash/crc32"
	"maps"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"sync/atomic"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// The file of an act made without its rows: what the act wrote, around the rows as the
// file before has them. Of those only what is otherwise now is written anew: a cell's
// value, formula, result or look, a row's height, and what hides or groups it. Anything not
// spelled as expected is left to the full way, and so are cells moved in great number: each
// row is then another one.

// madeSince is what the acts since the file told of their versions' rows, beside what those
// hold. One that goes on from a version not written takes over what that one had.
type madeSince struct {
	first  *thinRows             // the rows of the file, as the first act found them
	moves  map[string][]lineMove // by lower-cased sheet, as are dims
	dims   map[string]grid.Range // how far its cells reach, of the sheets written to
	unsure string                // the results the last one does not vouch for
}

// since adds what an act did to what was done before it; nil where the file cannot tell it.
func (r *thinRows) since(did madeSince) *madeSince {
	out := &madeSince{first: r, moves: map[string][]lineMove{}, dims: map[string]grid.Range{}, unsure: did.unsure}
	if was := r.from.since; was != nil {
		if was.unsure != "" {
			r.whole("a result was not sure before the last act")
			return nil
		}
		out.first = was.first
		maps.Copy(out.moves, was.moves)
		maps.Copy(out.dims, was.dims)
	}
	maps.Copy(out.dims, did.dims)
	for k, s := range r.sheets {
		if len(s.moves) > 0 {
			out.moves[k] = slices.Concat(out.moves[k], s.moves)
		}
	}
	return out
}

// splice gives the file of a version acts left without theirs, and the parts it shares with
// the one before (see State.texts).
func (st *State) splice() ([]byte, map[uint32][]byte, error) {
	no := func(why string) ([]byte, map[uint32][]byte, error) {
		st.by.whole(why)
		return nil, nil, errThin
	}
	if st.since == nil {
		return no("how it came from the file is not known")
	}
	first := st.since.first
	data, err := first.from.Data()
	if err != nil {
		return nil, nil, err
	}
	was, _, err := openPkg(data)
	if err != nil {
		return no("the file does not open")
	}
	list, err := allParts(st.rowless)
	if err != nil {
		return nil, nil, err
	}
	now := pkgOf(list)
	_, _, sheets, err := now.workbookParts()
	if err != nil {
		return nil, nil, err
	}
	home := map[string]string{}
	for name, part := range sheets {
		home[strings.ToLower(part)] = name
	}
	valued, err := now.valueParts(false)
	if err != nil {
		return nil, nil, err
	}
	sums := map[string][32]byte{}
	for _, n := range valued {
		sums[strings.ToLower(strings.TrimPrefix(n, "/"))] = [32]byte{}
	}
	texts := now.textsPart()
	if texts != was.textsPart() {
		return no("the texts of its cells are kept elsewhere")
	}
	custom := ""
	wb, lays, err := st.laid()
	if err != nil {
		return nil, nil, err
	}

	known := map[uint32][]byte{}
	parts := make([]splicedPart, len(list))
	var work fault.Group
	for i, zp := range list {
		lower := strings.ToLower(zp.name)
		s := &parts[i]
		s.name, s.data = zp.name, zp.data
		if lower == "docprops/custom.xml" {
			custom = lower
			continue // with the stamp, which the others tell
		}
		zf := was.files[lower]
		_, valued := sums[lower]
		var old []byte
		if zf != nil {
			if old, err = was.readSized(zf.Name); err != nil {
				return nil, nil, err
			}
		}
		if name, ok := home[lower]; ok {
			if zf == nil {
				return no("a sheet is new")
			}
			before, looks, from := first.was.Sheet(name), first.looks[strings.ToLower(name)], old
			if moves := st.since.moves[strings.ToLower(name)]; len(moves) > 0 {
				before, looks = withLines(st.by, before, looks, moves)
				if from, ok = linesMoved(old, moves); !ok {
					return no("the rows are not spelled as Excel spells them")
				}
			}
			patches, ok := rowPatches(before, wb.Sheet(name), looks, lays[name].looks)
			if !ok {
				return no("a cell holds what only the file's own rows tell how to write")
			}
			b, ok := aroundRows(from, zp.data, patches, st.since.dims[strings.ToLower(name)], len(lays[name].looks.flat().rows))
			if !ok {
				return no("the rows are not spelled as Excel spells them")
			}
			s.data = b
		} else if lower == texts && texts != "" {
			if zf == nil {
				return no("the texts of its cells are missing")
			}
			s.data = old
		}
		if zf != nil && zf.Name == zp.name && bytes.Equal(s.data, old) {
			s.raw = zf
		}
		work.Go("packing a part", func() {
			if valued {
				s.sum = sha256.Sum256(s.data)
			}
		})
		if s.raw == nil {
			s.pack(&work)
			if zf != nil && len(s.data) > 1<<20 {
				known[zf.CRC32], known[crc32.ChecksumIEEE(s.data)] = old, s.data
			}
		}
	}
	work.Wait()
	for i := range parts {
		if lower := strings.ToLower(parts[i].name); lower != custom {
			if _, ok := sums[lower]; ok {
				sums[lower] = parts[i].sum
			}
		}
	}
	for i := range parts {
		if s := &parts[i]; custom != "" && strings.ToLower(s.name) == custom {
			s.data = setStamp(s.data, fingerprintSums(sums), st.since.unsure)
			s.pack(&work)
			work.Wait()
		}
	}
	var out bytes.Buffer
	size := 1 << 10
	for i := range parts {
		size += len(parts[i].packed) + 300
		if zf := parts[i].raw; zf != nil {
			size += int(zf.CompressedSize64)
		}
	}
	out.Grow(size)
	zw := zip.NewWriter(&out)
	for i := range parts {
		s := &parts[i]
		if s.raw != nil {
			if err := copyRaw(zw, s.raw); err != nil {
				return nil, nil, err
			}
			continue
		}
		w, err := createRaw(zw, &zip.FileHeader{Name: s.name, Method: zip.Deflate, CRC32: s.crc,
			CompressedSize64: uint64(len(s.packed)), UncompressedSize64: uint64(len(s.data))})
		if err != nil {
			return nil, nil, err
		}
		if _, err := w.Write(s.packed); err != nil {
			return nil, nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, nil, err
	}
	return out.Bytes(), known, nil
}

type splicedPart struct {
	name   string
	raw    *zip.File // it is that part of the file before
	data   []byte
	packed []byte
	crc    uint32
	sum    [32]byte
}

// packSize is how much of a part is packed at a time, each beside the others. It is not
// a matter of the machine: the file is the same on all.
const packSize = 2 << 20

// pack deflates the part. The pieces of a large one follow each other in one stream, each
// knowing the end of the one before.
func (s *splicedPart) pack(work *fault.Group) {
	pieces := make([][]byte, max(1, (len(s.data)+packSize-1)/packSize))
	work.Go("packing a part", func() {
		s.crc = crc32.ChecksumIEEE(s.data)
		sideBySideIn(len(pieces), 1, func(from, to int) {
			for i := from; i < to; i++ {
				at := i * packSize
				var out bytes.Buffer
				w, err := flate.NewWriterDict(&out, levelStream, s.data[max(0, at-32<<10):at])
				if err == nil {
					_, err = w.Write(s.data[at:min(at+packSize, len(s.data))])
				}
				if err == nil && i == len(pieces)-1 {
					err = w.Close()
				} else if err == nil {
					err = w.Flush()
				}
				if err != nil {
					panic(err) // a buffer takes all there is
				}
				pieces[i] = out.Bytes()
			}
		})
		s.packed = slices.Concat(pieces...)
	})
}

// rowPatch is what a row has otherwise now.
type rowPatch struct {
	row       int
	was, now  lineLook
	old, line lineState
	// had and has are the cells, where one of them holds something else now; whole, where
	// no formula of the sheet is part of a group filled down any more.
	had, has []grid.Cell
	whole    bool
}

// rowPatches are the rows that are otherwise in now than in was, in order; ok is false
// where a cell holds something now that is left to the full way.
func rowPatches(was, now *grid.Sheet, before, after *sheetLooks) (out []rowPatch, ok bool) {
	rows := max(was.Rows(), now.Rows())
	other := make([]bool, rows)
	var no, shared atomic.Bool
	sideBySideIn(rows, 2048, func(from, to int) {
		for i := from; i < to; i++ {
			for _, c := range now.Row(i + 1) {
				if c.Shared {
					shared.Store(true)
					break
				}
			}
			if now.SharesRow(was, i+1) {
				continue
			}
			a, b := was.Row(i+1), now.Row(i+1)
			for c := range max(len(a), len(b)) {
				x, y := cellIn(a, c), cellIn(b, c)
				if sameContent(x, y) {
					continue
				}
				if other[i] = true; !writable(x, y) {
					no.Store(true)
				}
			}
		}
	})
	if no.Load() {
		return nil, false
	}
	look := func(l []lineLook, row int) lineLook {
		if row <= len(l) {
			return l[row-1]
		}
		return lineLook{style: -1}
	}
	var a, b []lineLook
	if before != nil {
		a = before.flat().rows
	}
	if after != nil {
		b = after.flat().rows
	}
	old, line := statesOf(was), statesOf(now)
	state := func(l []lineState, row int) lineState {
		if row <= len(l) {
			return l[row-1]
		}
		return lineState{}
	}
	for row := 1; row <= max(len(a), len(b), len(old), len(line), rows); row++ {
		p := rowPatch{row, look(a, row), look(b, row), state(old, row), state(line, row), nil, nil, !shared.Load()}
		if row <= rows && other[row-1] {
			p.had, p.has = was.Row(row), now.Row(row)
		}
		if p.changed() || p.was.style != p.now.style || p.was.height != p.now.height || p.old != p.line || !sameCellLooks(p.was.cells, p.now.cells) {
			out = append(out, p)
		}
	}
	return out, true
}

// sameCellLooks compares the styles of a row's cells. A cell that is there and has none is
// not one that is not: that shows the look of its row or column.
func sameCellLooks(a, b []int32) bool {
	if len(a) == len(b) && (len(a) == 0 || &a[0] == &b[0]) {
		return true
	}
	for i := range max(len(a), len(b)) {
		if styleIn(a, i) != styleIn(b, i) {
			return false
		}
	}
	return true
}

// styleIn is the style of a cell, by its column from 0: -1 where there is no cell.
func styleIn(cells []int32, i int) int32 {
	if i < len(cells) {
		return cells[i]
	}
	return -1
}

// statesOf is what hides and groups the rows of a sheet, by row from 1.
func statesOf(s *grid.Sheet) []lineState {
	n := 0
	if h := s.HiddenRows; len(h) > 0 {
		n = h[len(h)-1].To
	}
	for _, l := range s.Outline.Rows {
		n = max(n, l.To)
	}
	for _, row := range s.Outline.FoldedRows {
		n = max(n, row)
	}
	out := make([]lineState, n)
	for _, h := range s.HiddenRows {
		for row := h.From; row <= h.To; row++ {
			out[row-1].hidden = true
		}
	}
	for _, h := range s.FlatRows { // of no height, which is not to be hidden
		for row := h.From; row <= min(h.To, n); row++ {
			out[row-1].hidden = false
		}
	}
	for _, l := range s.Outline.Rows {
		for row := l.From; row <= l.To; row++ {
			out[row-1].level = l.Level
		}
	}
	for _, row := range s.Outline.FoldedRows {
		out[row-1].folded = true
	}
	return out
}

// sheetEnds are the parts of a sheet's XML before, in and after its rows.
func sheetEnds(b []byte) (head, rows, tail []byte, ok bool) {
	from := bytes.Index(b, []byte("<sheetData"))
	if from < 0 {
		return nil, nil, nil, false
	}
	end := bytes.IndexByte(b[from:], '>')
	if end < 0 {
		return nil, nil, nil, false
	}
	at := from + end + 1
	if b[at-2] == '/' {
		return b[:from], nil, b[at:], true
	}
	to := bytes.LastIndex(b, []byte("</sheetData>"))
	if to < at {
		return nil, nil, nil, false
	}
	return b[:from], b[at:to], b[to+len("</sheetData>"):], true
}

// aroundRows is a sheet's part with what stands around the rows as in now, which has none,
// and the rows as in was but for the patches.
func aroundRows(was, now []byte, patches []rowPatch, dim grid.Range, last int) ([]byte, bool) {
	oldHead, rows, oldTail, ok := sheetEnds(was)
	if !ok {
		return nil, false
	}
	head, _, tail, ok := sheetEnds(now)
	if !ok {
		return nil, false
	}
	// A patch can remove the last cell of a row. Trim after applying
	// it, so reopening this version sees the same last row as memory.
	all := len(rows)
	if rows, ok = patchedRows(rows, patches); !ok {
		return nil, false
	}
	rows = withoutBare(rows, last)
	if len(patches) == 0 && len(rows) == all && bytes.Equal(head, oldHead) && bytes.Equal(tail, oldTail) {
		return was, true
	}
	if !sameSpaces(oldHead, head) {
		return nil, false
	}
	// An act that had no rows to tell it by may have written another.
	if dim != (grid.Range{}) {
		head = dimensionEl.ReplaceAllLiteral(head, []byte(`<dimension ref="`+dim.String()+`"`))
	} else if was := dimensionEl.Find(oldHead); was != nil {
		head = dimensionEl.ReplaceAllLiteral(head, was)
	}
	return slices.Concat(head, []byte("<sheetData>"), rows, []byte("</sheetData>"), tail), true
}

// withoutBare leaves out the rows at the end, after last, that say nothing.
func withoutBare(rows []byte, last int) []byte {
	for {
		i := bytes.LastIndex(rows, []byte("<row "))
		if i < 0 {
			return rows
		}
		row, end, ok := rowTagAt(rows[i:])
		if rest := string(rows[i+end:]); !ok || row <= last || rest != "</row>" && (rest != "" || rows[i+end-2] != '/') {
			return rows
		}
		if says := bytes.Count(rows[i:i+end], []byte{'='}); says > 1 { // hidden, say
			if _, _, spans := attrSpan(rows[i:i+end], "spans"); says > 2 || !spans {
				return rows
			}
		}
		rows = rows[:i]
	}
}

// withLines is a sheet with whole rows and columns put in and taken out, and nothing else
// done.
func withLines(by *Thin, sh *grid.Sheet, looks *sheetLooks, moves []lineMove) (*grid.Sheet, *sheetLooks) {
	s := newThinSheet(by, sh, looks)
	for _, m := range moves {
		switch {
		case m.cols && m.n > 0:
			s.putCols(m.at, m.n)
		case m.cols:
			s.takeCols(m.at, m.at-m.n-1)
		case m.n > 0:
			s.putRows(m.at, m.n)
		default:
			s.takeRows(m.at, m.at-m.n-1)
		}
	}
	return s.sh, &sheetLooks{rows: s.looks}
}

// lineTo is where a row or column goes; 0 for one that is gone.
func lineTo(line int, moves []lineMove, cols bool) int {
	for _, m := range moves {
		switch {
		case m.cols != cols || line < m.at:
		case m.n < 0 && line < m.at-m.n:
			return 0
		default:
			line += m.n
		}
	}
	return line
}

// linesMoved is a sheet's part with its rows and cells where such moves take them. What
// their formulas say is left as it was.
func linesMoved(b []byte, moves []lineMove) ([]byte, bool) {
	head, rows, tail, ok := sheetEnds(b)
	if !ok || bytes.Contains(rows, []byte("<!")) {
		return nil, false
	}
	names := make([]string, grid.MaxCols) // where a column goes, from 0; "" for one that is gone
	for i := range names {
		if to := lineTo(i+1, moves, true); to > grid.MaxCols {
			names[i] = "-"
		} else if to > 0 {
			names[i] = grid.ColName(to)
		}
	}
	const piece = 1 << 20
	var pieces [][]byte
	for len(rows) > 0 {
		to := len(rows)
		if piece < to {
			if i := bytes.Index(rows[piece:], []byte("<row ")); i >= 0 {
				to = piece + i
			}
		}
		pieces, rows = append(pieces, rows[:to]), rows[to:]
	}
	var no atomic.Bool
	sideBySideIn(len(pieces), 1, func(from, to int) {
		for i := from; i < to; i++ {
			var ok bool
			if pieces[i], ok = cellsMoved(pieces[i], names, moves); !ok {
				no.Store(true)
			}
		}
	})
	if no.Load() {
		return nil, false
	}
	out := make([][]byte, 0, len(pieces)+4)
	out = append(append(out, head, []byte("<sheetData>")), pieces...)
	return slices.Concat(append(out, []byte("</sheetData>"), tail)...), true
}

func cellsMoved(b []byte, names []string, moves []lineMove) ([]byte, bool) {
	out := make([]byte, 0, len(b)+len(b)/32)
	done, row, to := 0, 0, 0 // what is in out, the row met last and where it goes
	for at := 0; ; {
		i := bytes.IndexByte(b[at:], '<')
		if i < 0 {
			return append(out, b[done:]...), true
		}
		i += at
		at = i + 1
		isRow := bytes.HasPrefix(b[i:], []byte("<row"))
		if !isRow && !(b[i+1] == 'c' && cellBegins(b[i:])) {
			continue
		}
		if isRow {
			n, end, ok := rowTagAt(b[i:])
			if !ok {
				return nil, false
			}
			end += i
			if row, to, at = n, lineTo(n, moves, false), end; to > grid.MaxRows {
				return nil, false
			}
			out = append(out, b[done:i]...)
			if to == 0 {
				if done = end; b[end-2] != '/' {
					n := bytes.Index(b[end:], []byte("</row>"))
					if n < 0 {
						return nil, false
					}
					done = end + n + len("</row>")
				}
				at = done
				continue
			}
			tag := b[i:end]
			if from, to, ok := attrSpan(tag, "spans"); ok { // it says how far the cells reach, and need not be there
				tag = slices.Concat(tag[:from], tag[to:])
			}
			from, till, _ := attrSpan(tag, "r")
			out = append(append(out, tag[:from]...), ` r="`...)
			out = append(append(strconv.AppendInt(out, int64(to), 10), '"'), tag[till:]...)
			done = end
			continue
		}
		end := bytes.IndexByte(b[i:], '>')
		if end < 0 {
			return nil, false
		}
		end += i + 1
		at = end
		from, till, ok := attrSpan(b[i:end], "r")
		if !ok {
			return nil, false
		}
		n, col, ok := grid.ParseCell(string(b[i+from+len(` r="`) : i+till-1]))
		if !ok || n != row || names[col-1] == "-" {
			return nil, false
		}
		out = append(out, b[done:i]...)
		if name := names[col-1]; name != "" {
			out = append(append(append(out, b[i:i+from]...), ` r="`...), name...)
			out = append(strconv.AppendInt(out, int64(to), 10), '"')
			done = i + till
			continue
		}
		if done = end; b[end-2] != '/' {
			n := bytes.Index(b[end:], []byte("</c>"))
			if n < 0 {
				return nil, false
			}
			done = end + n + len("</c>")
		}
		at = done
	}
}

// sameSpaces tells whether what rows may be spelled with is declared in now as in was.
func sameSpaces(was, now []byte) bool {
	root := func(b []byte) []byte {
		i := bytes.Index(b, []byte("<worksheet"))
		if i < 0 {
			return nil
		}
		return b[i : i+bytes.IndexByte(b[i:], '>')+1]
	}
	a, b := root(was), root(now)
	if a == nil || b == nil {
		return false
	}
	for _, m := range nameSpace.FindAll(a, -1) {
		if !bytes.Contains(b, m) {
			return false
		}
	}
	return true
}

// patchedRows is a sheet's rows with the patches laid over them.
func patchedRows(rows []byte, patches []rowPatch) ([]byte, bool) {
	if len(patches) == 0 {
		return rows, true
	}
	const piece = 1 << 20
	type part struct {
		b       []byte
		patches []rowPatch
		out     []byte
		ok      bool
	}
	var parts []part
	for from := 0; from < len(rows) || len(parts) == 0; {
		to := len(rows)
		if from+piece < to {
			if i := bytes.Index(rows[from+piece:], []byte("<row ")); i >= 0 {
				to = from + piece + i
			}
		}
		p := part{b: rows[from:to]}
		if to == len(rows) {
			p.patches, patches = patches, nil
		} else {
			next, _, ok := rowTagAt(rows[to:])
			if !ok {
				return nil, false
			}
			n, _ := slices.BinarySearchFunc(patches, next, func(p rowPatch, row int) int { return cmp.Compare(p.row, row) })
			p.patches, patches = patches[:n], patches[n:]
		}
		parts = append(parts, p)
		from = to
	}
	sideBySideIn(len(parts), 1, func(from, to int) {
		for i := from; i < to; i++ {
			parts[i].out, parts[i].ok = patchRows(parts[i].b, parts[i].patches)
		}
	})
	size := 0
	for _, p := range parts {
		if !p.ok {
			return nil, false
		}
		size += len(p.out)
	}
	out := make([]byte, 0, size)
	for _, p := range parts {
		out = append(out, p.out...)
	}
	return out, true
}

// rowTagAt is the row whose tag b begins with, and where the tag ends.
func rowTagAt(b []byte) (row, end int, ok bool) {
	end = bytes.IndexByte(b, '>') + 1
	if end == 0 {
		return 0, 0, false
	}
	v, ok := plainAttr(b[:end], "r")
	if !ok {
		return 0, 0, false
	}
	row, err := strconv.Atoi(string(v))
	return row, end, err == nil && row > 0
}

// plainAttr gives an attribute of a tag spelled as Excel spells it.
func plainAttr(tag []byte, name string) ([]byte, bool) {
	from, to, ok := attrSpan(tag, name)
	if !ok {
		return nil, false
	}
	return tag[from+len(name)+3 : to-1], true
}

// attrSpan is where an attribute stands, with the blank before it.
func attrSpan(tag []byte, name string) (from, to int, ok bool) {
	for at := 0; ; {
		i := bytes.Index(tag[at:], []byte(name))
		if i < 0 {
			return 0, 0, false
		}
		i += at
		n := i + len(name)
		if tag[i-1] == ' ' && n+1 < len(tag) && tag[n] == '=' && tag[n+1] == '"' {
			end := bytes.IndexByte(tag[n+2:], '"')
			if end < 0 {
				return 0, 0, false
			}
			return i - 1, n + 2 + end + 1, true
		}
		at = n
	}
}

func patchRows(b []byte, patches []rowPatch) ([]byte, bool) {
	if len(patches) == 0 {
		return b, true
	}
	if bytes.Contains(b, []byte("<!")) { // a comment, or text that need not be escaped
		return nil, false
	}
	out := make([]byte, 0, len(b)+len(b)/4+100*len(patches))
	done, last := 0, 0 // what is in out, and the last row met
	at := 0
	for _, p := range patches {
		for {
			i := bytes.Index(b[at:], []byte("<row"))
			if i < 0 {
				out = append(out, b[done:]...)
				done, at = len(b), len(b)
				var ok bool
				if out, ok = p.made(out); !ok {
					return nil, false
				}
				break
			}
			i += at
			row, end, ok := rowTagAt(b[i:])
			if !ok || row <= last {
				return nil, false
			}
			if row > p.row {
				out = append(out, b[done:i]...)
				done, at = i, i
				if out, ok = p.made(out); !ok {
					return nil, false
				}
				break
			}
			last, end = row, i+end
			if row < p.row {
				at = end
				continue
			}
			to, inner := end, []byte(nil)
			closed := b[end-2] == '/'
			if !closed {
				n := bytes.Index(b[end:], []byte("</row>"))
				if n < 0 {
					return nil, false
				}
				inner, to = b[end:end+n], end+n+len("</row>")
			}
			out = append(out, b[done:i]...)
			if out, ok = p.lay(out, b[i:end], inner, closed); !ok {
				return nil, false
			}
			done, at = to, to
			break
		}
	}
	return append(out, b[done:]...), true
}

// put writes a cell that is not in the file, if there is to be one.
func (p *rowPatch) put(out []byte, i int) ([]byte, bool) {
	if p.changed() && !sameContent(cellIn(p.had, i), cellIn(p.has, i)) {
		return p.value(out, nil, i)
	}
	if styleIn(p.was.cells, i) >= 0 {
		return nil, false // not the cells the version was read from
	}
	return p.newCell(out, i), true
}

// made writes a row there was not.
func (p *rowPatch) made(out []byte) ([]byte, bool) {
	n := len(out)
	out = append(out, `<row r="`...)
	out = strconv.AppendInt(out, int64(p.row), 10)
	out = append(out, '"')
	bare := len(out)
	out = p.attrs(out)
	said := len(out) > bare
	out = append(out, '>')
	cells := len(out)
	for i := range p.wide() {
		var ok bool
		if out, ok = p.put(out, i); !ok {
			return nil, false
		}
	}
	if len(out) == cells {
		if !said {
			return out[:n], true
		}
		return append(out[:cells-1], "/>"...), true
	}
	return append(out, "</row>"...), true
}

// attrs writes what the row says of itself that it did not say before.
func (p *rowPatch) attrs(out []byte) []byte {
	if p.was.style != p.now.style && p.now.style >= 0 {
		out = append(out, ` s="`...)
		out = strconv.AppendInt(out, int64(p.now.style), 10)
		out = append(out, `" customFormat="1"`...)
	}
	if p.was.height != p.now.height && p.now.height != "" {
		out = append(out, ` ht="`...)
		out = append(out, p.now.height...)
		out = append(out, `" customHeight="1"`...)
	}
	if !p.old.hidden && p.line.hidden {
		out = append(out, ` hidden="1"`...)
	}
	if p.old.level != p.line.level && p.line.level > 0 {
		out = append(out, ` outlineLevel="`...)
		out = strconv.AppendInt(out, int64(p.line.level), 10)
		out = append(out, '"')
	}
	if !p.old.folded && p.line.folded {
		out = append(out, ` collapsed="1"`...)
	}
	return out
}

// wide is how far the row reaches, in columns.
func (p *rowPatch) wide() int {
	n := len(p.now.cells)
	if p.changed() {
		n = max(n, len(p.has))
	}
	return n
}

// changed tells whether a cell of the row holds something else.
func (p *rowPatch) changed() bool { return p.had != nil || p.has != nil }

func cellIn(cells []grid.Cell, i int) *grid.Cell {
	if i < len(cells) {
		return &cells[i]
	}
	return &grid.Cell{}
}

// sameContent compares what two cells hold.
func sameContent(a, b *grid.Cell) bool {
	x, y := *a, *b
	x.Fmt, y.Fmt, x.Computed, y.Computed = 0, 0, false, false
	return x == y
}

// writable tells whether b can be written where a stood.
func writable(a, b *grid.Cell) bool {
	switch {
	case a.Kind == grid.Picture || b.Kind == grid.Picture:
		return false // keep the workbook's vm with the pixel data, through the full editor
	case a.Pending && a.Formula == "":
		return false // a day that is none, say
	case b.Formula != "":
		return !b.Unprefixed && (!b.Shared || a.Shared && a.Formula == b.Formula)
	case b.Pending || b.Shared:
		return false
	}
	return b.Kind != grid.Error || classicErrors[b.Text]
}

// value writes a cell that holds something else now: was is the cell in the file, nil
// where there is none.
func (p *rowPatch) value(out, was []byte, i int) ([]byte, bool) {
	a, b := cellIn(p.had, i), cellIn(p.has, i)
	if len(was) > 0 {
		head := was[:bytes.IndexByte(was, '>')+1]
		if _, _, ok := attrSpan(head, "vm"); ok {
			return nil, false // metadata of the value it had
		}
		if _, _, ok := attrSpan(head, "cm"); ok {
			return nil, false
		}
		if b.Formula != "" && a.Formula == b.Formula && a.Shared == b.Shared { // its result alone
			cell, _ := storeResult(append(cellStyled(nil, head, styleIn(p.now.cells, i)), was[len(head):]...), storedOf(b))
			return append(out, cell...), true
		}
		if f := formulaEl.Find(was); f != nil {
			tag := f[:bytes.IndexByte(f, '>')+1]
			if _, _, ok := attrSpan(tag, "ref"); ok && !(p.whole && a.Shared) {
				return nil, false // others are filled down from it
			}
		}
	} else if !a.IsEmpty() {
		return nil, false // not the cells the version was read from
	}
	if b.IsEmpty() {
		return p.newCell(out, i), true
	}
	out = p.begin(out, i)
	if b.Kind == grid.Text && b.Formula == "" {
		out = append(out, ` t="inlineStr"><is><t`...)
		if strings.TrimSpace(b.Text) != b.Text {
			out = append(out, ` xml:space="preserve"`...)
		}
		out = append(out, '>')
		out = append(out, escapeOOXML(b.Text)...)
		return append(out, "</t></is></c>"...), true
	}
	v := storedOf(b)
	switch v.Kind {
	case grid.Text:
		out = append(out, ` t="str"`...)
	case grid.Bool:
		out = append(out, ` t="b"`...)
	case grid.Error:
		out = append(out, ` t="e"`...)
	}
	out = append(out, '>')
	if b.Formula != "" {
		out = append(out, "<f>"...)
		out = append(out, xmlEscape(formula.ToFile(b.Formula))...)
		out = append(out, "</f>"...)
	}
	switch v.Kind {
	case grid.Number:
		out = append(out, "<v>"...)
		out = strconv.AppendFloat(out, v.Num, 'g', -1, 64)
		out = append(out, "</v>"...)
	case grid.Bool:
		out = append(out, "<v>"...)
		out = append(out, map[bool]byte{true: '1', false: '0'}[v.Bool])
		out = append(out, "</v>"...)
	case grid.Text:
		out = append(out, "<v>"...)
		out = append(out, escapeOOXML(v.Text)...)
		out = append(out, "</v>"...)
	case grid.Error:
		out = append(out, "<v>"...)
		out = append(out, xmlEscape(v.Text)...)
		out = append(out, "</v>"...)
	}
	return append(out, "</c>"...), true
}

// storedOf is what is stored as a cell's value: nothing of a formula whose result is not known.
func storedOf(c *grid.Cell) grid.Cell {
	if c.Pending {
		return grid.Cell{}
	}
	return grid.Cell{Kind: c.Kind, Num: c.Num, Text: c.Text, Bool: c.Bool}
}

// newCell writes a cell that has a look and nothing else.
func (p *rowPatch) newCell(out []byte, i int) []byte {
	id := styleIn(p.now.cells, i)
	if id < 0 {
		return out
	}
	return append(p.begin(out, i), "/>"...)
}

// begin writes the tag of a cell, but for its end.
func (p *rowPatch) begin(out []byte, i int) []byte {
	out = append(out, `<c r="`...)
	out = append(out, grid.ColName(i+1)...)
	out = strconv.AppendInt(out, int64(p.row), 10)
	if id := styleIn(p.now.cells, i); id > 0 {
		out = append(out, `" s="`...)
		out = strconv.AppendInt(out, int64(id), 10)
	}
	return append(out, '"')
}

// lay writes a row there was with what changed of it: tag is its tag, and inner its cells.
func (p *rowPatch) lay(out, tag, inner []byte, closed bool) ([]byte, bool) {
	var gone []string
	if p.was.style != p.now.style {
		gone = append(gone, "s", "customFormat")
	}
	if p.was.height != p.now.height {
		gone = append(gone, "ht", "customHeight")
	}
	if p.old.hidden != p.line.hidden {
		gone = append(gone, "hidden")
	}
	if p.old.level != p.line.level {
		gone = append(gone, "outlineLevel")
	}
	if p.old.folded != p.line.folded {
		gone = append(gone, "collapsed")
	}
	if p.changed() || !sameCellLooks(p.was.cells, p.now.cells) {
		gone = append(gone, "spans") // it says how far the cells reach, and need not be there
	}
	tag = slices.Clone(bytes.TrimRight(tag[:len(tag)-1], "/ "))
	for _, name := range gone {
		if from, to, ok := attrSpan(append(tag, '>'), name); ok {
			tag = slices.Delete(tag, from, to)
		}
	}
	out = append(out, tag...)
	out = p.attrs(out)
	open := len(out)
	out = append(out, '>')
	inside := len(out)
	next := 0 // the column to go on with, from 0
	for at := 0; ; {
		i := bytes.Index(inner[at:], []byte("<c"))
		for i >= 0 && !cellBegins(inner[at+i:]) {
			n := bytes.Index(inner[at+i+2:], []byte("<c"))
			if n < 0 {
				i = -1
				break
			}
			i += 2 + n
		}
		if i < 0 {
			for ; next < p.wide(); next++ {
				var ok bool
				if out, ok = p.put(out, next); !ok {
					return nil, false
				}
			}
			out = append(out, inner[at:]...)
			break
		}
		out = append(out, inner[at:at+i]...)
		at += i
		end := bytes.IndexByte(inner[at:], '>') + 1
		if end == 0 {
			return nil, false
		}
		tag := inner[at : at+end]
		ref, ok := plainAttr(tag, "r")
		if !ok {
			return nil, false
		}
		row, col, ok := grid.ParseCell(string(ref))
		if !ok || row != p.row || col <= next {
			return nil, false
		}
		for ; next < col-1; next++ {
			if out, ok = p.put(out, next); !ok {
				return nil, false
			}
		}
		next = col
		to := end
		empty := tag[len(tag)-2] == '/'
		if !empty {
			n := bytes.Index(inner[at+end:], []byte("</c>"))
			if n < 0 {
				return nil, false
			}
			to, empty = end+n+len("</c>"), n == 0
		}
		if p.changed() && !sameContent(cellIn(p.had, col-1), cellIn(p.has, col-1)) {
			if out, ok = p.value(out, inner[at:at+to], col-1); !ok {
				return nil, false
			}
		} else if id := styleIn(p.now.cells, col-1); id == styleIn(p.was.cells, col-1) {
			out = append(out, inner[at:at+to]...)
		} else if id >= 0 || !empty {
			out = cellStyled(out, tag, id)
			out = append(out, inner[at+end:at+to]...)
		}
		at += to
	}
	if closed && len(out) == inside {
		return append(out[:open], "/>"...), true
	}
	return append(out, "</row>"...), true
}

func cellBegins(b []byte) bool { return len(b) > 2 && (b[2] == ' ' || b[2] == '>' || b[2] == '/') }

// cellStyled writes a cell's tag with a style, 0 for none.
func cellStyled(out, tag []byte, id int32) []byte {
	from, to, ok := attrSpan(tag, "s")
	if !ok {
		_, from, _ = attrSpan(tag, "r")
		to = from
	}
	out = append(out, tag[:from]...)
	if id > 0 {
		out = append(out, ` s="`...)
		out = strconv.AppendInt(out, int64(id), 10)
		out = append(out, '"')
	}
	return append(out, tag[to:]...)
}

var nameSpace = regexp.MustCompile(`xmlns(?::\w+)?="[^"]*"`)

// OnDisk has a command read and write a workbook on the disk as one held in memory, and
// without its rows where it can; the file is written by Commit. What it gives tells, when
// the command is done, whether it could not: nothing was written then, and it is to be
// run again as ever. A batch goes from version to version without a file, until Settle.
//
// again is what an earlier run of the same batch gave, once Again said that it may be run
// so once more.
func OnDisk(path string, batch bool, again *Thin) (*Batch, *Thin, error) {
	if held(path) != nil {
		return nil, nil, errors.New("the file is held already")
	}
	b, err := StartBatch(path)
	if err != nil {
		return nil, nil, err
	}
	if b.state == nil {
		b.End()
		return nil, nil, errors.New("there is no such file")
	}
	by := b.Thinly(again)
	b.WithFiles(batch)
	return b, by, nil
}

// WithFiles has an act that leaves out the rows give its file at once (see splice); a
// batch only when it is done.
func (b *Batch) WithFiles(batch bool) {
	batchMu.Lock()
	defer batchMu.Unlock()
	b.files, b.many, b.thin.file = !batch, batch, true
	b.lines = b.thin
}

// AsBatch tells that the commands stand for a batch of the command line (see Thin).
func (b *Batch) AsBatch() {
	batchMu.Lock()
	defer batchMu.Unlock()
	b.thin.batch = true
}

// Line tells that a batch written to a file comes to a line of it, and whether the command
// needs the rows of the sheets. Then what the lines before it did is written first, and it
// works on that file as it would alone; the next one leaves the rows out again. So a line
// costs in a batch what it costs by itself, whatever stands around it.
func (b *Batch) Line(args []string, rows bool) error {
	out := b
	for out.outer != nil {
		out = out.outer
	}
	by := out.lines
	if by == nil || !out.many {
		return nil
	}
	by.mu.Lock()
	by.line, rows = args, rows || by.rows[args[0]]
	by.mu.Unlock()
	if !rows {
		if b.thin != by {
			by.mu.Lock()
			by.open = false
			by.mu.Unlock()
			b.setThin(by)
		}
		return nil
	}
	if err := b.Settle(); err != nil {
		return err
	}
	b.setThin(&Thin{file: true, why: "the command needs the rows"})
	return nil
}

// NeedsRows tells of a batch without the rows that its last line needed them: what it did
// is thrown away, so the rest need not be run.
func (b *Batch) NeedsRows() bool {
	for b.outer != nil {
		b = b.outer
	}
	return b.lines.Why() != ""
}

func (b *Batch) setThin(by *Thin) {
	batchMu.Lock()
	defer batchMu.Unlock()
	b.thin = by
}

// Settle writes the file of what the commands left, where they did without its rows. It is
// for a batch that is done: the next command would have the file read.
func (b *Batch) Settle() error {
	st := b.state
	if st == nil || st.rowless == nil || st.since == nil {
		return nil
	}
	data, texts, err := st.splice()
	if err != nil {
		return err
	}
	now := NewState(data).LateAs(st)
	now.texts = texts
	batchMu.Lock() // stateOf looks through all batches
	b.state = now
	batchMu.Unlock()
	return nil
}
