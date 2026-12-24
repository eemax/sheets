package xlsx

import (
	"archive/zip"
	"bytes"
	"cmp"
	"compress/flate"
	"crypto/sha256"
	"errors"
	"hash/crc32"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// The file of an act made without its rows, where the act changed no cell's value: what
// the act wrote, around the rows as the file before has them. Of those only the looks,
// the heights and what hides or groups them are written anew, where they are others now.
// Anything not spelled as expected is left to the full way.

// splice gives the file of st, the version the edits left.
func (e *Editor) splice(st *State) ([]byte, map[uint32][]byte, error) {
	r := e.thin
	no := func(why string) ([]byte, map[uint32][]byte, error) {
		r.whole(why)
		return nil, nil, errThin
	}
	data, err := r.from.Data()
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
			patches, same := r.rowPatches(r.was.Sheet(name), wb.Sheet(name), r.looks[strings.ToLower(name)], lays[name].looks)
			if !same {
				return no("the act changed what cells hold")
			}
			b, ok := aroundRows(old, zp.data, patches, e.patches.dimensions[strings.ToLower(name)])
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
			s.data = setStamp(s.data, fingerprintSums(sums), e.patches.unsure)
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
		w, err := zw.CreateRaw(&zip.FileHeader{Name: s.name, Method: zip.Deflate, CRC32: s.crc,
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
	typed     map[int]grid.Cell // values written, by column; nothing else a cell holds is new
}

// rowPatches are the rows that look otherwise in now than in was, in order; same is false
// where a cell holds something else that is not a plain value written into it.
func (r *thinRows) rowPatches(was, now *grid.Sheet, before, after *sheetLooks) (out []rowPatch, same bool) {
	var typed map[int]map[int]grid.Cell
	for row := 1; row <= max(was.Rows(), now.Rows()); row++ {
		if now.SharesRow(was, row) {
			continue
		}
		for col := 1; col <= max(was.RowLen(row), now.RowLen(row)); col++ {
			a, b := was.Get(row, col), now.Get(row, col)
			if a.Fmt = b.Fmt; a == b {
				continue
			}
			if a.Formula != "" || b != (grid.Cell{Kind: b.Kind, Num: b.Num, Text: b.Text, Bool: b.Bool, Fmt: b.Fmt}) || b.Kind != grid.Text && b.Kind != grid.Number && b.Kind != grid.Bool {
				return nil, false
			}
			if typed == nil {
				typed = map[int]map[int]grid.Cell{}
			}
			if typed[row] == nil {
				typed[row] = map[int]grid.Cell{}
			}
			typed[row][col] = b
		}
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
	for row := 1; row <= max(len(a), len(b), len(old), len(line), now.Rows()); row++ {
		p := rowPatch{row, look(a, row), look(b, row), state(old, row), state(line, row), typed[row]}
		if p.typed != nil || p.was.style != p.now.style || p.was.height != p.now.height || p.old != p.line || !sameCellLooks(p.was.cells, p.now.cells) {
			out = append(out, p)
		}
	}
	return out, true
}

// sameCellLooks compares the styles of a row's cells; one there is not has none.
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

func styleIn(cells []int32, i int) int32 {
	if i < len(cells) {
		return max(cells[i], 0)
	}
	return 0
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
func aroundRows(was, now []byte, patches []rowPatch, dim grid.Range) ([]byte, bool) {
	oldHead, rows, oldTail, ok := sheetEnds(was)
	if !ok {
		return nil, false
	}
	head, _, tail, ok := sheetEnds(now)
	if !ok {
		return nil, false
	}
	if len(patches) == 0 && bytes.Equal(head, oldHead) && bytes.Equal(tail, oldTail) {
		return was, true
	}
	if !sameSpaces(oldHead, head) {
		return nil, false
	}
	if dim == (grid.Range{}) { // it had no rows to tell it by
		if was := dimensionEl.Find(oldHead); was != nil {
			head = dimensionEl.ReplaceAllLiteral(head, was)
		}
	}
	if rows, ok = patchedRows(rows, patches); !ok {
		return nil, false
	}
	return slices.Concat(head, []byte("<sheetData>"), rows, []byte("</sheetData>"), tail), true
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
				out = p.whole(out)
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
				out = p.whole(out)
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

// whole writes a row there was not.
func (p *rowPatch) whole(out []byte) []byte {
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
		out = p.newCell(out, i)
	}
	if len(out) == cells {
		if !said {
			return out[:n]
		}
		return append(out[:cells-1], "/>"...)
	}
	return append(out, "</row>"...)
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
	for col := range p.typed {
		n = max(n, col)
	}
	return n
}

// newCell writes a cell there was not.
func (p *rowPatch) newCell(out []byte, i int) []byte {
	id := styleIn(p.now.cells, i)
	if v, ok := p.typed[i+1]; ok {
		return append(out, (*sheetJob)(nil).newCell(p.row, i+1, &streamCell{v: input.Value{Kind: v.Kind, Text: v.Text, Num: v.Num, Bool: v.Bool}}, strconv.Itoa(int(id)), nil)...)
	}
	if id == 0 {
		return out
	}
	out = append(out, `<c r="`...)
	out = append(out, grid.ColName(i+1)...)
	out = strconv.AppendInt(out, int64(p.row), 10)
	out = append(out, `" s="`...)
	out = strconv.AppendInt(out, int64(id), 10)
	return append(out, `"/>`...)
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
	if p.typed != nil || !sameCellLooks(p.was.cells, p.now.cells) {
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
				out = p.newCell(out, next)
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
			if styleIn(p.was.cells, next) > 0 {
				return nil, false // not the cells the version was read from
			}
			out = p.newCell(out, next)
		}
		next = col
		to := end
		empty := tag[len(tag)-2] == '/'
		if !empty {
			n := bytes.Index(inner[at+end:], []byte("</c>"))
			if n < 0 {
				return nil, false
			}
			to = end + n + len("</c>")
		}
		if _, ok := p.typed[col]; ok {
			if bytes.Contains(tag, []byte("m=")) { // metadata, of a value it had
				return nil, false
			}
			out = p.newCell(out, col-1)
		} else if id := styleIn(p.now.cells, col-1); id == styleIn(p.was.cells, col-1) {
			out = append(out, inner[at:at+to]...)
		} else if id > 0 || !empty {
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
// run again as ever.
func OnDisk(path string) (*Batch, *Thin, error) {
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
	b.WithFiles()
	return b, b.Thinly(), nil
}

// WithFiles has an act that leaves out the rows give its file at once (see splice).
func (b *Batch) WithFiles() {
	batchMu.Lock()
	defer batchMu.Unlock()
	b.files = true
}
