package xlsx

import (
	"archive/zip"
	"bytes"
	"cmp"
	"errors"
	"hash/maphash"
	"path"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
)

// An act on a held workbook without its rows. The editor that does it is the one that
// does it on a file, on the same package but for the rows of its sheets, which it finds
// in memory (thinRows). What it leaves is the next version: the package it wrote, still
// without rows, and the rows as they are after it. The file is written when somebody
// asks for it: by the same command, on the file of the version before (State.again).

// thinPart is a file's package without the rows of its sheets, made once for all the
// versions that share it.
type thinPart struct {
	once fault.Once
	data []byte
	err  error
}

const noTexts = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" +
	`<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>`

// textsPart is the part that holds the texts of cells, lower-cased; "" for none.
func (p *pkg) textsPart() string {
	_, relsPath, _, err := p.workbookParts()
	if err != nil {
		return ""
	}
	rels, err := p.rels(relsPath, "xl")
	if err != nil {
		return ""
	}
	for _, r := range rels {
		if strings.HasSuffix(r.Type, "/sharedStrings") {
			return strings.ToLower(r.Target)
		}
	}
	return ""
}

// thinData is the workbook's package without its rows.
func (f *facts) thinData() ([]byte, error) {
	if f.rowless {
		if len(f.p.now) == 0 {
			return f.data, nil
		}
	}
	f.thin.once.Do(func() { f.thin.data, f.thin.err = f.makeThin() })
	return f.thin.data, f.thin.err
}

func (f *facts) makeThin() ([]byte, error) {
	sheets := map[string]bool{}
	for _, part := range f.parts {
		sheets[strings.ToLower(part)] = true
	}
	texts := f.p.textsPart()
	chain, chainRels := f.p.chainPart()
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range f.zr.File {
		lower := strings.ToLower(zf.Name)
		if lower == chain && chain != "" {
			continue
		}
		now := f.p.now[lower]
		switch {
		case sheets[lower] && !f.rowless:
			ends, ok := f.ends[lower]
			if !ok {
				b, err := f.p.readSized(zf.Name)
				if err != nil {
					return nil, err
				}
				if now = withoutRows(b); now == nil {
					return nil, errors.New("a sheet has no rows")
				}
				break
			}
			now = slices.Concat(ends[0], []byte("<sheetData></sheetData>"), ends[1])
		case lower == texts && texts != "":
			now = []byte(noTexts)
		case chain != "" && (lower == contentTypes || lower == chainRels):
			b, err := f.p.read(zf.Name)
			if err != nil {
				return nil, err
			}
			now = withoutChain(b)
		}
		if now == nil {
			if err := copyRaw(zw, zf); err != nil {
				return nil, err
			}
			continue
		}
		w, err := zw.CreateHeader(&zip.FileHeader{Name: zf.Name, Method: zip.Store})
		if err != nil {
			return nil, err
		}
		if _, err := w.Write(now); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// withoutRows is a sheet's part without its rows; nil where it has no place for them.
func withoutRows(b []byte) []byte {
	from := bytes.Index(b, []byte("<sheetData"))
	if from < 0 {
		return nil
	}
	end := bytes.IndexByte(b[from:], '>')
	if end < 0 {
		return nil
	}
	to := from + end + 1
	if b[to-2] != '/' {
		i := bytes.LastIndex(b, []byte("</sheetData>"))
		if i < to {
			return nil
		}
		to = i + len("</sheetData>")
	}
	return slices.Concat(b[:from], []byte("<sheetData></sheetData>"), b[to:])
}

// thinZip writes parts as they are, for the next act to read.
func thinZip(list []zipPart) ([]byte, error) {
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zp := range list {
		w, err := zw.CreateHeader(&zip.FileHeader{Name: zp.name, Method: zip.Store})
		if err != nil {
			return nil, err
		}
		if _, err := w.Write(zp.data); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// ExtraText is remembered by the layout even after typing over the last
// rich string. Only the saved file knows whether any survived.
const ExtraText = "a cell holds rich text, phonetics or an extension"

// openThin gives the rows of a held workbook as they are in memory, and the rest of its
// file; nil where an act has to have the file, for the reason told to by.
func openThin(st *State, by *Thin) (*thinRows, *facts, []byte, error) {
	f, err := st.factsOf()
	if err != nil {
		return nil, nil, nil, err
	}
	wb, lays, err := st.laid()
	if err != nil {
		return nil, nil, nil, err
	}
	if why := thinNo(f, wb); why != "" {
		by.not(why)
		return nil, nil, nil, nil
	}
	data, err := f.thinData()
	if err != nil { // it is no package as known here: the file tells
		by.not(err.Error())
		return nil, nil, nil, nil
	}
	if textsMissing(lays) || textsMissing(st.layouts()) {
		by.not("a cell names a text the file does not have")
		return nil, nil, nil, nil
	}
	r := &thinRows{by: by, sheets: map[string]*thinSheet{}, names: map[string]*thinSheet{}, looks: f.looks, was: wb, from: st}
	kept := lays
	if lays == nil {
		lays = st.layouts() // of a state typed into
	}
	for _, l := range lays {
		if l != nil && (l.extra || l.extension != "") {
			by.not(ExtraText)
			return nil, nil, nil, nil
		}
		r.metas = r.metas || l != nil && l.valueMeta
	}
	for _, sh := range wb.Sheets {
		k := strings.ToLower(sh.Name)
		s := newThinSheet(by, sh, f.looks[k])
		if l := kept[sh.Name]; l != nil && l.unseen != nil {
			s.sizes = l.fitted
		} else if l != nil && l.sight != nil && l.sight.err == nil && !l.sight.cells.every {
			s.fits(l.sight.cells.sizes)
		} else if s.sizes, err = f.sizesOf(st, sh.Name); err != nil {
			by.not(err.Error())
			return nil, nil, nil, nil
		}
		r.sheets[k], r.names[s.sh.Name] = s, s
	}
	by.mu.Lock()
	by.open = true
	by.mu.Unlock()
	return r, f, data, nil
}

// thinly opens a held workbook without its rows; nil where it has to be the file.
func thinly(path string, st *State, by *Thin) (*Editor, error) {
	r, f, data, err := openThin(st, by)
	if r == nil {
		return nil, err
	}
	lays := st.layouts()
	if lays == nil {
		by.not("its sheets are not known")
		return nil, nil
	}
	was := data
	if data, err = normalizeNotes(usualSheets(withStyles(data))); err != nil {
		by.not(err.Error())
		return nil, nil
	}
	if !sameBytes(was, data) { // its parts are others now
		_, own, _, err := parse(data)
		if err != nil {
			by.not(err.Error())
			return nil, nil
		}
		for name, l := range own {
			if o := lays[name]; o != nil {
				l.cells, l.runs, l.jumbled, l.rows, l.spills, l.wide, l.valueMeta = o.cells, o.runs, o.jumbled, o.rows, o.spills, nil, o.valueMeta
			}
		}
		lays = own
	}
	now := *r.was
	now.Path, now.Sheets, now.Names = "", slices.Clone(now.Sheets), slices.Clone(now.Names)
	for i, sh := range now.Sheets { // the editor changes what it knows of them
		now.Sheets[i] = sh.Lend()
	}
	e := &Editor{path: path, styles: map[string]int{}, unshare: map[string]bool{}, extent: map[string]grid.Range{}, patches: newPatches(), hasDrawings: map[string]bool{}}
	e.wb, e.layouts, e.data, e.thin, e.thinPlain = &now, lays, data, r, map[string]bool{}
	for _, sh := range now.Sheets {
		s := r.sheet(sh.Name)
		styled := lays[sh.Name] != nil && lays[sh.Name].styled || slices.ContainsFunc(s.looks, func(l lineLook) bool { return l.style > 0 })
		if styled && s.plain(f.looks[strings.ToLower(sh.Name)], 0) {
			e.thinPlain[sh.Name] = true
		}
	}
	x, err := e.openExcelize(data)
	if err != nil {
		return nil, err
	}
	e.f = &sheetFile{f: x, rows: r}
	if len(e.thinPlain) > 0 {
		id, err := lastStyle(x)
		if err != nil {
			return nil, err
		}
		for name := range e.thinPlain {
			r.sheet(name).plain(f.looks[strings.ToLower(name)], int32(id))
		}
	}
	e.follows(data)
	return e, nil
}

// thinNo tells why a workbook is one whose acts need its file, "" where they do not.
func thinNo(f *facts, wb *grid.Workbook) string {
	if why := thinNoCells(wb); why != "" {
		return why
	}
	switch {
	case f.slow != "":
		return f.slow
	case f.reads == nil:
		return "what its formulas read is not known"
	case len(f.reads.x.always) > 0:
		return "a formula gives something else each time" // when the file is written, too
	}
	for name := range f.parts {
		if wb.Sheet(name) == nil {
			return "a sheet of it is none of cells"
		}
	}
	return ""
}

// thinNoCells is what of that its cells tell alone.
func thinNoCells(wb *grid.Workbook) string {
	if wb.Resolver != nil {
		return "it has formulas without a result"
	}
	for _, sh := range wb.Sheets {
		if len(sh.Arrays)+len(sh.WhatIf)+len(sh.Spills) > 0 {
			return "it holds array formulas"
		}
	}
	return ""
}

// fits takes the rows' heights Excel worked out from what they show, which no look has.
func (s *thinSheet) fits(sizes []RowSize) {
	for _, z := range sizes {
		if z.Fitted {
			s.sizes = append(s.sizes, z)
		}
	}
}

// sizesOf are those of a state typed into: its rows are as high as in the one before.
func (f *facts) sizesOf(st *State, sheet string) ([]RowSize, error) {
	sight, err := st.Sight()
	if err != nil {
		return nil, err
	}
	sh := sight.Sheet(sheet)
	if sh == nil || sh.RestHidden {
		return nil, errors.New("its rows are hidden unless the file has them")
	}
	s := &thinSheet{}
	s.fits(sh.Rows)
	return s.sizes, nil
}

// The next version.

// workbook is the workbook as it stands, as reading its file would give it: p is its
// package without rows.
func (r *thinRows) workbook(p *pkg, was *grid.Workbook) (*grid.Workbook, map[string]*layout, []uint16, error) {
	p.withLooks, p.rowless = true, true
	wb, lays, _, err := p.parse()
	if err != nil {
		return nil, nil, nil, err
	}
	var fmts []uint16
	if part, _ := (&StreamEditor{p: p, wbPath: wbPathOf(p)}).styleParts(); part != "" {
		if fmts, err = p.styles(part, &grid.Workbook{Formats: []grid.Format{{}}}); err != nil {
			return nil, nil, nil, err
		}
	}
	if len(wb.Formats) < len(was.Formats) || !slices.Equal(wb.Formats[:len(was.Formats)], was.Formats) {
		r.whole("the cells' number formats are numbered otherwise now")
		return nil, nil, nil, errThin
	}
	pending := false
	for _, sh := range wb.Sheets {
		s := r.sheet(sh.Name)
		if s == nil {
			r.whole("a sheet is not known")
			return nil, nil, nil, errThin
		}
		s.format(fmts)
		sh.Hold(s.sh)
		for i := range s.own {
			s.own[i] &^= ownCellsOf
		}
		s.trimmed()
		pending = pending || s.pending()
	}
	if len(wb.Sheets) != len(r.sheets) {
		r.whole("a sheet is gone")
		return nil, nil, nil, errThin
	}
	if pending {
		wb.Resolver = &calc{wb: wb}
	}
	return wb, lays, fmts, nil
}

// errThin ends an act that goes on the full way: nobody is told of it.
var errThin = errors.New("this needs the whole file")

func wbPathOf(p *pkg) string {
	at, _, _, _ := p.workbookParts()
	return at
}

// format gives cells whose styles changed, or that were written, the number formats of
// their styles.
func (s *thinSheet) format(fmts []uint16) {
	if !s.restyled {
		return
	}
	s.restyled = false
	// OwnRow replaces an entry in the list. Detach the list once
	// before workers read or write it, even on disjoint rows.
	s.eachRow(min(len(s.own), s.sh.Rows()), ownCellsOf|ownLooksOf, s.sh.OwnList, func(from, to int) {
		for i := from; i < to; i++ {
			if s.own[i]&(ownCellsOf|ownLooksOf) == 0 {
				continue
			}
			looks := s.look(i + 1).cells
			for c := range s.sh.RowLen(i + 1) {
				x := s.sh.At(i+1, c+1)
				if x.IsEmpty() {
					continue
				}
				fm := uint16(0)
				if c < len(looks) && looks[c] > 0 && int(looks[c]) < len(fmts) {
					fm = fmts[looks[c]]
				}
				if x.Fmt == fm {
					continue
				}
				if s.own[i]&ownCellsOf == 0 {
					s.own[i] |= ownCellsOf
					s.sh.OwnRow(i + 1)
					x = s.sh.At(i+1, c+1)
				}
				x.Fmt = fm
			}
		}
	})
}

// eachRow has work go over the rows from 0 to n of which some have one of the marks what:
// one by one where they are few, for starting work beside takes longer then, and otherwise
// all of them, in parts. Only the latter needs preparation. A few cells
// made bold should not cause a copy of the entire list of rows.
func (s *thinSheet) eachRow(n int, what uint8, beforeSplit func(), work func(from, to int)) {
	const few = 512
	at := make([]int, 0, few)
	for i, own := range s.own[:min(n, len(s.own))] {
		if own&what == 0 {
			continue
		}
		if len(at) == few {
			if beforeSplit != nil {
				beforeSplit()
			}
			sideBySideIn(n, 2048, work)
			return
		}
		at = append(at, i)
	}
	for _, i := range at {
		work(i, i+1)
	}
}

func (s *thinSheet) pending() bool {
	for row := 1; row <= s.sh.Rows(); row++ {
		if (s.moved || row > len(s.own) || s.own[row-1]&changedOf != 0) && s.sh.RowPending(row) {
			return true // no other is: the version before had all its results (see thinNo)
		}
	}
	return false
}

// store gives formulas the results a save stores; false where one is no formula's.
func (s *thinSheet) store(res map[string]grid.Cell) bool {
	for ref, v := range res {
		row, col, ok := grid.ParseCell(ref)
		if !ok || v.Kind == grid.Error && !classicErrors[v.Text] {
			return false
		}
		c := s.sh.At(row, col)
		if c == nil || c.Formula == "" {
			return false
		}
		now := withResult(*c, v)
		if now == *c {
			continue
		}
		if !s.mark(row, ownCellsOf) {
			s.sh.OwnRow(row)
		}
		*s.sh.At(row, col) = now
	}
	return true
}

// kept are the looks of the rows as a file has them: without cells that hold nothing and
// have no look, and without rows that say nothing at the end. The edit is over then: the
// list of looks is the next version's.
func (s *thinSheet) kept() []lineLook {
	if s.loaded && (s.touched || !s.clean) {
		s.ownList()
	}
	s.lent = true
	rows := s.looks
	if s.loaded && (s.touched || !s.clean) {
		each := func(work func(from, to int)) { sideBySideIn(len(rows), 4096, work) }
		if s.clean && !s.moved { // the others are as the version before had them
			each = func(work func(from, to int)) { s.eachRow(len(rows), changedOf, nil, work) }
		}
		each(func(from, to int) {
			lines := &lineStyles{}
			var line []int32
			for i := from; i < to; i++ {
				cells := rows[i].cells
				line = append(line[:0], cells...)
				for c, id := range line {
					if id != 0 {
						continue
					}
					if x := s.sh.At(i+1, c+1); x == nil || x.IsEmpty() {
						line[c] = -1
					}
				}
				for len(line) > 0 && line[len(line)-1] < 0 {
					line = line[:len(line)-1]
				}
				switch {
				case len(line) == 0:
					rows[i].cells = nil
				case !slices.Equal(line, cells):
					rows[i].cells = lines.keep(line)
				}
			}
		})
	}
	// Rows at the end that say nothing stay in a file, and count as rows of the sheet, until
	// excelize writes it.
	for n := len(rows); s.loaded && n > 0 && rows[n-1].style < 0 && rows[n-1].height == "" && len(rows[n-1].cells) == 0 && s.lineState(n) == (lineState{}) && !s.fitted(n) && !s.sh.RowFlat(n); n-- {
		rows = rows[:n-1]
	}
	return rows
}

// stillFitted are the rows as high as their text took, but for those given a height since.
func (s *thinSheet) stillFitted(rows []lineLook) (out []RowSize) {
	for _, z := range s.sizes {
		for row := z.From; row <= z.To; row++ {
			if row <= len(rows) && rows[row-1].height != "" {
				if z.From < row {
					out = append(out, RowSize{From: z.From, To: row - 1, Height: z.Height, Hidden: z.Hidden, Fitted: true, Style: z.Style})
				}
				z.From = row + 1
			}
		}
		if z.From <= z.To {
			out = append(out, z)
		}
	}
	return out
}

// sight is what a Sight is made of (see sightPart), as reading the sheet's part would
// give it.
func (s *thinSheet) sight(rows []lineLook, head, tail []byte) *sightPart {
	p := &sightPart{head: head, tail: tail, whole: true}
	c := &p.cells
	type kind struct {
		looks *int32
		n     int
		empty uint64
	}
	const piece = 4096
	parts := make([]sightCells, (len(rows)+piece-1)/piece)
	sideBySideIn(len(parts), 1, func(from, to int) {
		for k := from; k < to; k++ {
			x := &parts[k]
			x.seed, x.seen = maphash.MakeSeed(), map[uint64]uint32{}
			met := map[kind]uint32{}
			for i := k * piece; i < min(len(rows), (k+1)*piece); i++ {
				l := &rows[i]
				if len(l.cells) == 0 {
					if l.style >= 0 || l.height != "" {
						x.runs = x.runs[:0]
						x.put(i+1, int(l.style), true)
					}
					continue
				}
				key := kind{looks: &l.cells[0], n: len(l.cells)}
				cells := s.sh.Row(i + 1)
				for j := range min(len(l.cells), 64) {
					if j >= len(cells) || cells[j].IsEmpty() {
						key.empty |= 1 << j
					}
				}
				if len(l.cells) <= 64 {
					if at, ok := met[key]; ok {
						x.rows = append(x.rows, sightRow{int32(i + 1), at, l.style})
						continue
					}
				}
				x.runs = x.runs[:0]
				for j, id := range l.cells {
					if id < 0 {
						continue
					}
					style := uint32(id) << 1
					if j >= len(cells) || cells[j].IsEmpty() {
						style++
					}
					if n := len(x.runs) - 1; n >= 0 && int(x.runs[n].to) == j && x.runs[n].style == style {
						x.runs[n].to++
					} else {
						x.runs = append(x.runs, sightRun{uint16(j + 1), uint16(j + 1), style})
					}
				}
				x.put(i+1, int(l.style), true)
				met[key] = x.rows[len(x.rows)-1].kind
			}
			x.seen, x.runs, x.bytes = nil, nil, nil
		}
	})
	for i := range parts {
		c.take(&parts[i])
	}
	c.sizes = s.rowSizes(rows)
	c.outline.Rows, c.outline.FoldedRows = slices.Clone(s.sh.Outline.Rows), slices.Clone(s.sh.Outline.FoldedRows)
	p.close()
	return p
}

// rowSizes are the heights of rows, which are hidden, and their looks.
func (s *thinSheet) rowSizes(rows []lineLook) []RowSize {
	var out []RowSize
	add := func(z RowSize) {
		if n := len(out); n > 0 && out[n-1].To == z.From-1 {
			last := out[n-1]
			if last.From, last.To = z.From, z.To; last == z {
				out[n-1].To = z.To
				return
			}
		}
		out = append(out, z)
	}
	last := len(rows)
	if n := len(s.sizes); n > 0 {
		last = max(last, s.sizes[n-1].To)
	}
	if n := len(s.sh.HiddenRows); n > 0 {
		last = max(last, s.sh.HiddenRows[n-1].To)
	}
	fit, hid := 0, 0
	for row := 1; row <= last; row++ {
		z := RowSize{From: row, To: row, Style: -1}
		if row <= len(rows) {
			z.Style = int(rows[row-1].style)
			z.Height, _ = strconv.ParseFloat(cmp.Or(rows[row-1].height, "0"), 64)
		}
		for fit < len(s.sizes) && s.sizes[fit].To < row {
			fit++
		}
		if z.Height == 0 && fit < len(s.sizes) && s.sizes[fit].From <= row {
			z.Height, z.Fitted = s.sizes[fit].Height, true
		}
		for hid < len(s.sh.HiddenRows) && s.sh.HiddenRows[hid].To < row {
			hid++
		}
		z.Hidden = hid < len(s.sh.HiddenRows) && s.sh.HiddenRows[hid].From <= row
		if z.Hidden || z.Height > 0 || z.Style >= 0 {
			add(z)
		}
	}
	return out
}

// next is the version of the workbook an act without its rows left. list are the parts
// it wrote.
func (r *thinRows) next(list []zipPart, was []byte, results map[string]map[string]grid.Cell, added map[int]addedFocus, trail Trail) (*State, error) {
	p := pkgOf(list)
	wbPath, relsPath, sheets, err := p.workbookParts()
	if err != nil {
		return nil, err
	}
	texts := p.textsPart()
	home := map[string]string{}
	for name, part := range sheets {
		home[strings.ToLower(part)] = name
	}
	ends := map[string][2][]byte{}
	for i, zp := range list {
		lower := strings.ToLower(zp.name)
		if name, ok := home[lower]; ok {
			b := withoutRows(zp.data)
			if b == nil {
				r.whole("a sheet was written without a place for its rows")
				return nil, errThin
			}
			at := bytes.Index(b, []byte("<sheetData>"))
			ends[name] = [2][]byte{b[:at:at], b[at+len("<sheetData></sheetData>"):]}
			list[i].data = b
		} else if lower == texts && texts != "" {
			list[i].data = []byte(noTexts)
		}
	}
	for k, res := range results {
		if s := r.sheet(k); s == nil || !s.store(res) {
			r.whole("a result is stored where no formula stands")
			return nil, errThin
		}
	}
	// Only shared strings and external values need the rows to prove
	// ownership. The other metadata must already match the eventual
	// file, including author indices before another note is added.
	p = pkgOf(list)
	rels, err := p.rels(relsPath, path.Dir(wbPath))
	if err != nil {
		return nil, err
	}
	o := opening{p: p, wbPath: wbPath, rels: rels, sheets: sheets}
	changes := map[string][]byte{}
	if err := o.cleanMetadata(changes, was); err != nil {
		return nil, err
	}
	if len(changes) != 0 {
		kept := list[:0]
		for _, part := range list {
			if b, ok := changes[strings.ToLower(part.name)]; ok {
				if b == nil {
					continue
				}
				part.data = b
			}
			kept = append(kept, part)
		}
		list = kept
		p = pkgOf(list)
	}
	wb, lays, _, err := r.workbook(p, r.was)
	if err != nil {
		return nil, err
	}
	data, err := thinZip(list)
	if err != nil {
		return nil, err
	}
	// The charts in the house style are drawn from the cells as they are now.
	if wb.Resolver != nil && len(pkgOf(list).houseCharts()) > 0 {
		r.whole("a chart is drawn, and a formula has no result")
		return nil, errThin
	}
	settled, err := settleChartsOf(was, data, r.was, wb, added, trail)
	if err != nil {
		return nil, err
	}
	if !sameBytes(settled, data) {
		if list, err = allParts(settled); err != nil {
			return nil, err
		}
		if wb, lays, _, err = r.workbook(pkgOf(list), r.was); err != nil {
			return nil, err
		}
		data = settled
	}
	for _, sh := range wb.Sheets {
		s, l := r.sheet(sh.Name), lays[sh.Name]
		rows := s.kept()
		l.looks.rows, l.looks.clean, l.valueMeta = rows, s.loaded || s.clean && !s.touched, r.metas
		for i := range rows {
			if rows[i].style > 0 {
				l.rows = append(l.rows, i+1)
			}
		}
		// Of a version in the midst of a batch nobody asks what it looks like.
		l.fitted = s.stillFitted(rows)
		as, head, tail := &thinSheet{sh: sh, sizes: l.fitted}, ends[sh.Name][0], ends[sh.Name][1]
		l.sight, l.unseen = nil, &unseenSight{make: func() *sightPart { return as.sight(rows, head, tail) }}
	}
	return &State{grid: wb, lays: lays, rowless: data, sound: true}, nil
}

// noteEnds keeps what stands before and after the rows of each sheet, where reading the
// cells found it.
func (f *facts) noteEnds(lays map[string]*layout) {
	f.ends = map[string][2][]byte{}
	for name, part := range f.parts {
		if l := lays[name]; l != nil && l.sight != nil && l.sight.err == nil && l.sight.whole && l.sight.head != nil {
			f.ends[strings.ToLower(part)] = [2][]byte{l.sight.head, l.sight.tail}
		}
	}
}

// laidAs is what is known of the sheets of a version, for one with these looks.
func (st *State) laidAs(looks map[string]*sheetLooks) map[string]*layout {
	st.gridMu.Lock()
	lays := st.lays
	st.gridMu.Unlock()
	if lays == nil {
		return nil
	}
	out := make(map[string]*layout, len(lays))
	for name, l := range lays {
		if l.looks == nil || len(l.cells) > 0 {
			return nil
		}
		c := *l
		c.looks, c.sight, c.unseen, c.fitted = looks[strings.ToLower(name)].flat(), nil, nil, nil
		out[name] = &c
	}
	return out
}

// noteLoaded notes which sheets excelize holds, before it writes them: it leaves out
// what holds nothing.
func (r *thinRows) noteLoaded(e *Editor) {
	for name, part := range e.parts {
		if s := r.sheet(name); s != nil {
			if _, held := e.f.beside().Sheet.Load(part); held {
				s.loaded = true
			}
		}
	}
}

// rowsOpened are the rows with a style or a height of their own, as they were.
func (r *thinRows) rowsOpened(sheet string) map[int]*rowLook {
	rows := map[int]*rowLook{}
	if l := r.looks[strings.ToLower(sheet)]; l != nil {
		for i, x := range l.rows {
			if x.style >= 0 || x.height != "" {
				rows[i+1] = &rowLook{style: int(x.style), height: x.height}
			}
		}
	}
	return rows
}

// touchesRows tells whether what the patches write into the sheets' parts is in their
// rows.
func (pt *patches) touchesRows() bool {
	return len(pt.sheetEdits)+len(pt.errorCells)+len(pt.columnRenames) > 0 || pt.cellFormulas != nil || pt.renameName != nil || hasCells(pt.dynamic) || hasCells(pt.plain)
}

// thinNext ends the edits as Render does, and gives the next version in place of a file.
func (e *Editor) thinNext() (*State, error) {
	list, _, err := e.written()
	if err != nil {
		return nil, err
	}
	r := e.thin
	if e.patches.touchesRows() {
		r.whole("what is written into the file at the end changes its cells")
	}
	r.noTime(e.clocked)
	st, err := r.version(list, e.data, e.patches.results, e.focused, trailOf(e.went), madeSince{dims: e.patches.dimensions, unsure: e.patches.unsure})
	if err != nil {
		return nil, err
	}
	e.warnings = append(e.warnings, e.patches.renameNotes()...)
	if e.structural {
		e.warnOfRefs(e.wb, st.grid)
	}
	if e.res.still {
		st.as(r.from)
	}
	return st.from(e.res), nil
}

// settleThin is settleEdits without the rows: the edits go on from the version the changes
// so far leave, and the file is written around the rows of the first.
func (e *Editor) settleThin() error {
	r := e.thin
	st, err := e.thinNext()
	if err != nil {
		return err
	}
	now, err := thinly(e.path, st, r.by)
	if err != nil {
		return err
	}
	if now == nil {
		r.whole(cmp.Or(r.by.Kept(), "the act goes on with the file"))
		return errThin
	}
	now.earlier = append(e.earlier, e.effects())
	now.warnings, now.created = e.warnings, e.created
	now.opened = &openedFile{e.Before()}
	now.budget, now.reads, now.clocked = e.budget, st.told(), e.clocked
	now.thin.files = r.files
	was := e.f
	*e = *now
	return was.Close()
}

// noTime has the act run on the file where the time was up: made again, it might come
// further, or less far. What was left out before is left out again.
func (r *thinRows) noTime(clocked bool) {
	if clocked {
		r.whole("there was no time to compute all")
	}
}

// version is the next one, of the parts an edit wrote of data, if all it did is known.
func (r *thinRows) version(list []zipPart, data []byte, results map[string]map[string]grid.Cell, added map[int]addedFocus, trail Trail, since madeSince) (*State, error) {
	if r.by.Why() != "" {
		return nil, errThin
	}
	st, err := r.next(list, data, results, added, trail)
	if err != nil {
		return nil, err
	}
	// What Excel would refuse of it is said now, by the full way, not when it is saved.
	if fixed, clean, err := guardParts("", data, st.rowless, nil, true, nil, false); err != nil || !clean || !sameBytes(fixed, st.rowless) {
		r.whole("Excel would refuse the file as it is")
		return nil, errThin
	}
	st.by = r.by
	if r.by.file {
		if st.since = r.since(since); st.since == nil {
			return nil, errThin
		}
	}
	return st, nil
}
