package xlsx

import (
	"archive/zip"
	"bytes"
	"compress/flate"
	"crypto/sha256"
	"encoding/hex"
	"errors"
	"fmt"
	"html"
	"io"
	"path"
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
	"github.com/xuri/excelize/v2"
)

// Saving a streaming edit: the results to store are worked out first, then
// the package is written part by part. A sheet with edits, or with
// formulas the edits rewrite, passes through rewriteSheet; the parts that
// refer to cells (names, tables, charts, notes) are rewritten as needed;
// the rest are copied as they are, without recompressing them.

// Save writes the workbook, or with dryRun only works out the outcome.
func (s *StreamEditor) Save(dryRun bool) error {
	if b := held(s.path); b != nil && !dryRun {
		return s.saveHeld(b)
	}
	buf, err := s.Render()
	if err != nil {
		return err
	}
	if dryRun {
		return wouldSave(s.path, buf, s.texts)
	}
	return writeKnown(s.path, buf, s.texts)
}

// saveHeld gives a held workbook its next state: at once for typed cells,
// written for the rest.
func (s *StreamEditor) saveHeld(b *Batch) error {
	pl, err := s.plan()
	if err != nil {
		return err
	}
	if b.files {
		s.doneWith(pl.sb)
		buf, err := s.write(pl)
		if err != nil {
			return err
		}
		st := NewState(buf).from(s.res)
		st.texts = s.texts
		b.put(st)
		return nil
	}
	// Typed cells: the file is written of them when it is asked for.
	if (b.thin == nil || !b.thin.file && !b.thin.batch) && s.facts != nil && s.facts.slow == "" && s.sorted == nil && s.filtered == nil && len(s.ops)+len(s.specs)+len(s.expand) == 0 {
		st, err := s.next(pl)
		if err != nil {
			return err
		}
		if st != nil {
			if pl.sb != nil { // the styles it made are the next state's
				pl.sb.changed, pl.sb.x.changed = false, false
				st.keep(pl.sb)
			}
			if st.quick.depth >= quickDepth {
				if _, err := st.Data(); err != nil {
					return err
				}
			}
			b.put(st)
			return nil
		}
	}
	if st, err := s.thinly(b.thin, pl); st != nil || err != nil {
		s.doneWith(pl.sb)
		if err == nil {
			b.put(st.from(s.res))
		}
		return err
	}
	b.thin.wrote()
	s.doneWith(pl.sb)
	s.loose = true
	buf, err := s.write(pl)
	s.loose = false
	if err != nil {
		return err
	}
	st := newLoose(buf).from(s.res)
	if s.filtered != nil {
		s.filtered.known(st, s.st)
	}
	b.put(st)
	return nil
}

// Render works out the file as saved.
func (s *StreamEditor) Render() ([]byte, error) {
	pl, err := s.plan()
	if err != nil {
		return nil, err
	}
	s.doneWith(pl.sb)
	return s.write(pl)
}

// savePlan is what a save worked out before it writes the file.
type savePlan struct {
	looks     map[string]*newLooks // by lower-cased sheet
	styles    string               // the styles part
	stylesXML []byte               // as it is to be, where that differs
	sb        *styleBook           // of the styles, where cells were given any
}

// plan works out what is to be written.
func (s *StreamEditor) plan() (*savePlan, error) {
	pl, err := s.work()
	if errors.Is(err, errUpgrade) && s.ungrown != nil {
		s.ungrown()
	}
	s.ungrown = nil
	return pl, err
}

func (s *StreamEditor) work() (*savePlan, error) {
	if !s.laysOut { // else the full editor takes over, and does it
		if err := s.growAll(); err != nil {
			return nil, err
		}
		s.qualifyWritten()
	} else {
		s.unfilled = nil
	}
	if (s.facts == nil || s.known == nil) && s.sorted == nil && s.filtered == nil {
		s.mayBeQuick()
	}
	var err error
	res := calcResult{}
	if s.computed != nil {
		res = *s.computed
	} else {
		if res, err = computeResults(s.calcState()); err != nil {
			return nil, err
		}
	}
	if !s.laysOut {
		// An edit reached a legacy array over several cells: the full
		// editor computes it and lays its result out.
		for _, sh := range s.wb.Sheets {
			for _, a := range s.legacyNow(sh.Name) {
				if _, ok := res.results[strings.ToLower(sh.Name)][grid.CellName(a.R1, a.C1)]; ok {
					return nil, errUpgrade
				}
			}
		}
	}
	s.res = &res
	s.warnings = warnedOnce(s.warnings, res.warnings)
	s.noteBrokenRefs()

	// Cell formats: number formats cells are given, and the recorded
	// styling laid over cells written that were empty (see
	// Editor.restyleWritten), each over the cell's own format. So the
	// cells' formats are read first.
	stylesPart, themePart := s.styleParts()
	pl := &savePlan{styles: stylesPart}
	if pl.looks, pl.sb, err = s.cellFormats(stylesPart, themePart); err != nil {
		return nil, err
	}
	if pl.sb != nil && pl.sb.changed {
		if pl.stylesXML, err = pl.sb.styles(); err != nil {
			pl.sb.close()
			return nil, err
		}
	}
	return pl, nil
}

// write writes the package as planned.
func (s *StreamEditor) write(pl *savePlan) ([]byte, error) {
	if o := s.sorted; o != nil && o.part == nil { // sorted in memory alone
		o.thin.rows.whole("a sort is written into the file")
		return nil, errThin
	}
	if err := s.settle(); err != nil {
		return nil, err
	}
	res, newStyle, stylesPart, stylesXML := s.res, pl.looks, pl.styles, pl.stylesXML
	partSheet := map[string]string{} // part → sheet
	for name, part := range s.parts {
		if s.wb.Sheet(name) != nil { // else a chart sheet, which has no cells
			partSheet[part] = name
		}
	}
	moved := map[string]bool{} // lower-cased sheets whose rows moved
	for _, op := range s.ops {
		if op.kind != 'x' {
			moved[strings.ToLower(op.sheet)] = true
		}
	}
	rowsMoved := len(moved) > 0
	// Formulas change when rows move, or when a table grows (references
	// to its columns grow with it).
	rewrite := rowsMoved
	for _, op := range s.ops {
		rewrite = rewrite || op.kind == 'x'
	}
	// Parts attached to sheets whose rows moved: notes, their drawings,
	// comment threads.
	attached := map[string]func([]byte) []byte{}
	for name, part := range s.parts {
		if !moved[strings.ToLower(name)] {
			continue
		}
		name := name
		rowNow := func(r int) (int, bool) { return s.rowNow(name, r) }
		parts := s.p.sheetParts(part)
		if parts.comments != "" {
			comments := parts.comments
			attached[comments] = func(b []byte) []byte { return moveComments(b, rowNow) }
			if vml := s.legacyDrawing(part); vml != "" {
				attached[vml] = func(b []byte) []byte {
					cb, err := s.p.read(comments)
					if err != nil {
						return b
					}
					return fitNoteShapes(shiftNoteShapes(canonicalVML(b), rowNow), moveComments(cb, rowNow))
				}
			}
		}
		if parts.threads != "" {
			attached[parts.threads] = func(b []byte) []byte {
				return moveThreads(b, []threadMove{{sheet: name, move: func(r, c int) (int, int, bool) {
					r, ok := s.rowNow(name, r)
					return r, c, ok
				}}})
			}
		}
	}
	tables := map[string][]byte{}
	if len(s.ops) > 0 {
		rw := s.rangeRewrites()
		for _, t := range s.tables {
			if b, ok := tablePartNow(t, rw); ok {
				tables[strings.ToLower(t.part)] = b
			}
		}
	}

	if s.filtered != nil && s.filtered.part != "" {
		tables[strings.ToLower(s.filtered.part)] = s.filtered.table
	}

	homes := map[string]string{}
	if len(s.ops) > 0 {
		homes = s.p.partHomes(s.parts)
	}

	valueParts, err := s.p.valueParts(false)
	if err != nil {
		return nil, err
	}
	isValue := map[string]bool{}
	for _, n := range valueParts {
		isValue[strings.ToLower(strings.TrimPrefix(n, "/"))] = true
	}
	sums := map[string][32]byte{}
	customPart, hasCustom := s.customProps()

	s.texts = map[uint32][]byte{}
	var out bytes.Buffer
	size := uint64(0)
	for _, zf := range s.zr.File {
		size += zf.UncompressedSize64 + 2*uint64(len(zf.Name)) + 300
	}
	loose := s.loose && size < looseMost
	if loose {
		out.Grow(int(size + size/16))
	}
	zw := zip.NewWriter(&out)
	zw.RegisterCompressor(zip.Deflate, func(w io.Writer) (io.WriteCloser, error) { return flate.NewWriter(w, levelStream) })
	header := func(name string) *zip.FileHeader {
		if loose {
			return looseHeader(name, levelStream)
		}
		return &zip.FileHeader{Name: name, Method: zip.Deflate}
	}
	write := func(name string, b []byte) error {
		w, err := zw.CreateHeader(header(name))
		if err != nil {
			return err
		}
		_, err = w.Write(b)
		return err
	}
	chain, chainRels := s.p.chainPart()
	for _, zf := range s.zr.File {
		name := zf.Name
		lower := strings.ToLower(name)
		if chain != "" && lower == chain {
			continue // Excel makes it again (chain.go)
		}
		if hasCustom && lower == strings.ToLower(customPart) {
			continue // written last, with the stamp
		}
		if sheet, ok := partSheet[name]; ok {
			k := strings.ToLower(sheet)
			job := &sheetJob{sheet: sheet, edits: s.edits[k], results: s.res.results[k], expand: s.expand[k]}
			if nl := newStyle[k]; nl != nil {
				job.styles, job.rows = nl.styles, nl.rows
				if len(nl.cells) > 0 {
					for pos, c := range s.edits[k] {
						nl.cells[pos] = c
					}
					job.edits = nl.cells
				}
			}
			if s.filtered.on(sheet) {
				job.filtered = s.filtered
			}
			if rewrite {
				job.follow = s.follower(sheet)
				job.rewrite = func(f string) string { return s.rewrite(f, sheet) }
			}
			if rowsMoved || s.extends(sheet) {
				job.rules = s.ruleEdits(sheet)
			}
			if moved[k] || s.extends(sheet) {
				job.rowNow = func(r int) (int, bool) { return s.rowNow(sheet, r) }
				job.area = func(r grid.Range, grow bool) (grid.Range, bool) { return s.area(sheet, r, grow) }
				job.panes = s.panesNow(sheet)
				job.filterGone = func(r grid.Range) bool { return s.filterGone(sheet, r) }
				if f := s.wb.Sheet(sheet).Filter; s.wb.Sheet(sheet).FilterInUse() && f.R1 > 0 && f.R2 > f.R1 && s.filterGone(sheet, f) {
					if body, ok := s.area(sheet, grid.Range{R1: f.R1 + 1, C1: f.C1, R2: f.R2, C2: f.C2}, false); ok {
						job.unhide = &body
					}
				}
			}
			if job.expand {
				job.formulaAt = func(r, c int) string { return s.cellNow(sheet, r, c).Formula }
			}
			if _, edited := s.extent[k]; edited || moved[k] {
				u := s.usedNow(sheet)
				job.dimension = &u
			}
			if !job.needed() {
				if isValue[lower] {
					sum, err := hashPart(zf)
					if err != nil {
						return nil, err
					}
					sums[lower] = sum
				}
				if err := copyRaw(zw, zf); err != nil {
					return nil, err
				}
				continue
			}
			r, err := zf.Open()
			if err != nil {
				return nil, err
			}
			fh := header(name)
			w, err := zw.CreateHeader(fh)
			if err != nil {
				r.Close()
				return nil, err
			}
			if s.sorted != nil && s.sorted.sheet == sheet {
				r.Close()
				r = io.NopCloser(bytes.NewReader(s.sorted.part))
			}
			h := sha256.New()
			// What is read and written is kept for the guard, when it is large.
			var in io.Reader = r
			to := []io.Writer{w, h}
			if n := zf.UncompressedSize64; n > 1<<20 && n < 1<<29 && n == unpackedSize(zf) && !loose {
				was, now := bytes.NewBuffer(make([]byte, 0, n)), bytes.NewBuffer(make([]byte, 0, n+n/16))
				if to = append(to, now); s.sorted != nil && s.sorted.sheet == sheet {
					was = bytes.NewBuffer(s.sorted.was)
				} else {
					in = io.TeeReader(r, was)
				}
				defer func() { s.texts[zf.CRC32], s.texts[fh.CRC32] = was.Bytes(), now.Bytes() }()
			}
			if zf.UncompressedSize64 < 1<<20 {
				err = rewriteSheet(in, io.MultiWriter(to...), job)
			} else {
				// Unpacked, rewritten and packed at the same time.
				err = func() (err error) {
					from, out := readAhead(in), writeBehind(w, io.MultiWriter(to[1:]...))
					defer func() {
						from.Close()
						err = errors.Join(err, out.Close())
					}()
					return rewriteSheet(from, out, job)
				}()
			}
			r.Close()
			if err != nil {
				return nil, fmt.Errorf("writing sheet %q: %w", sheet, err)
			}
			var sum [32]byte
			copy(sum[:], h.Sum(nil))
			sums[lower] = sum
			continue
		}
		var b []byte
		var change func([]byte) []byte
		switch {
		case name == s.wbPath:
			change = func(b []byte) []byte { return fullCalc(s.filtered.names(s.rewriteNames(b))) }
		case lower == strings.ToLower(stylesPart) && stylesXML != nil:
			change = func([]byte) []byte { return stylesXML }
		case tables[lower] != nil:
			change = func([]byte) []byte { return tables[lower] }
		case strings.HasPrefix(name, "xl/charts/chart") && strings.HasSuffix(name, ".xml"):
			change = func(b []byte) []byte { return freshCaches(b, s.rangeRewrites(), &res.touched) }
		case attached[name] != nil:
			change = attached[name]
		case !hasCustom && name == "[Content_Types].xml":
			change = addCustomType
		case !hasCustom && name == "_rels/.rels":
			change = addCustomRel
		}
		if len(s.ops) > 0 && followsPart(name) {
			and, w := change, s.follower(homes[lower])
			change = func(b []byte) []byte {
				if lower == liveData {
					if wb, err := s.p.read(s.wbPath); err == nil {
						return w.liveCells(b, wb)
					}
				}
				if b = w.part(name, b, true); and != nil {
					b = and(b)
				}
				return b
			}
		}
		if chain != "" && (lower == contentTypes || lower == chainRels) {
			and := change
			change = func(b []byte) []byte {
				if and != nil {
					b = and(b)
				}
				return withoutChain(b)
			}
		}
		if change == nil && !isValue[lower] {
			if err := copyRaw(zw, zf); err != nil {
				return nil, err
			}
			continue
		}
		read := s.p.read
		if change == nil { // copied as it is, and hashed so
			read = s.p.raw
		}
		if b, err = read(name); err != nil {
			return nil, err
		}
		if change != nil {
			b = change(b)
		}
		if isValue[lower] {
			sums[lower] = sha256.Sum256(b)
		}
		if change == nil {
			if err := copyRaw(zw, zf); err != nil {
				return nil, err
			}
			continue
		}
		if err := write(name, b); err != nil {
			return nil, err
		}
	}
	// The stamp vouches for the results stored (see stamp.go).
	stamp, unsure := fingerprintSums(sums), ""
	if s.res != nil {
		unsure = unsureText(s.res.unsure)
	}
	if hasCustom {
		b, err := s.p.read(customPart)
		if err != nil {
			return nil, err
		}
		if err := write(customPart, setStamp(b, stamp, unsure)); err != nil {
			return nil, err
		}
	} else if err := write("docProps/custom.xml", setStamp([]byte(customXML), stamp, unsure)); err != nil {
		return nil, err
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	if s.unsettled {
		s.out = out.Bytes()
		return s.out, nil
	}
	if s.out, err = settleCharts(s.data, out.Bytes(), nil, trailOf(s.wentTo())); err != nil {
		return nil, err
	}
	return s.out, nil
}

// fingerprintSums is fingerprint, from the parts' hashes.
func fingerprintSums(sums map[string][32]byte) string {
	names := make([]string, 0, len(sums))
	for n := range sums {
		names = append(names, n)
	}
	sort.Strings(names)
	h := sha256.New()
	for _, n := range names {
		sum := sums[n]
		h.Write([]byte(n))
		h.Write([]byte{0})
		h.Write(sum[:])
	}
	return hex.EncodeToString(h.Sum(nil))
}

func hashPart(zf *zip.File) ([32]byte, error) {
	r, err := zf.Open()
	if err != nil {
		return [32]byte{}, err
	}
	defer r.Close()
	h := sha256.New()
	if _, err := io.Copy(h, r); err != nil {
		return [32]byte{}, err
	}
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum, nil
}

// copyRaw copies a part as it is, compressed.
func copyRaw(zw *zip.Writer, zf *zip.File) error {
	if isFolder(zf.Name) {
		return nil
	}
	fh := zf.FileHeader
	w, err := createRaw(zw, &fh)
	if err != nil {
		return err
	}
	r, err := zf.OpenRaw()
	if err != nil {
		return err
	}
	_, err = io.Copy(w, r)
	return err
}

// isFolder tells an entry for a folder ("xl/"), which some programs write: it is no part
// of the workbook, and no file sheets writes has one.
func isFolder(name string) bool { return strings.HasSuffix(name, "/") }

// extends tells whether rows were appended to a table on a sheet.
func (s *StreamEditor) extends(sheet string) bool {
	for _, op := range s.ops {
		if op.kind == 'x' && strings.EqualFold(op.sheet, sheet) {
			return true
		}
	}
	return false
}

// noteBrokenRefs warns of formulas that gained a #REF! because rows they
// pointed into were deleted, or went past the sheet's end as rows came in.
func (s *StreamEditor) noteBrokenRefs() {
	deleted, end := false, grid.MaxRows
	for _, op := range s.ops {
		switch op.kind {
		case 'd':
			deleted = true
		case 'i':
			end -= op.n
		}
	}
	if !deleted && end == grid.MaxRows {
		return
	}
	var refs []string
	for _, sh := range s.wb.Sheets {
		sh.Each(sh.Used(), func(r, c int, cell *grid.Cell) {
			if cell.Formula == "" {
				return
			}
			if !deleted && !formula.NamesRowPast(cell.Formula, end) {
				return
			}
			now, ok := s.rowNow(sh.Name, r)
			if !ok || s.edit(sh.Name, now, c) != nil {
				return
			}
			if strings.Count(s.rewrite(cell.Formula, sh.Name), "#REF!") > strings.Count(cell.Formula, "#REF!") {
				refs = append(refs, grid.FormatRef(sh.Name, grid.Range{R1: now, C1: c, R2: now, C2: c}))
			}
		})
	}
	if len(refs) > 0 {
		sort.Strings(refs)
		s.warnings = append(s.warnings, fmt.Sprintf("%s now %s #REF! (a reference pointed into what was removed): %s",
			countOf(len(refs), "formula"), map[bool]string{true: "contains", false: "contain"}[len(refs) == 1], strings.Join(refs[:min(len(refs), 10)], ", ")))
	}
}

var definedNameEl = regexp.MustCompile(`(<definedName\b[^>]*\bname="([^"]*)"[^>]*>)([^<]*)(</definedName>)`)

// rewriteNames brings the workbook's names up to the rows as they are
// now, as Editor.relines does; the record's styling grows over rows
// appended to a table.
func (s *StreamEditor) rewriteNames(b []byte) []byte {
	if len(s.ops) == 0 {
		return b
	}
	return definedNameEl.ReplaceAllFunc(b, func(m []byte) []byte {
		g := definedNameEl.FindSubmatch(m)
		name := html.UnescapeString(string(g[2]))
		text := html.UnescapeString(string(g[3]))
		if strings.HasPrefix(name, recordPrefix) {
			comment := ""
			if c := commentAttr.FindSubmatch(g[1]); c != nil {
				comment = html.UnescapeString(string(c[2]))
			}
			recs, _ := recordsOf([]excelize.DefinedName{{Name: name, RefersTo: text, Comment: comment}}, func(string) bool { return true })
			if len(recs) == 1 && recs[0].Kind == "view" && !viewMoves(recs[0].Args) {
				rec := recs[0]
				if rec.Args[0] != "freeze" {
					return m // gridlines and the like are not cells
				}
				// The freeze moves as the pane does (see panesNow).
				at := rec.Range()
				y := at.R1 - 1
				for _, op := range s.ops {
					switch {
					case !strings.EqualFold(op.sheet, rec.Sheet):
					case op.kind == 'i':
						y = splitAfter(y, op.at, op.at+op.n-1, true, grid.MaxRows)
					case op.kind == 'd':
						y = splitAfter(y, op.from, op.to, false, grid.MaxRows)
					}
				}
				if y == at.R1-1 {
					return m
				}
				ref := areasRef(rec.Sheet, []grid.Range{{R1: y + 1, C1: at.C1, R2: y + 1, C2: at.C1}})
				return append(append(append([]byte{}, g[1]...), xmlEscape(ref)...), g[4]...)
			}
		}
		if strings.HasPrefix(name, recordPrefix) {
			ref, open := s.moveRecord(name, text, g[1])
			if ref == "" {
				return nil // it can be kept no more, which was said
			}
			if ref == text && bytes.Equal(open, g[1]) {
				return m
			}
			return append(append(append([]byte{}, open...), xmlEscape(ref)...), g[4]...)
		}
		if name == "_xlnm._FilterDatabase" {
			// A filter goes with its header row, and so does its name.
			if sheet, r, ok := parseAbsRef(text); ok && s.filterGone(sheet, r) {
				return nil
			}
		}
		out := text
		for _, op := range s.ops {
			out = op.moved(out, "")
		}
		if strings.HasPrefix(name, "_xlnm.") && strings.Contains(out, "#REF!") && !strings.Contains(text, "#REF!") {
			return nil // a print area or titles that lost their cells
		}
		if out == text {
			return m
		}
		return append(append(append([]byte{}, g[1]...), xmlEscape(out)...), g[4]...)
	})
}

var commentAttr = regexp.MustCompile(`(\scomment=")([^"]*)(")`)

// moveRecord brings a record of styling or of a conditional format (its
// ranges, and its name's opening tag, whose comment holds the rule) up to
// the rows as they are now, as relines and growRecords do for the full
// editor. No ranges are given for one a workbook cannot hold.
func (s *StreamEditor) moveRecord(name, ref string, open []byte) (string, []byte) {
	rec := Record{name: name}
	if sheet, _, ok := parseAreas(ref); ok {
		rec.Sheet = sheet
	}
	c := commentAttr.FindSubmatchIndex(open)
	if c != nil {
		if ws, err := words.Texts(html.UnescapeString(string(open[c[4]:c[5]]))); err == nil && len(ws) > 0 {
			rec.Kind, rec.Args = ws[0], ws[1:]
		}
	}
	was := Record{Kind: rec.Kind, Args: rec.Args}.Text()
	edits := s.ruleEdits(rec.Sheet) // one for each of ops
	if rec.Kind == "cond" {
		edits = s.recordEdits(rec, edits)
	}
	for i, op := range s.ops {
		if rec.Kind == "cond" {
			if _, areas, ok := parseAreas(ref); ok { // as its rule goes
				rec.Areas = areas
				if now, ok := edits[i].moveCond(rec); ok {
					rec, ref = now, areasRef(rec.Sheet, now.Areas)
					continue
				}
			}
		}
		if op.kind == 'x' {
			ref = formula.ExtendRangesIn(ref, "", op.sheet, op.from, op.to, op.c1, op.c2)
			continue
		}
		before := ref
		ref = op.moved(ref, "")
		if op.kind == 'i' && rec.Kind == "style" && strings.EqualFold(op.sheet, rec.Sheet) {
			ref = op.insert().record(before, ref)
		}
	}
	if _, areas, ok := parseAreas(ref); ok && len(s.ops) > 0 {
		if rec.Areas = areas; rec.tooLong() != "" {
			if what := rec.lost(); !slices.Contains(s.did, what) {
				s.note(what)
			}
			return "", nil
		}
	}
	if now := (Record{Kind: rec.Kind, Args: rec.Args}).Text(); c != nil && now != was {
		open = append(append(append([]byte{}, open[:c[4]]...), attrEscape(now)...), open[c[5]:]...)
	}
	return ref, open
}

var calcPrEl = regexp.MustCompile(`<calcPr\b[^>]*?(/>|>)`)

// fullCalc tells Excel to recalculate on open, as Editor.Save does.
func fullCalc(b []byte) []byte {
	if loc := calcPrEl.FindIndex(b); loc != nil {
		tag := string(b[loc[0]:loc[1]])
		if strings.Contains(tag, "fullCalcOnLoad=") {
			tag = regexp.MustCompile(`fullCalcOnLoad="[^"]*"`).ReplaceAllString(tag, `fullCalcOnLoad="1"`)
		} else {
			tag = strings.Replace(tag, "<calcPr", `<calcPr fullCalcOnLoad="1"`, 1)
		}
		return append(append(append([]byte{}, b[:loc[0]]...), tag...), b[loc[1]:]...)
	}
	for _, after := range []string{"</definedNames>", "</externalReferences>", "</sheets>"} {
		if i := bytes.Index(b, []byte(after)); i >= 0 {
			i += len(after)
			return append(append(append([]byte{}, b[:i]...), `<calcPr fullCalcOnLoad="1"/>`...), b[i:]...)
		}
	}
	return b
}

// legacyDrawing is the drawing holding a sheet's notes.
func (s *StreamEditor) legacyDrawing(part string) string {
	b, err := s.p.read(part)
	if err != nil {
		return ""
	}
	m := legacyDrawing.FindSubmatch(b)
	if m == nil {
		return ""
	}
	dir := path.Dir(part)
	rels, err := s.p.rels(path.Join(dir, "_rels", path.Base(part)+".rels"), dir)
	if err != nil {
		return ""
	}
	for _, r := range rels {
		if r.ID == string(m[1]) {
			return r.Target
		}
	}
	return ""
}

var commentEl = regexp.MustCompile(`(?s)<comment\b[^>]*\bref="([A-Z]+)([0-9]+)"[^>]*>.*?</comment>`)

// moveComments moves the notes of a sheet with its rows; notes on deleted
// rows go.
func moveComments(b []byte, rowNow func(int) (int, bool)) []byte {
	return commentEl.ReplaceAllFunc(b, func(m []byte) []byte {
		g := commentEl.FindSubmatch(m)
		r, _ := strconv.Atoi(string(g[2]))
		now, ok := rowNow(r)
		if !ok {
			return nil
		}
		if now == r {
			return m
		}
		old := []byte(`ref="` + string(g[1]) + string(g[2]) + `"`)
		return bytes.Replace(m, old, []byte(`ref="`+string(g[1])+strconv.Itoa(now)+`"`), 1)
	})
}

var anchorEl = regexp.MustCompile(`<x:Anchor>([^<]*)</x:Anchor>`)

// shiftNoteShapes moves the note shapes of a drawing with their rows,
// keeping their size; shapes of notes on deleted rows go.
func shiftNoteShapes(b []byte, rowNow func(int) (int, bool)) []byte {
	return noteShape.ReplaceAllFunc(b, func(sh []byte) []byte {
		if !noteType.Match(sh) {
			return sh
		}
		m := shapeRow.FindSubmatch(sh)
		if m == nil {
			return sh
		}
		r, _ := strconv.Atoi(string(m[1]))
		now, ok := rowNow(r + 1)
		if !ok {
			return nil
		}
		d := now - 1 - r
		if d == 0 {
			return sh
		}
		sh = shapeRow.ReplaceAll(sh, []byte("<x:Row>"+strconv.Itoa(now-1)+"</x:Row>"))
		return anchorEl.ReplaceAllFunc(sh, func(a []byte) []byte {
			parts := strings.Split(string(anchorEl.FindSubmatch(a)[1]), ",")
			if len(parts) != 8 {
				return a
			}
			for _, i := range []int{2, 6} {
				if n, err := strconv.Atoi(strings.TrimSpace(parts[i])); err == nil {
					parts[i] = " " + strconv.Itoa(max(0, n+d))
				}
			}
			return []byte("<x:Anchor>" + strings.TrimSpace(strings.Join(parts, ",")) + "</x:Anchor>")
		})
	})
}

// tablePartNow is an Excel table's part with its ranges where they are now
// (see fixTables); false when it is unchanged or gone.
func tablePartNow(t tableSource, rewrites []func(string) string) ([]byte, bool) {
	tn, ok := t.now(rewrites)
	if !ok {
		return nil, false
	}
	rewrites = rewrites[t.from:]
	data, ok := t.partMoved(rewrites)
	if !ok {
		return nil, false
	}
	if tn.totals == 0 && t.totals > 0 {
		data = totalsAttr.ReplaceAll(data, nil)
	}
	data = tn.partFilter(tn.partFormulas(data))
	if bytes.Equal(data, t.xml) {
		return nil, false
	}
	return data, true
}

// panesNow moves a sheet's frozen rows with the rows inserted or deleted
// among them, as Editor.movePanes does.
func (s *StreamEditor) panesNow(sheet string) func([]byte) []byte {
	return func(head []byte) []byte {
		x, y, moved := 0, 0, false
		head = paneEl.ReplaceAllFunc(head, func(tag []byte) []byte {
			t := string(tag)
			if !strings.Contains(t, `state="frozen"`) {
				return tag
			}
			x, y = 0, 0
			if m := ySplitAttr.FindStringSubmatch(t); m != nil {
				f, _ := strconv.ParseFloat(m[1], 64)
				y = int(f)
			}
			if m := xSplitAttr.FindStringSubmatch(t); m != nil {
				f, _ := strconv.ParseFloat(m[1], 64)
				x = int(f)
			}
			if y == 0 {
				return tag
			}
			was := y
			for _, op := range s.ops {
				switch {
				case !strings.EqualFold(op.sheet, sheet):
				case op.kind == 'i':
					y = splitAfter(y, op.at, op.at+op.n-1, true, grid.MaxRows)
				case op.kind == 'd':
					y = splitAfter(y, op.from, op.to, false, grid.MaxRows)
				}
			}
			if y == was {
				return tag
			}
			moved = true
			if y <= 0 && x == 0 {
				return nil
			}
			// As freeze writes it (see Editor.movePanes).
			pane := `<pane`
			if x > 0 {
				pane += ` xSplit="` + strconv.Itoa(x) + `"`
			}
			if y > 0 {
				pane += ` ySplit="` + strconv.Itoa(y) + `"`
			}
			active := map[bool]string{true: "bottomRight", false: "topRight"}[x > 0 && y > 0]
			if x == 0 {
				active = "bottomLeft"
			}
			return []byte(pane + ` topLeftCell="` + grid.CellName(y+1, x+1) + `" activePane="` + active + `" state="frozen"/>`)
		})
		if !moved {
			return head
		}
		return selectionEl.ReplaceAllFunc(head, func(tag []byte) []byte {
			if m := selectionPane.FindSubmatch(tag); m != nil && !paneThere(string(m[1]), x, y) {
				return nil
			}
			return tag
		})
	}
}

var (
	selectionEl   = regexp.MustCompile(`<selection\b[^>]*/>|<selection\b[^>]*>\s*</selection>`)
	selectionPane = regexp.MustCompile(`\spane="([^"]*)"`)
	paneEl        = regexp.MustCompile(`<pane\b[^>]*/>|<pane\b[^>]*>\s*</pane>`)
	ySplitAttr    = regexp.MustCompile(`ySplit="([^"]*)"`)
	xSplitAttr    = regexp.MustCompile(`xSplit="([^"]*)"`)
)

// The document properties holding the results stamp.
const (
	customType = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
	customRel  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
	customXML  = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" +
		`<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"></Properties>`
)

// customProps is the package's custom properties part, if it has one.
func (s *StreamEditor) customProps() (string, bool) {
	rels, err := s.p.rels("_rels/.rels", "")
	if err != nil {
		return "", false
	}
	for _, r := range rels {
		if strings.HasSuffix(r.Type, "/custom-properties") {
			if _, err := s.p.read(r.Target); err == nil {
				return r.Target, true
			}
		}
	}
	return "", false
}

func addCustomType(b []byte) []byte {
	return bytes.Replace(b, []byte("</Types>"), []byte(`<Override PartName="/docProps/custom.xml" ContentType="`+customType+`"/></Types>`), 1)
}

func addCustomRel(b []byte) []byte {
	return bytes.Replace(b, []byte("</Relationships>"), []byte(`<Relationship Id="rIdSheetsCustom" Type="`+customRel+`" Target="docProps/custom.xml"/></Relationships>`), 1)
}

var (
	stampProp = regexp.MustCompile(`(?s)(<property\b[^>]*\bname="` + regexp.QuoteMeta(stampName) + `"[^>]*>\s*<vt:lpwstr>)[^<]*(</vt:lpwstr>)`)
	pidAttr   = regexp.MustCompile(`\bpid="(\d+)"`)
)

// setStamp writes the results stamp into the custom properties, with the
// results it does not vouch for.
func setStamp(b []byte, stamp, unsure string) []byte {
	return stampWith(b, stamp, unsure, stampNow)
}
func stampWith(b []byte, stamp, unsure, version string) []byte {
	stamp = string(xmlEscape(strings.TrimSpace(version + stamp + " " + unsure)))
	if stampProp.Match(b) {
		return stampProp.ReplaceAll(b, []byte("${1}"+strings.ReplaceAll(stamp, "$", "$$")+"${2}"))
	}
	pid := 1
	for _, m := range pidAttr.FindAllSubmatch(b, -1) {
		n, _ := strconv.Atoi(string(m[1]))
		pid = max(pid, n)
	}
	prop := fmt.Sprintf(`<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="%d" name="%s"><vt:lpwstr>%s</vt:lpwstr></property></Properties>`, pid+1, stampName, stamp)
	if bytes.Contains(b, []byte("</Properties>")) {
		return bytes.Replace(b, []byte("</Properties>"), []byte(prop), 1)
	}
	return bytes.Replace(b, []byte("/>"), []byte(">"+prop), 1) // <Properties .../>
}

// cellFormats works out the format of each written cell that changes: the
// number formats cells are given, then the recorded styling over written
// cells that were empty, in the record's order. The style book is nil when
// no format changes.
func (s *StreamEditor) cellFormats(stylesPart, themePart string) (map[string]*newLooks, *styleBook, error) {
	var recs []Record
	if s.facts != nil {
		recs = s.facts.recs
	} else if rs, _, err := rawRecords(s.data); err == nil {
		recs = rs
	}
	looks := map[string][]styled{} // lower-cased sheet → recorded looks, where they are now
	for _, rec := range recs {
		if rec.Kind != "style" {
			continue
		}
		l, err := ParseLook(rec.Args)
		if err != nil || !l.CellStyle() {
			continue
		}
		var areas []grid.Range
		for _, a := range rec.Areas {
			if x, ok := s.area(rec.Sheet, a, true); ok {
				areas = append(areas, x)
			}
		}
		k := strings.ToLower(rec.Sheet)
		looks[k] = append(looks[k], styled{l, areas})
	}
	out := map[string]*newLooks{}
	var dates dateFormulas
	current := map[string]map[[2]int]int{}
	s.typed, s.own, s.looks = map[cellKey]int{}, map[cellKey]int{}, nil
	s.beyond, s.apart, s.kept = map[cellKey]ApartKind{}, nil, nil
	var sb *styleBook
	fail := func(err error) (map[string]*newLooks, *styleBook, error) {
		if sb != nil {
			sb.close()
		}
		return nil, nil, err
	}
	for _, sh := range s.wb.Sheets {
		k := strings.ToLower(sh.Name)
		edits, specs := s.edits[k], s.specs[k]
		if len(edits)+len(specs) == 0 {
			continue
		}
		// Cells written that were empty (recorded styling reaches them),
		// and the rows as opened whose looks are asked for.
		fresh := map[[2]int]bool{}
		want := map[int]bool{}
		order := make([][2]int, 0, len(edits))
		then := func(row int) int {
			if r, ok := s.rowThen(sh.Name, row); ok {
				return r
			}
			return 0
		}
		for pos, e := range edits {
			if !s.laysOut && e.v.Entered {
				dates.typed(cellKey{k, pos[0], pos[1]}, e.v)
			}
			order = append(order, pos)
			r := then(pos[0])
			if r > 0 {
				want[r] = true
			}
			if !e.v.IsEmpty() {
				was := grid.Cell{}
				if r > 0 {
					was = sh.Get(r, pos[1])
				}
				if was.IsEmpty() {
					fresh[pos] = true
				}
			}
			if !e.fresh || specs[pos[0]] != nil {
				continue
			}
			for up := 1; up <= inheritRows; up++ {
				r := then(pos[0] - up)
				if r == 0 {
					break
				}
				// As xfs.inheritLook goes up: past a cell left out, for a
				// row appended.
				if c := sh.Get(r, pos[1]); c.IsEmpty() && (!s.appended[k].Contains(pos[0], pos[1]) || rowKind(sh, r, grid.MaxCols) == rowEmptyKind) {
					break
				}
				want[r] = true
			}
		}
		sort.Slice(order, func(i, j int) bool { return edits[order[i]].seq < edits[order[j]].seq })
		for _, sp := range specs {
			for _, r := range append([]int{sp.src}, sp.with...) {
				if r > 0 {
					want[r] = true
				}
			}
		}
		inserted := newRows{sheet: sh.Name, rows: map[int]bool{}, last: s.usedNow(sh.Name).C2, header: headerOf(s.tablesNow(sh.Name)),
			kind: func(row int) int { return rowKind(sh, then(row), grid.MaxCols) }}
		for row, sp := range specs {
			if sp.c2 == 0 {
				inserted.rows[row] = true
			}
		}
		for row := range inserted.rows {
			for _, by := range []int{row - 1, row + 1} {
				if r := then(by); r > 0 {
					want[r] = true
				}
			}
		}
		used := s.usedNow(sh.Name)
		var under []styled // looks reaching written cells
		for _, st := range looks[k] {
			reaches := false
			for i, a := range st.areas {
				a = clip(a, used)
				st.areas[i] = a
				for pos := range fresh {
					if a.Contains(pos[0], pos[1]) {
						reaches = true
					}
				}
			}
			if reaches {
				under = append(under, st)
			}
		}
		pl, err := s.readLooks(sh.Name, want)
		if err != nil {
			return fail(err)
		}
		if pl.plain(want) && len(under) == 0 && !formatted(edits) {
			// Nothing to take, and nothing given.
			for pos, e := range edits {
				if e.fresh {
					s.typed[cellKey{k, pos[0], pos[1]}] = -1
				}
			}
			rows := map[int]string{}
			for row, sp := range specs {
				if a := sp.levelAttr(); a != "" {
					rows[row] = a
				}
			}
			if len(rows) > 0 {
				out[k] = &newLooks{rows: rows}
			}
			continue
		}
		if sb == nil {
			if sb, err = s.styleBook(stylesPart, themePart); err != nil {
				return nil, nil, err
			}
		}
		x := sb.x
		nl := &newLooks{styles: map[[2]int]string{}, cells: map[[2]int]*streamCell{}, rows: map[int]string{}}
		out[k] = nl
		cur, start := map[[2]int]int{}, map[[2]int]int{}
		type settled struct {
			cells map[int]int
			attrs string
		}
		looked := map[*rowSpec]settled{}
		for row, sp := range specs {
			l, ok := looked[sp]
			if !ok {
				l.cells, l.attrs = x.specLook(pl, sp)
				l.attrs += sp.levelAttr()
				looked[sp] = l
			}
			if l.attrs != "" {
				nl.rows[row] = l.attrs
			}
			r := then(row)
			for c, id := range l.cells {
				if was := sh.Get(r, c); r > 0 && !was.IsEmpty() {
					continue
				}
				pos := [2]int{row, c}
				if e := edits[pos]; e == nil {
					nl.cells[pos] = &streamCell{}
				}
				cur[pos] = id
				nl.styles[pos] = strconv.Itoa(id)
			}
		}
		appended := s.appended[k]
		var apart []Apart
		for _, pos := range order {
			e := edits[pos]
			r := then(pos[0])
			id, ok := cur[pos]
			if !ok {
				switch {
				case specs[pos[0]] != nil && r == 0:
					id = pl.col(pos[1])
				default:
					id = pl.at(r, pos[1])
				}
			}
			start[pos] = id
			if e.fresh {
				took := -1
				if s.own[cellKey{k, pos[0], pos[1]}] = id; x.isPlain(id) { // said so, under a column that has a look
					s.own[cellKey{k, pos[0], pos[1]}] = 0
				}
				if specs[pos[0]] != nil {
					if id != 0 && (ok || r == 0) { // else its own, as the file had it
						took = id
					}
				} else if x.isPlain(id) {
					if look, beyond := s.inherited(x, sh, pl, cur, pos, appended.Contains(pos[0], pos[1]), e.v.Formula != ""); look != 0 {
						id, took = look, look
						if beyond != "" {
							s.beyond[cellKey{k, pos[0], pos[1]}] = beyond
						}
						if a, ok := x.lookApart(sh.Name, pos[0], pos[1], id, beyond, e.v.Formula, s.wb, s.openedAt(sh)); ok && !s.laysOut {
							apart = append(apart, a)
						}
					}
				}
				s.typed[cellKey{k, pos[0], pos[1]}] = took
			}
			if _, ok := x.textUnder(id, e.v, s.wb.Date1904); ok && !s.laysOut {
				return fail(errUpgrade) // it is text (see Auto.full)
			}
			for _, f := range e.fmts {
				if id, err = x.typed(id, f, sb.numFmt); err != nil {
					return fail(err)
				}
			}
			cur[pos] = id
		}
		as := map[[2]int]int{} // the looks before recorded styling is laid over
		for _, a := range apart {
			as[[2]int{a.Row, a.Col}] = cur[[2]int{a.Row, a.Col}]
		}
		codes := map[[2]int]string{}
		if len(under) > 0 {
			for pos := range fresh {
				codes[pos] = x.code(cur[pos])
			}
		}
		at := inOrder(fresh) // the styles made are numbered as they come
		for _, st := range under {
			for _, a := range st.areas {
				for _, pos := range at {
					if !a.Contains(pos[0], pos[1]) {
						continue
					}
					var edges uint8
					if pos[0] == a.R1 {
						edges |= edgeTop
					}
					if pos[0] == a.R2 {
						edges |= edgeBottom
					}
					if pos[1] == a.C1 {
						edges |= edgeLeft
					}
					if pos[1] == a.C2 {
						edges |= edgeRight
					}
					l := st.look
					if cur[pos], err = sb.look(cur[pos], &l, edges); err != nil {
						return fail(err)
					}
				}
			}
		}
		for pos := range fresh { // see Editor.settleOwn
			if len(under) > 0 && x.code(cur[pos]) != codes[pos] {
				if cur[pos], err = x.typedUnder(cur[pos], edits[pos].v.Fmt, sb.numFmt); err != nil {
					return fail(err)
				}
			}
		}
		for _, a := range apart {
			if pos := [2]int{a.Row, a.Col}; x.key(cur[pos]) == x.key(as[pos]) { // else styled otherwise
				s.apart = append(s.apart, a)
			}
		}
		opened := s.openedAt(sh)
		for _, pos := range order {
			v := edits[pos].v
			if v.Fmt.Kind == grid.General && x.hides(cur[pos]).how == hidesNothing {
				continue
			}
			if was, ok := opened(pos[0], pos[1]); ok && heldAlready(*was, v) {
				continue
			}
			stayed := cur[pos] == start[pos] || x.code(cur[pos]) == x.code(start[pos])
			if s.laysOut { // for the full editor to tell (see Auto.full)
				s.written[cellKey{k, pos[0], pos[1]}] = stayed
			} else if a, ok := x.notShown(sh.Name, pos[0], pos[1], cur[pos], v, stayed, s.wb.Date1904); ok {
				s.kept = append(s.kept, a)
			}
		}
		for pos := range edits {
			if cur[pos] != start[pos] {
				nl.styles[pos] = strconv.Itoa(cur[pos])
			}
		}
		inserted.style = func(row, col int) int {
			if id, ok := cur[[2]int{row, col}]; ok {
				return id
			}
			if r := then(row); r > 0 {
				return pl.at(r, col)
			}
			return pl.col(col)
		}
		heads := inserted.headed(x)
		s.looks = append(s.looks, heads...)
		current[k] = cur
		sb.changed = sb.changed || x.changed
	}
	var err error
	if sb, err = s.formatDates(dates, current, out, sb); err != nil {
		return fail(err)
	}
	for _, sh := range s.wb.Sheets {
		k := strings.ToLower(sh.Name)
		if edits := s.edits[k]; len(edits) > 0 {
			s.noteLooks(sh, edits, func(row, col int) string {
				if current[k] == nil {
					return "General"
				}
				return sb.x.code(current[k][[2]int{row, col}])
			})
		}
	}
	return out, sb, nil
}

// filterGone tells whether a sheet's filter over r goes with rows deleted:
// excelize removes a filter whose header row is deleted, and shows the
// rows it hid.
func (s *StreamEditor) filterGone(sheet string, r grid.Range) bool {
	for _, op := range s.ops {
		if !strings.EqualFold(op.sheet, sheet) {
			continue
		}
		switch op.kind {
		case 'd':
			if op.from <= r.R1 && r.R1 <= op.to {
				return true
			}
		}
		x, ok := s.areaOp(r, op)
		if op.kind == 'x' || !ok {
			if !ok {
				return true
			}
			continue
		}
		r = x
	}
	return false
}

// follower brings a sheet's parts, or with "" those of none, up to the rows
// as they are now.
func (s *StreamEditor) follower(sheet string) *follower {
	w := &follower{home: sheet}
	for _, op := range s.ops {
		w.add(followStep{refs: op.ranges, cells: func(f string) string { return op.moved(f, "") }, lines: op.kind != 'x'})
	}
	return w
}
