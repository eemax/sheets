package xlsx

import (
	"archive/zip"
	"bytes"
	"maps"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Rows put in or taken out of a held workbook, without the rows of its file: the
// streaming editor writes the package it is given without them, and so of the rows only
// those it makes or writes to, which are read back; the others are moved in memory.

// thinly gives the next version of what was planned without writing the file; nil where
// the file has to be written.
func (s *StreamEditor) thinly(by *Thin, pl *savePlan) (*State, error) {
	if by == nil || by.Why() != "" || s.st == nil || s.filtered != nil || s.sorted != nil && s.sorted.thin == nil {
		return nil, nil
	}
	if s.res != nil && s.res.clocked {
		return nil, nil // made again, it might come further, or less far
	}
	var r *thinRows
	var data []byte
	if o := s.sorted; o != nil {
		r, data = o.thin.rows, o.thin.data
		o.put(s.wb.Sheet(o.sheet))
	} else {
		var err error
		if r, _, data, err = openThin(s.st, by); r == nil {
			return nil, err
		}
	}
	for _, op := range s.ops {
		f := s.wb.Sheet(op.sheet).Filter
		if op.kind == 'd' && f.R1 > 0 && s.filterGone(op.sheet, f) {
			by.whole("a filter's header row goes, and with it the filter")
			return nil, errThin
		}
		switch t := r.sheet(op.sheet); op.kind {
		case 'i':
			t.putRows(op.at, op.n)
		case 'd':
			t.takeRows(op.from, op.to)
		}
	}
	plan := *pl
	plan.looks = map[string]*newLooks{}
	made, at := map[string]map[int]bool{}, map[string]map[[2]int]bool{}
	for _, sh := range s.wb.Sheets {
		k := strings.ToLower(sh.Name)
		nl, edits := pl.looks[k], s.edits[k]
		if nl == nil && len(edits) == 0 {
			continue
		}
		if nl == nil {
			nl = &newLooks{}
		}
		plan.looks[k], made[k], at[k] = r.sheet(sh.Name).settled(nl, edits)
	}
	w := *s
	w.st, w.facts, w.known, w.loose, w.unsettled = nil, nil, nil, true, true
	if o := s.sorted; o != nil {
		own := *o
		own.part, own.was = o.thin.part, o.thin.part
		w.sorted = &own
	}
	if err := w.openZip(data); err != nil {
		return nil, err
	}
	buf, err := w.write(&plan)
	if err != nil {
		return nil, err
	}
	list, err := allParts(buf)
	if err != nil {
		return nil, err
	}
	if err := s.overlay(r, list, made, at); err != nil {
		return nil, err
	}
	r.noTime(s.res.clocked)
	since := madeSince{dims: map[string]grid.Range{}, unsure: unsureText(s.res.unsure)}
	for _, op := range s.ops {
		s.extent[strings.ToLower(op.sheet)] = s.extent[strings.ToLower(op.sheet)]
	}
	for _, zp := range list {
		for name, part := range s.parts {
			if _, written := s.extent[strings.ToLower(name)]; !written || !strings.EqualFold(part, zp.name) {
				continue
			}
			if m := dimensionEl.Find(zp.data); m != nil {
				if ref, ok := plainAttr(m, "ref"); ok {
					since.dims[strings.ToLower(name)], _ = grid.ParseRange(string(ref))
				}
			}
		}
	}
	return r.version(list, data, s.res.results, nil, trailOf(s.wentTo()), since)
}

// stands tells whether the file has something of a row.
func (s *thinSheet) stands(row int) bool {
	l := s.look(row)
	return l.style >= 0 || l.height != "" || len(l.cells) > 0 || s.sh.RowLen(row) > 0 || s.lineState(row) != lineState{} || s.fitted(row) || s.sh.RowFlat(row)
}

func (s *thinSheet) fitted(row int) bool {
	return slices.ContainsFunc(s.sizes, func(z RowSize) bool { return z.From <= row && row <= z.To })
}

// settled has every cell written into a row there is say the style it ends with, as the
// rows left out cannot tell which it had. made are the rows there are not yet, and at all
// that is written.
func (s *thinSheet) settled(nl *newLooks, edits map[[2]int]*streamCell) (out *newLooks, made map[int]bool, at map[[2]int]bool) {
	out = &newLooks{styles: maps.Clone(nl.styles), cells: nl.cells, rows: map[int]string{}}
	if out.styles == nil {
		out.styles = map[[2]int]string{}
	}
	made, at = map[int]bool{}, map[[2]int]bool{}
	for row, attrs := range nl.rows {
		if !s.stands(row) {
			made[row], out.rows[row] = true, attrs
		}
	}
	for _, cells := range []map[[2]int]*streamCell{nl.cells, edits} {
		for pos := range cells {
			if at[pos] = true; !s.stands(pos[0]) {
				made[pos[0]] = true
				continue
			}
			l := s.look(pos[0])
			if out.styles[pos] != "" {
				continue
			}
			if pos[1] <= len(l.cells) && l.cells[pos[1]-1] >= 0 {
				out.styles[pos] = strconv.Itoa(int(l.cells[pos[1]-1]))
			} else if l.style >= 0 {
				out.styles[pos] = strconv.Itoa(int(l.style))
			}
		}
	}
	return out, made, at
}

func allParts(data []byte) ([]zipPart, error) {
	p, _, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	list := make([]zipPart, 0, len(zr.File))
	for _, zf := range zr.File {
		b, err := p.read(zf.Name)
		if err != nil {
			return nil, err
		}
		list = append(list, zipPart{name: zf.Name, data: b})
	}
	return list, nil
}

// overlay puts what the editor wrote into the rows: the formulas as they follow the rows
// moved, the cells it wrote and the rows it made, as they read in the parts.
func (s *StreamEditor) overlay(r *thinRows, list []zipPart, made map[string]map[int]bool, at map[string]map[[2]int]bool) error {
	p := pkgOf(list)
	p.withLooks = true
	wb, lays, _, err := p.parse()
	if err != nil {
		return err
	}
	for _, sh := range s.wb.Sheets {
		k := strings.ToLower(sh.Name)
		t, now, lay := r.sheet(sh.Name), wb.Sheet(sh.Name), lays[sh.Name]
		if now == nil || lay == nil || lay.looks == nil || len(wb.Formats) < len(r.was.Formats) {
			r.whole("what was written does not read as it was")
			return errThin
		}
		if len(s.ops) > 0 || s.sorted != nil {
			t.rewrite(s, sh.Name, s.expand[k])
		}
		looks := lay.looks.flat()
		lookOf := func(row int) lineLook {
			if row <= len(looks.rows) {
				return looks.rows[row-1]
			}
			return lineLook{style: -1}
		}
		if len(made[k]) > 0 {
			t.ownList()
		}
		for row := range made[k] {
			l := lookOf(row)
			for len(t.looks) < row {
				t.looks = append(t.looks, lineLook{style: -1})
			}
			t.looks[row-1] = lineLook{style: l.style, height: l.height, cells: slices.Clone(l.cells)}
			t.mark(row, ownLooksOf)
			for col := 1; col <= now.RowLen(row); col++ {
				t.set(row, col, now.Get(row, col))
			}
			if level := now.Outline.LevelOf(false, row); level > 0 {
				t.setLine(row, lineState{level: level})
			}
		}
		for pos := range at[k] {
			if made[k][pos[0]] {
				continue
			}
			id, l := int32(-1), lookOf(pos[0])
			if pos[1] <= len(l.cells) {
				id = l.cells[pos[1]-1]
			}
			t.ownLook(pos[0], pos[1]).cells[pos[1]-1] = id
			t.set(pos[0], pos[1], now.Get(pos[0], pos[1]))
		}
		t.restyled = false // read with their formats
	}
	return nil
}

// rewrite has the formulas of a sheet follow the rows moved; whole, those filled down are
// written out each with its own.
func (s *thinSheet) rewrite(ed *StreamEditor, sheet string, whole bool) {
	var at [][2]int
	s.sh.Each(s.sh.Used(), func(row, col int, c *grid.Cell) {
		if c.Formula != "" {
			at = append(at, [2]int{row, col})
		}
	})
	now := make([]grid.Cell, len(at))
	sideBySideIn(len(at), 1024, func(from, to int) {
		for i := from; i < to; i++ {
			c := *s.sh.At(at[i][0], at[i][1])
			c.Formula = ed.rewrite(c.Formula, sheet)
			if whole && c.Shared {
				c.Shared, c.Unprefixed = false, false
				c.Formula = formula.FromFile(formula.ToFile(c.Formula))
			}
			now[i] = c
		}
	})
	for i, pos := range at {
		if was := s.sh.At(pos[0], pos[1]); *was != now[i] {
			if !s.mark(pos[0], ownCellsOf) {
				s.sh.OwnRow(pos[0])
			}
			*s.sh.At(pos[0], pos[1]) = now[i]
		}
	}
}
