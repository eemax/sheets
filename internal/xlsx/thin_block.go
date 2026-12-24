package xlsx

import (
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// blockPut writes the plain cells of a block on a sheet whose rows are in memory: put
// says for one cell what is done, in ten calls that each look the cell up by its name.
// Of a whole column that is most of the time. A plain cell holds a value and a look,
// and nothing stands where it goes that has to be taken off with more care.
type blockPut struct {
	e           *Editor
	s           *thinSheet
	key         string  // the sheet's name in small letters
	apart       CellSet // cells with a note or a link
	what        pasteWhat
	ext         grid.Range // the sheet reaches so far, for what was put
	looked, not bool       // notes and links were found; they are too many to list
	asked       bool       // links were looked for
	bare        int        // the style of a cell that is to have none, where a row or column has one
}

// blockPut gives nil where every cell goes through put.
func (e *Editor) blockPut(sheet string, what pasteWhat) (*blockPut, error) {
	if what.numFmt || what.borders || what.look || !what.contents && !what.formats {
		return nil, nil
	}
	if e.thin == nil {
		return nil, nil
	}
	s := e.thin.sheet(sheet)
	if s == nil || len(e.patches.errorCells[sheet])+len(e.patches.dynamic[sheet])+len(e.legacyArrays())+len(e.typedAs)+len(e.spilled) > 0 {
		return nil, nil
	}
	for _, lay := range e.layouts {
		if lay != nil && lay.valueMeta {
			return nil, nil
		}
	}
	if lay := e.layouts[sheet]; lay != nil && len(lay.spills) > 0 {
		return nil, nil
	}
	return &blockPut{e: e, s: s, key: strings.ToLower(sheet), what: what, bare: -1}, nil
}

// ready finds the merged cells and those with a note or a link, once a cell is to be put: asking marks the
// sheet for writing. It gives false where every cell goes through put.
func (b *blockPut) ready() (bool, error) {
	if b.looked {
		return !b.not, nil
	}
	b.looked = true
	b.e.f.on(b.s.sh.Name)
	if b.s.first(b.e.f, 1, 1); len(b.s.merges) > 0 {
		b.not = true
		return false, nil
	}
	if b.what.notes {
		cs, err := b.e.f.beside().GetComments(b.s.sh.Name)
		if err != nil {
			return false, err
		}
		for _, c := range cs {
			if row, col, ok := grid.ParseCell(c.Cell); ok {
				b.apart.Add(row, col)
			}
		}
	}
	if b.what.links {
		at, err := b.e.f.beside().GetHyperLinkCells(b.s.sh.Name, "")
		if err != nil {
			return false, err
		}
		for _, cell := range at {
			r, err := grid.ParseRange(cell)
			if err != nil || r.Rows()*r.Cols() > 1<<16 {
				b.not = true
				return false, nil
			}
			for row := r.R1; row <= r.R2; row++ {
				for col := r.C1; col <= r.C2; col++ {
					b.apart.Add(row, col)
				}
			}
		}
	}
	return true, nil
}

// put writes the cell as Editor.put does, or tells that it is none of the plain ones.
func (b *blockPut) put(row, col int, h *taken, text string) (bool, error) {
	if b == nil || text != "" || h.note != nil || h.link != nil {
		return false, nil
	}
	if ok, err := b.ready(); !ok || b.apart.Has(row, col) {
		return err != nil, err
	}
	e, s := b.e, b.s
	if b.what.links && !b.asked { // once, as for each cell: it leaves its mark in the sheet
		b.asked = true
		if err := e.f.beside().SetCellHyperLink(s.sh.Name, grid.CellName(row, col), "", "None"); err != nil {
			return true, err
		}
	}
	var look int
	var err error
	if b.what.contents {
		v := grid.Cell{Kind: h.cell.Kind}
		switch v.Kind {
		case grid.Empty:
		case grid.Text:
			if len(h.cell.Text) > maxCellText || strings.Contains(h.cell.Text, "_x") || grid.EscapedText(h.cell.Text) != h.cell.Text {
				return false, nil
			}
			v.Text = h.cell.Text
		case grid.Number:
			if v.Num = h.cell.Num; v.Num-v.Num != 0 {
				return false, nil
			}
		case grid.Bool:
			v.Bool = h.cell.Bool
		default:
			return false, nil
		}
		was := s.sh.At(row, col)
		if was != nil && (was.Formula != "" || was.Shared) {
			return false, nil
		}
		k := cellKey{b.key, row, col}
		if !e.changed.has(k) {
			if was == nil || was.IsEmpty() || was.Kind == grid.Text && was.Text == "" {
				e.wasEmpty.add(k, s.sh.Name)
			} else {
				e.wasEmpty.drop(k)
			}
		}
		if look, err = s.styleOf(e.f, row, col); err != nil {
			return true, err
		}
		s.set(row, col, v)
		e.touchKey(k, s.sh.Name)
		if !v.IsEmpty() && !b.ext.Contains(row, col) {
			e.grow(s.sh.Name, grid.Range{R1: row, C1: col, R2: row, C2: col})
			b.ext = e.extent[s.sh.Name]
		}
	}
	at := grid.Range{R1: row, C1: col, R2: row, C2: col}
	switch {
	case !b.what.formats:
		s.style(at, int32(look))
		return true, nil
	case h.style != 0:
		if err := e.f.isStyle(h.style); err != nil {
			return true, err
		}
		s.style(at, int32(h.style))
		return true, nil
	}
	if b.what.contents {
		s.style(at, int32(look))
	}
	if e.xfsNow().ok(0) {
		s.style(at, 0)
	}
	if look, err = s.styleOf(e.f, row, col); err != nil || look == 0 {
		return true, err
	}
	if b.bare < 0 {
		b.bare = e.xfsNow().plain()
	}
	s.style(at, int32(b.bare))
	return true, nil
}
