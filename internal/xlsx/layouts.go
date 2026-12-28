package xlsx

import (
	"bytes"
	"cmp"
	"encoding/binary"
	"encoding/gob"
	"slices"

	"github.com/eemax/sheets/internal/grid"
)

// The layouts of a workbook kept parsed in the cache, ahead of its cells: the
// full editor starts from them, and would read every sheet again for them.

// keptLayout is a layout as it is kept, and keptTable a table of it.
type keptLayout struct {
	Drawing, Conds, Styled, ValueMeta, Extra bool
	Extension                                string

	Cells  []grid.Range
	Rows   []int
	Spills map[[2]int]grid.Range
	Tables []keptTable
}

type keptTable struct {
	Part, Name      string
	Ref             grid.Range
	Headers, Totals int
	Filter, Choice  bool
	XML             []byte
}

// encodeLayouts is what goes ahead of a workbook's cells: whether a result is
// pending, then the layouts and how long they are.
func encodeLayouts(pending bool, lays map[string]*layout) ([]byte, error) {
	kept := map[string]keptLayout{}
	for name, l := range lays {
		k := keptLayout{Drawing: l.drawing, Conds: l.conds, Styled: l.styled, ValueMeta: l.valueMeta, Extra: l.extra, Extension: l.extension, Cells: l.styledCells(), Rows: l.rows, Spills: l.spills}
		for _, t := range l.tables {
			k.Tables = append(k.Tables, keptTable{t.part, t.name, t.ref, t.headers, t.totals, t.filter, t.choice, t.xml})
		}
		kept[name] = k
	}
	var b bytes.Buffer
	if err := gob.NewEncoder(&b).Encode(kept); err != nil {
		return nil, err
	}
	out := []byte{0}
	if pending {
		out[0] = 1
	}
	return append(binary.AppendUvarint(out, uint64(b.Len())), b.Bytes()...), nil
}

// cutLayouts takes what encodeLayouts wrote off the front.
func cutLayouts(b []byte) (pending bool, lays, rest []byte, ok bool) {
	if len(b) == 0 {
		return false, nil, nil, false
	}
	n, w := binary.Uvarint(b[1:])
	if w <= 0 || n > uint64(len(b)-1-w) {
		return false, nil, nil, false
	}
	at := 1 + w
	return b[0] == 1, b[at : at+int(n)], b[at+int(n):], true
}

// decodeLayouts reads the layouts kept, nil when they are damaged.
func decodeLayouts(b []byte) map[string]*layout {
	var kept map[string]keptLayout
	if gob.NewDecoder(bytes.NewReader(b)).Decode(&kept) != nil {
		return nil
	}
	lays := map[string]*layout{}
	for name, k := range kept {
		l := &layout{drawing: k.Drawing, conds: k.Conds, styled: k.Styled, valueMeta: k.ValueMeta, extra: k.Extra, extension: k.Extension, cells: k.Cells, jumbled: !slices.IsSortedFunc(k.Cells, func(a, b grid.Range) int { return cmp.Compare(a.R1, b.R1) }), rows: k.Rows, spills: k.Spills}
		if l.spills == nil {
			l.spills = map[[2]int]grid.Range{}
		}
		for _, t := range k.Tables {
			l.tables = append(l.tables, tablePart{part: t.Part, name: t.Name, ref: t.Ref, headers: t.Headers, totals: t.Totals, filter: t.Filter, choice: t.Choice, xml: t.XML})
		}
		lays[name] = l
	}
	return lays
}
