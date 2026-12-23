package xlsx

import "github.com/eemax/sheets/internal/grid"

// Went is one step of where an edit put a workbook's cells, in the order made:
// a change of lines (LineOp, cells cut and pasted and sheets renamed or
// deleted among them), rows sorted, or a sheet made. The change report needs
// only the first (it judges a sort by its results); who holds a workbook asks
// where every cell went (see the package sheets, Way).
type Went struct {
	LineOp
	// New is a sheet made: as a copy of Sheet, when that is given.
	New string
	// Sorted: the rows of Src on Sheet were sorted, the row at offset i going
	// to offset Rows[i].
	Sorted bool
	Rows   []int
}

// recordOp notes a change of rows, columns or sheets.
func (e *Editor) recordOp(op LineOp) {
	e.lineOps = append(e.lineOps, op)
	e.went = append(e.went, Went{LineOp: op})
}

func (e *Editor) recordSort(sheet string, r grid.Range, to []int) {
	e.went = append(e.went, Went{LineOp: LineOp{Sheet: sheet, Src: r}, Sorted: true, Rows: to})
}

func (e *Editor) recordSheet(name, copied string) {
	e.went = append(e.went, Went{LineOp: LineOp{Sheet: copied}, New: name})
}

// CellAt is a cell, its sheet in small letters.
type CellAt struct {
	Sheet    string
	Row, Col int
}
