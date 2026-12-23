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
	// Put: a command brought the cells of Src, on Sheet, and chose where: rows
	// added below a table, the rows of a query. Holds stands for what they are,
	// where another run of the command may bring others.
	// Into are the columns those of its input went to.
	Put   bool
	Holds string
	Into  []int
	// Kept: a command made again wrote the cells of Src, on Sheet, where they
	// stood, for it was about From, on FromSheet, that stood beside rows that
	// were sorted and is of none of them.
	Kept      bool
	From      grid.Range
	FromSheet string
	// First and Last are the columns out to which the rows of Src hold nothing
	// beside it, of what was sorted or put: 1 and grid.MaxCols where they hold
	// nothing else at all. What is written there later belongs to those rows.
	First, Last int
}

// recordOp notes a change of rows, columns or sheets.
func (e *Editor) recordOp(op LineOp) {
	e.lineOps = append(e.lineOps, op)
	e.went = append(e.went, Went{LineOp: op})
}

func (e *Editor) recordSort(sheet string, r grid.Range, to []int) {
	e.went = append(e.went, wentSorted(e.wb.Sheet(sheet), sheet, r, to))
}

func wentSorted(sh *grid.Sheet, sheet string, r grid.Range, to []int) Went {
	w := Went{LineOp: LineOp{Sheet: sheet, Src: r}, Sorted: true, Rows: to}
	if sh != nil {
		w.First, w.Last = sh.Beside(r)
	}
	return w
}

func (e *Editor) recordSheet(name, copied string) {
	e.went = append(e.went, Went{LineOp: LineOp{Sheet: copied}, New: name})
}

// CellAt is a cell, its sheet in small letters.
type CellAt struct {
	Sheet    string
	Row, Col int
}
