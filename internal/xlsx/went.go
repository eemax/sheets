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
	// TableSort: an Excel table gave these rows explicit column boundaries
	// at the time of the sort, even if it was later made a plain range.
	TableSort bool
	// Put: a command brought the cells of Src, on Sheet, and chose where: rows
	// added below a table, the rows of a query. Holds stands for what they are,
	// where another run of the command may bring others.
	// Into are the columns those of its input went to.
	Put   bool
	Holds string
	Into  []int
	// First and Last are the columns out to which the rows of Src hold nothing
	// beside it, of what was sorted or put: 1 and grid.MaxCols where they hold
	// nothing else at all. What is written there later belongs to those rows.
	First, Last int
	// Held are the cells beside those rows that held something, and stayed: runs
	// down a column, {column, first row, last row}.
	Held [][3]int
}

// Beside notes what stands beside the rows of Src.
func (w *Went) Beside(sh *grid.Sheet) {
	w.First, w.Last = sh.Beside(w.Src)
	w.Held = sh.Held(w.Src)
}

// recordOp notes a change of rows, columns or sheets.
func (e *Editor) recordOp(op LineOp) {
	if w := e.patches.follow[op.Sheet]; w != nil && op.Cols && op.N != 0 {
		if w.columns == 0 || op.At < w.columns {
			w.columns = op.At
		}
	}
	e.lineOps = append(e.lineOps, op)
	e.given = op.MoveGiven(e.given)
	e.went = append(e.went, Went{LineOp: op})
}

func (e *Editor) recordSort(sheet string, r grid.Range, to []int) {
	if err := e.changeObjects(sheet, objectEdit{src: r, rows: to}); err != nil {
		e.warnings = append(e.warnings, "drawings did not follow sorted rows in "+grid.FormatRef(sheet, r)+": "+err.Error())
	}
	e.went = append(e.went, wentSorted(e.wb.Sheet(sheet), sheet, r, to))
}

func wentSorted(sh *grid.Sheet, sheet string, r grid.Range, to []int) Went {
	w := Went{LineOp: LineOp{Sheet: sheet, Src: r}, Sorted: true, Rows: to}
	if sh != nil {
		w.Beside(sh)
		if t := sh.TableAt(r); t != nil {
			w.TableSort = t.Range.C1 == r.C1 && t.Range.C2 == r.C2 && t.Range.Intersect(r) == r
		}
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
