package sheets

import (
	"crypto/sha256"
	"encoding/binary"
	"encoding/hex"
	"fmt"
	"math"
	"slices"
	"strconv"
	"sync"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// The mark of a version is made of its rows' marks, and most rows are those of the
// version marked before it: only the others are gone through.

// markedByRows begins a mark made so.
const markedByRows = "r1:"

// lastMarked is what the versions of a workbook keep of the one marked last.
type lastMarked struct {
	mu     sync.Mutex
	sheets map[string]markedRows
}

type markedRows struct {
	sh   *grid.Sheet
	rows [][16]byte // zero for one that holds nothing
}

func (w *Workbook) markOf() string {
	wb, err := w.grid()
	if err != nil {
		must(err)
		return ""
	}
	w.values.Lock()
	if w.values.marked == nil {
		w.values.marked = &lastMarked{}
	}
	last := w.values.marked
	w.values.Unlock()
	last.mu.Lock()
	was := last.sheets
	last.mu.Unlock()

	sum := sha256.New()
	now := map[string]markedRows{}
	var line []byte
	for _, name := range w.Sheets() {
		line = strconv.AppendQuote(line[:0], name)
		if sh := wb.Sheet(name); sh != nil {
			m := markedRows{sh, marksOfRows(sh, was[name])}
			now[name] = m
			for i, mark := range m.rows {
				if mark != ([16]byte{}) {
					line = binary.BigEndian.AppendUint32(line, uint32(i+1))
					line = append(line, mark[:]...)
				}
			}
		}
		fmt.Fprintf(sum, "%d\n", len(line)) // where one sheet ends and the next begins
		sum.Write(line)
	}
	last.mu.Lock()
	last.sheets = now
	last.mu.Unlock()
	return markedByRows + hex.EncodeToString(sum.Sum(nil))
}

// marksOfRows are the marks of a sheet's rows, those of was where a row is the same one.
func marksOfRows(sh *grid.Sheet, was markedRows) [][16]byte {
	out := make([][16]byte, sh.Rows())
	if was.sh != nil && (len(sh.Arrays) > 0 || len(was.sh.Arrays) > 0) {
		was = markedRows{} // what a cell in an array's range holds is not in its row alone
	}
	inParts(len(out), 2048, func(_, from, to int) {
		var line []byte
		for i := from; i < to; i++ {
			row := sh.Row(i + 1)
			if len(row) == 0 {
				continue
			}
			if i < len(was.rows) {
				if o := was.sh.Row(i + 1); len(o) == len(row) && &o[0] == &row[0] {
					out[i] = was.rows[i]
					continue
				}
			}
			if line = appendRow(line[:0], sh, i+1, row); len(line) > 0 {
				full := sha256.Sum256(line)
				copy(out[i][:], full[:])
			}
		}
	})
	return out
}

// appendRow writes out what the cells of a row hold.
func appendRow(b []byte, sh *grid.Sheet, row int, cells []grid.Cell) []byte {
	for i := range cells {
		c := &cells[i]
		if c.IsEmpty() {
			continue
		}
		b = binary.BigEndian.AppendUint32(b, uint32(i+1))
		if c.Formula != "" {
			b = appendText(append(b, '='), formula.Unmarked(c.Formula))
			continue
		}
		if slices.ContainsFunc(sh.Arrays, func(r grid.Range) bool { return r.Contains(row, i+1) }) {
			b = b[:len(b)-4] // by the formula in their first cell
			continue
		}
		switch b = append(b, byte('0'+c.Kind)); c.Kind {
		case grid.Number:
			n := c.Num
			if n == 0 {
				n = math.Abs(n)
			}
			b = append(strconv.AppendFloat(b, n, 'g', 15, 64), ' ') // as Excel tells them apart
		case grid.Bool:
			b = strconv.AppendBool(b, c.Bool)
		default:
			b = appendText(b, c.Text)
		}
	}
	return b
}

func appendText(b []byte, s string) []byte {
	return append(binary.BigEndian.AppendUint32(b, uint32(len(s))), s...)
}

// markByCells is the mark histories were written down with before: cell by cell.
func (w *Workbook) markByCells() string {
	sum := sha256.New()
	wb, err := w.grid()
	if err != nil {
		must(err)
		return ""
	}
	for _, sheet := range w.Sheets() {
		fmt.Fprintf(sum, "%q\n", sheet)
		var filled []grid.Range // by the formula in their first cell
		if sh := wb.Sheet(sheet); sh != nil {
			filled = sh.Arrays
		}
		for p, c := range w.Cells(w.Used(sheet)) {
			switch {
			case c.Formula != "":
				fmt.Fprintf(sum, "%d %d %q\n", p.Row, p.Col, c.Formula)
			case !slices.ContainsFunc(filled, func(r grid.Range) bool { return r.Contains(p.Row, p.Col) }):
				fmt.Fprintf(sum, "%d %d %v %q\n", p.Row, p.Col, c.Kind, c.String())
			}
		}
	}
	return hex.EncodeToString(sum.Sum(nil))
}
