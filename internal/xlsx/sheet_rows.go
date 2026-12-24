package xlsx

import (
	"bytes"
	"encoding/xml"
	"reflect"
	"strings"
	"sync/atomic"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// excelize reads and writes the cells of a sheet with encoding/xml, one after
// the other: for a sheet of 90,000 cells a tenth of a second each way, most of
// what a small change there takes. Here its rows are read and written in pieces,
// side by side, with the same package and into excelize's own types, so that
// what it holds and what it writes is the same to the byte. excelize itself reads
// and writes the sheet around them.
//
// This is for sheets as programs write them, rows and cells in order and each
// saying where it is: any other is left to excelize.

// wideRows is the size from which a sheet's rows are read and written in pieces.
var wideRows = 256 << 10

var wsType struct {
	once fault.Once
	t    reflect.Type
	ok   bool
}

// rowsAside counts the sheets read so, for tests.
var rowsAside atomic.Int64

// ready has excelize hold a sheet it is about to be asked about.
func (e *Editor) ready(sheets ...string) {
	if e.thin != nil {
		return // its rows are in memory
	}
	for _, sheet := range sheets {
		if part := e.parts[sheet]; part != "" {
			loadRows(e.f.beside(), sheet, part)
		}
	}
}

// loadRows reads a sheet into excelize, if it is one for reading in pieces.
func loadRows(f *excelize.File, sheet, part string) {
	if _, there := f.Sheet.Load(part); there {
		return
	}
	held, _ := f.Pkg.Load(part)
	b, _ := held.([]byte)
	if len(b) < wideRows || bytes.Contains(b, []byte("<!")) || bytes.Contains(b, []byte("purl.oclc.org")) {
		return
	}
	root := bytes.Index(b, []byte("<worksheet"))
	from := bytes.Index(b, []byte("<sheetData>"))
	if root < 0 || from < root || bytes.Count(b, []byte("<sheetData>")) != 1 {
		return
	}
	from += len("<sheetData>")
	n := bytes.Index(b[from:], []byte("</sheetData>"))
	if n < 0 {
		return
	}
	to := from + n
	rows := b[from:to]
	if !bytes.HasPrefix(rows, []byte("<row ")) {
		return
	}
	// The sheet without its rows gives excelize's type, and the rest.
	hollow := append(bytes.Clone(b[:from]), b[to:]...)
	kind, ok := worksheetType()
	if !ok {
		return
	}
	var cuts []int
	piece := min(wideRows, 128<<10)
	for at := 0; at < len(rows); {
		cuts = append(cuts, at)
		next := at + piece
		if next >= len(rows) {
			break
		}
		i := bytes.Index(rows[next:], []byte("<row "))
		if i < 0 {
			break
		}
		at = next + i
	}
	head := b[root:]
	head = append(bytes.Clone(head[:bytes.IndexByte(head, '>')+1]), "<sheetData>"...)
	read := make([]reflect.Value, len(cuts))
	var odd atomic.Bool
	inTurn(len(cuts), func(i int) {
		end := len(rows)
		if i+1 < len(cuts) {
			end = cuts[i+1]
		}
		ws := reflect.New(kind)
		part := bytes.Join([][]byte{head, rows[cuts[i]:end], []byte("</sheetData></worksheet>")}, nil)
		if xml.Unmarshal(part, ws.Interface()) != nil {
			odd.Store(true)
			return
		}
		read[i] = ws.Elem().FieldByName("SheetData").FieldByName("Row")
		if !wholeRows(read[i]) {
			odd.Store(true)
		}
	})
	if odd.Load() {
		return
	}
	last := 0
	for _, r := range read {
		for i := range r.Len() {
			n := int(r.Index(i).FieldByName("R").Int())
			if n <= last {
				return
			}
			last = n
		}
	}
	all := reflect.MakeSlice(read[0].Type(), last, last)
	at := 0
	for _, r := range read {
		for i := range r.Len() {
			row := r.Index(i)
			for n := int(row.FieldByName("R").Int()); at < n-1; at++ {
				all.Index(at).FieldByName("R").SetInt(int64(at + 1))
			}
			all.Index(at).Set(row)
			at++
		}
	}
	f.Pkg.Store(part, hollow)
	defer f.Pkg.Store(part, b)
	if _, err := f.GetSheetProps(sheet); err != nil {
		return
	}
	if ws, there := f.Sheet.Load(part); there {
		reflect.ValueOf(ws).Elem().FieldByName("SheetData").FieldByName("Row").Set(all)
		rowsAside.Add(1)
	}
}

// inTurn calls fn for 0..n, several at once.
func inTurn(n int, fn func(i int)) {
	sideBySideIn(n, 1, func(from, to int) {
		for i := from; i < to; i++ { // all of them at once, on one processor
			fn(i)
		}
	})
}

// wholeRows fills in the cells that rows leave out before their last, as
// excelize does; false when a row, or a cell, does not say where it is or
// stands out of order.
func wholeRows(rows reflect.Value) bool {
	for i := range rows.Len() {
		row := rows.Index(i)
		r, cells := int(row.FieldByName("R").Int()), row.FieldByName("C")
		if r < 1 || r > grid.MaxRows {
			return false
		}
		n, last := cells.Len(), 0
		if n == 0 {
			continue
		}
		cols := make([]int, n)
		for j := range n {
			at, col, ok := grid.ParseCell(cells.Index(j).FieldByName("R").String())
			if !ok || at != r || col <= last {
				return false
			}
			cols[j], last = col, col
		}
		if n == last {
			continue
		}
		whole := reflect.MakeSlice(cells.Type(), last, last)
		for j, col := range cols {
			whole.Index(col - 1).Set(cells.Index(j))
		}
		for col := 1; col <= last; col++ {
			if c := whole.Index(col - 1).FieldByName("R"); c.Len() == 0 {
				c.SetString(grid.CellName(r, col))
			}
		}
		cells.Set(whole)
	}
	return true
}

// worksheetType is the type excelize holds a sheet in; ok is false when it is
// not as known here.
func worksheetType() (reflect.Type, bool) {
	wsType.once.Do(func() {
		f := excelize.NewFile()
		defer f.Close()
		if _, err := f.GetSheetProps("Sheet1"); err != nil {
			return
		}
		f.Sheet.Range(func(_, v any) bool {
			t := reflect.TypeOf(v)
			if t.Kind() != reflect.Pointer || t.Elem().Kind() != reflect.Struct {
				return false
			}
			t = t.Elem()
			data, _ := t.FieldByName("SheetData")
			row, cell := fieldsOf(data.Type, "Row"), reflect.Type(nil)
			if row != nil {
				cell = fieldsOf(row, "C")
			}
			wsType.ok = cell != nil && namesOf(row) == rowFields && namesOf(cell) == cellFields
			wsType.t = t
			return false
		})
	})
	return wsType.t, wsType.ok
}

// The fields of excelize's rows and cells that hasAttr and hasValue go by: a
// version with others is left alone.
const (
	rowFields  = "C R Spans S CustomFormat Ht Hidden CustomHeight OutlineLevel Collapsed ThickTop ThickBot Ph"
	cellFields = "XMLName XMLSpace R S T Cm Vm Ph F V IS f"
)

func fieldsOf(t reflect.Type, list string) reflect.Type {
	if t == nil || t.Kind() != reflect.Struct {
		return nil
	}
	if f, ok := t.FieldByName(list); ok && f.Type.Kind() == reflect.Slice && f.Type.Elem().Kind() == reflect.Struct {
		return f.Type.Elem()
	}
	return nil
}

func namesOf(t reflect.Type) string {
	var names []string
	for i := range t.NumField() {
		names = append(names, t.Field(i).Name)
	}
	return strings.Join(names, " ")
}

// takeRows takes the rows off the large sheets excelize is about to write, and
// gives what writes them, by the sheet's part.
func takeRows(f *excelize.File) map[string]func() []byte {
	out := map[string]func() []byte{}
	if _, ok := worksheetType(); !ok {
		return out
	}
	f.Sheet.Range(func(k, v any) bool {
		p := reflect.ValueOf(v)
		if p.Kind() != reflect.Pointer || p.IsNil() || p.Type().Elem() != wsType.t {
			return true
		}
		data := p.Elem().FieldByName("SheetData")
		rows := data.FieldByName("Row")
		cells := 0
		for i := 0; i < rows.Len() && cells*50 < wideRows; i++ {
			cells += rows.Index(i).FieldByName("C").Len()
		}
		if cells*50 < wideRows {
			return true
		}
		all := reflect.ValueOf(rows.Interface()) // not the field, which is emptied
		rows.Set(reflect.Zero(rows.Type()))
		out[k.(string)] = func() []byte { return writeRows(data.Type(), all) }
		return true
	})
	return out
}

// writeRows writes rows as excelize does: without the cells and rows that hold
// nothing.
func writeRows(kind reflect.Type, rows reflect.Value) []byte {
	each := min(wideRows, 100)
	pieces := make([][]byte, (rows.Len()+each-1)/each)
	inTurn(len(pieces), func(i int) {
		part := reflect.MakeSlice(rows.Type(), 0, each)
		for j := i * each; j < min(rows.Len(), (i+1)*each); j++ {
			row := rows.Index(j)
			trimCells(row.FieldByName("C"))
			if row.FieldByName("C").Len() > 0 || hasAttr(row) {
				part = reflect.Append(part, row)
			}
		}
		if part.Len() == 0 {
			return
		}
		data := reflect.New(kind)
		data.Elem().FieldByName("Row").Set(part)
		b, err := xml.Marshal(data.Interface())
		if err != nil {
			return // as excelize, which passes it by
		}
		pieces[i] = bytes.TrimSuffix(bytes.TrimPrefix(b, []byte("<sheetData>")), []byte("</sheetData>"))
	})
	return bytes.Join(pieces, nil)
}

func trimCells(cells reflect.Value) {
	n := 0
	for i := range cells.Len() {
		c := cells.Index(i)
		if c.FieldByName("S").Int() == 0 && c.FieldByName("V").Len() == 0 && c.FieldByName("F").IsNil() && c.FieldByName("T").Len() == 0 {
			continue
		}
		if n < i {
			cells.Index(n).Set(c)
		}
		n++
	}
	if n < cells.Len() {
		cells.SetLen(n)
	}
}

func hasAttr(row reflect.Value) bool {
	for i := range row.NumField() {
		if name := row.Type().Field(i).Name; name != "C" && name != "R" && !row.Field(i).IsZero() {
			return true
		}
	}
	return false
}

// putRows puts rows written back into the sheet written without them.
func putRows(b, rows []byte) []byte {
	const empty = "<sheetData></sheetData>"
	at := bytes.Index(b, []byte(empty))
	if at < 0 {
		return b
	}
	at += len("<sheetData>")
	out := make([]byte, 0, len(b)+len(rows))
	return append(append(append(out, b[:at]...), rows...), b[at:]...)
}
