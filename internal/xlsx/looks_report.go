package xlsx

import (
	"encoding/json"
	"errors"
	"fmt"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// What the change report says of new cells' looks: a cell whose number
// format is not its column's, and a new row that looks like the header.
// It is read from cells the edit handled anyway.

// NewLook is one of them.
type NewLook struct {
	Sheet    string
	Row, Col int
	// Header: the new row Row (Col 0) looks like the header, row From.
	Header bool
	From   int
	// Otherwise the cell shows its number in the format Has, where the
	// cells next to it in its column show theirs in Want.
	Has, Want string
}

// newCells is what finding them takes, of either editor.
type newCells struct {
	sheet string
	cells map[[2]int]bool // written, and empty before: where they are now
	// was is a cell as the workbook was opened, by where it is now; false
	// where there was none.
	was func(row, col int) (*grid.Cell, bool)
	// kind is what a row held when opened (see rowKind).
	kind func(row int) int
	// code is a new cell's number format, and text whether it shows text.
	code func(row, col int) string
	text func(row, col int) bool
}

// unlike lists the new cells whose number format is not the one most of
// the cells next to them in their column have: up to five above, or below
// where only a header is above.
func (n newCells) unlike(wb *grid.Workbook) []NewLook {
	if len(n.cells) == 0 {
		return nil
	}
	order := make([][2]int, 0, len(n.cells)) // column, row
	for pos := range n.cells {
		order = append(order, [2]int{pos[1], pos[0]})
	}
	sort.Slice(order, func(i, j int) bool {
		if order[i][0] != order[j][0] {
			return order[i][0] < order[j][0]
		}
		return order[i][1] < order[j][1]
	})
	var out []NewLook
	for i := 0; i < len(order); {
		col, from := order[i][0], order[i][1]
		j := i + 1
		for j < len(order) && order[j][0] == col && order[j][1] == order[j-1][1]+1 {
			j++
		}
		to := order[j-1][1]
		want, ok := n.columnCode(wb, from, -1, col)
		if !ok {
			want, ok = n.columnCode(wb, to, 1, col)
		}
		if ok {
			for row := from; row <= to; row++ {
				if has := n.code(row, col); has != want && !n.text(row, col) {
					out = append(out, NewLook{Sheet: n.sheet, Row: row, Col: col, Has: has, Want: want})
				}
			}
		}
		i = j
	}
	return out
}

// blankRun is how many blank cells in a row a column may have and go on.
const blankRun = 10

// columnCode is the number format most of the cells of data next to a run
// of new ones have, going up or down; false when they have none in common.
func (n newCells) columnCode(wb *grid.Workbook, row, step, col int) (string, bool) {
	var codes []string
	blanks := 0
	for steps := 0; len(codes) < inheritRows && steps < 1000; steps++ {
		row += step
		if row < 1 {
			break
		}
		if n.cells[[2]int{row, col}] {
			continue
		}
		c, ok := n.was(row, col)
		if !ok {
			continue // a new row
		}
		kind := n.kind(row)
		if kind == rowEmptyKind || kind == rowText && !c.IsEmpty() {
			break // the end, or a header
		}
		if c.IsEmpty() { // a value left out, where other columns go on
			if blanks++; blanks > blankRun {
				break
			}
			continue
		}
		blanks = 0
		if c.Formula == "" && c.Kind == grid.Text {
			continue // a dash among the numbers
		}
		codes = append(codes, plainCode(wb.FormatOf(c).Code))
	}
	if len(codes) < 2 {
		return "", false // one cell is no column
	}
	count := map[string]int{}
	for _, c := range codes {
		if count[c]++; 2*count[c] > len(codes) && count[c] >= min(inheritMost, len(codes)) {
			return c, true
		}
	}
	return "", false
}

// newRows is what finding new rows that look like a header takes, of either
// editor. Rows and columns are where they are now.
type newRows struct {
	sheet string
	rows  map[int]bool // inserted, whole
	last  int          // the last column
	// kind is what a row of the workbook as opened held (see rowKind).
	kind   func(row int) int
	header func(row int) bool // an Excel table's; its rows below are data, text too
	style  func(row, col int) int
}

// took says which row each block of new rows took its look from, those that
// look like a header apart (the report names them).
func (n newRows) took(headed []NewLook, height func(row int) bool) []string {
	heads := map[int]bool{}
	for _, l := range headed {
		heads[l.Row] = true
	}
	var firsts []int
	for row := range n.rows {
		if !n.rows[row-1] {
			firsts = append(firsts, row)
		}
	}
	sort.Ints(firsts)
	var out []string
	for _, from := range firsts {
		to := from
		for n.rows[to+1] {
			to++
		}
		look := height(from)
		for col := 1; col <= n.last && !look; col++ {
			look = n.style(from, col) != 0
		}
		if !look || heads[from] || from == 1 {
			continue
		}
		at := grid.QuoteSheet(n.sheet) + "!" + strconv.Itoa(from)
		if to > from {
			at += ":" + strconv.Itoa(to)
		}
		out = append(out, fmt.Sprintf("%s took the look of row %d, as Excel does", at, from-1))
	}
	return out
}

// headed lists the new rows between a header and data that show the
// header's font and fill, not the data's. A header is an Excel table's, or
// text alone over data, or the first row of a block of text whose look the
// next row does not have.
func (n newRows) headed(x *xfs) []NewLook {
	var out []NewLook
	for row := range n.rows {
		up, down := row-1, row+1
		for n.rows[up] {
			up--
		}
		for n.rows[down] {
			down++
		}
		if up < 1 || n.kind(down) == rowEmptyKind {
			continue
		}
		if !n.header(up) && (n.kind(up) != rowText || n.kind(down) == rowText && n.kind(up-1) != rowEmptyKind) {
			continue
		}
		like, differ := true, false
		for col := 1; col <= n.last && like; col++ {
			head := x.face(n.style(up, col))
			if head == x.face(n.style(down, col)) {
				continue
			}
			differ = true
			like = x.face(n.style(row, col)) == head
		}
		if like && differ {
			out = append(out, NewLook{Sheet: n.sheet, Row: row, Header: true, From: up})
		}
	}
	sort.Slice(out, func(i, j int) bool { return out[i].Row < out[j].Row })
	return out
}

// face is a format's font and fill: what makes a row look like a header.
func (x *xfs) face(id int) string {
	if f, ok := x.faces[id]; ok {
		return f
	}
	out := ""
	if x.ok(id) {
		s, xf := x.f.Styles, x.f.Styles.CellXfs.Xf[id]
		if xf.FontID != nil && s.Fonts != nil && *xf.FontID < len(s.Fonts.Font) {
			b, _ := json.Marshal(s.Fonts.Font[*xf.FontID])
			out = string(b)
		}
		if xf.FillID != nil && *xf.FillID > 0 && s.Fills != nil && *xf.FillID < len(s.Fills.Fill) {
			b, _ := json.Marshal(s.Fills.Fill[*xf.FillID])
			out += string(b)
		}
	}
	x.faces[id] = out
	return out
}

// newLooks lists what the report says of the full editor's session.
func (e *Editor) newLooks() []NewLook {
	var out []NewLook
	e.took = append([]string{}, e.tookCols...)
	e.apart = nil
	x := e.xfsNow()
	for _, sheet := range e.f.GetSheetList() {
		k := strings.ToLower(sheet)
		n := newCells{sheet: sheet, cells: map[[2]int]bool{}}
		for c := range e.typed {
			if c.sheet == k {
				n.cells[[2]int{c.row, c.col}] = true
			}
		}
		rows := newRows{sheet: sheet, rows: map[int]bool{}}
		for c, own := range e.newRows {
			if c.sheet == k && own.whole {
				rows.rows[c.row] = true
			}
		}
		style := func(row, col int) int { id, _ := e.styleAt(sheet, row, col); return id }
		if len(rows.rows) > 0 {
			rows.last = e.used(sheet).C2
			rows.kind = func(row int) int {
				s, r, _, ok := e.then(sheet, row, 1)
				if !ok {
					return rowEmptyKind
				}
				return rowKind(s, r, grid.MaxCols)
			}
			rows.header = headerOf(e.tablesOn(sheet))
			rows.style = style
			heads := rows.headed(x)
			out = append(out, heads...)
			e.took = append(e.took, rows.took(heads, func(row int) bool { return e.newRows[keyOf(sheet, row, 0)].height > 0 })...)
		}
		n.was = func(row, col int) (*grid.Cell, bool) {
			s, r, c, ok := e.then(sheet, row, col)
			if !ok {
				return nil, false
			}
			was := s.Get(r, c)
			return &was, true
		}
		n.kind = func(row int) int {
			s, r, _, ok := e.then(sheet, row, 1)
			if !ok {
				return rowEmptyKind
			}
			return rowKind(s, r, grid.MaxCols)
		}
		n.code = func(row, col int) string { return x.code(style(row, col)) }
		n.text = func(row, col int) bool { return textIn(e.res, sheet, row, col, e.typed[keyOf(sheet, row, col)].v) }
		out = append(out, n.unlike(e.wb)...)
		tables := e.tablesOn(sheet)
		for pos := range n.cells {
			tc := e.typed[keyOf(sheet, pos[0], pos[1])]
			inTable := slices.ContainsFunc(tables, func(t tableNow) bool { return t.ref.Contains(pos[0], pos[1]) })
			if _, inserted := e.newRows[keyOf(sheet, pos[0], 0)]; inserted || inTable || tc.took <= 0 || tc.was != 0 || x.key(style(pos[0], pos[1])) != x.key(tc.style) {
				continue // or styled otherwise since
			}
			if a, ok := x.lookApart(sheet, pos[0], pos[1], tc.took, tc.beyond, tc.v.Formula, e.wb, n.was); ok {
				e.apart = append(e.apart, a)
			}
		}
	}
	return out
}

// headerOf tells whether a row is an Excel table's header.
func headerOf(ts []tableNow) func(row int) bool {
	return func(row int) bool {
		for _, t := range ts {
			if t.headers > 0 && row == t.ref.R1+t.headers-1 {
				return true
			}
		}
		return false
	}
}

// RecheckLooks keeps what is still so of looks noted in the steps of a
// batch, in the file it left: a later step may have formatted the cells.
func RecheckLooks(data []byte, looks []NewLook) ([]NewLook, error) {
	if len(looks) == 0 {
		return nil, nil
	}
	p, parts, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	sb, err := p.styleBook()
	if err != nil {
		return nil, err
	}
	defer sb.close()
	wants := map[string]map[int]bool{}
	for _, l := range looks {
		if wants[l.Sheet] == nil {
			wants[l.Sheet] = map[int]bool{}
		}
		wants[l.Sheet][l.Row] = true
		if l.Header {
			wants[l.Sheet][l.From] = true
		}
	}
	read := map[string]*partLooks{}
	for sheet, want := range wants {
		pl, err := p.looks(parts[sheet], want)
		if err != nil {
			return nil, err
		}
		read[sheet] = pl
	}
	var out []NewLook
	for _, l := range looks {
		pl := read[l.Sheet]
		if pl == nil {
			continue
		}
		if !l.Header {
			if l.Has = sb.x.code(pl.at(l.Row, l.Col)); l.Has != l.Want {
				out = append(out, l)
			}
			continue
		}
		like := true
		for _, c := range pl.rows[l.From].columns() {
			like = like && sb.x.face(pl.at(l.Row, c)) == sb.x.face(pl.at(l.From, c))
		}
		if like {
			out = append(out, l)
		}
	}
	return out, nil
}

// LooksAgainst lists the new cells of a sheet whose number format is not
// their column's, and its new rows that look like the header, given what of
// it an earlier version had too: had tells whether a cell now in a place
// held something then, and row whether a row was there. data is the file.
func LooksAgainst(data []byte, wb *grid.Workbook, s *grid.Sheet, had func(row, col int) bool, row func(row int) bool) ([]NewLook, error) {
	n := newCells{sheet: s.Name, cells: map[[2]int]bool{}}
	fresh := map[int]bool{} // new rows holding something
	s.Each(s.Used(), func(r, c int, cell *grid.Cell) {
		if cell.IsEmpty() || had(r, c) {
			return
		}
		n.cells[[2]int{r, c}] = true
		if !row(r) {
			fresh[r] = true
		}
	})
	if len(n.cells) == 0 {
		return nil, nil
	}
	n.was = func(r, c int) (*grid.Cell, bool) {
		if fresh[r] {
			return nil, false
		}
		cell := s.Get(r, c)
		return &cell, true
	}
	kinds := map[int]int{}
	kind := func(r int) int {
		k, ok := kinds[r]
		if !ok {
			k = rowKind(s, r, grid.MaxCols)
			kinds[r] = k
		}
		return k
	}
	n.kind = kind
	n.code = func(r, c int) string { cell := s.Get(r, c); return plainCode(wb.FormatOf(&cell).Code) }
	n.text = func(r, c int) bool {
		cell := s.Get(r, c)
		return cell.Kind != grid.Number && cell.Kind != grid.Bool && (cell.Formula == "" || cell.Kind != grid.Empty)
	}
	out := n.unlike(wb)

	// The new rows right below a header; their styles are read for these
	// alone.
	rows := newRows{sheet: s.Name, rows: map[int]bool{}, last: s.Used().C2, kind: kind}
	rows.header = func(r int) bool {
		for _, t := range s.Tables {
			if t.Range.R1 == r {
				return true
			}
		}
		return false
	}
	want := map[int]bool{}
	for r := range fresh {
		if fresh[r-1] || r == 1 || !rows.header(r-1) && kind(r-1) != rowText {
			continue
		}
		want[r-1] = true
		for ; fresh[r]; r++ {
			rows.rows[r], want[r] = true, true
		}
		want[r] = true
	}
	if len(want) == 0 {
		return out, nil
	}
	p, parts, err := openPkg(data)
	if err != nil {
		return nil, err
	}
	sb, err := p.styleBook()
	if err != nil {
		return nil, err
	}
	defer sb.close()
	pl, err := p.looks(parts[s.Name], want)
	if err != nil {
		return nil, err
	}
	rows.style = pl.at
	return append(out, rows.headed(sb.x)...), nil
}

// styleBook opens a package's styles, for reading.
func (p *pkg) styleBook() (*styleBook, error) {
	for name := range p.files {
		if strings.HasSuffix(name, "/styles.xml") {
			styles, err := p.read(name)
			if err != nil {
				return nil, err
			}
			return newStyleBook(styles, nil)
		}
	}
	return nil, errors.New("the workbook has no styles")
}

// looks reads the looks of rows of a sheet's part.
func (p *pkg) looks(part string, want map[int]bool) (*partLooks, error) {
	zf := p.files[strings.ToLower(part)]
	if zf == nil {
		return &partLooks{rows: map[int]*rowLook{}}, nil
	}
	r, err := zf.Open()
	if err != nil {
		return nil, err
	}
	defer r.Close()
	return readLooks(r, want)
}

// textIn tells whether a cell written shows text, or nothing.
func textIn(res *calcResult, sheet string, row, col int, v input.Value) bool {
	if v.Formula == "" {
		return v.Kind != grid.Number && v.Kind != grid.Bool
	}
	if res != nil {
		if v, ok := res.results[strings.ToLower(sheet)][grid.CellName(row, col)]; ok {
			return v.Kind == grid.Text || v.Kind == grid.Error
		}
	}
	return false
}
