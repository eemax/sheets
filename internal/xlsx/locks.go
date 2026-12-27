package xlsx

import (
	"archive/zip"
	"bytes"
	"cmp"
	"path"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Locks is what a protected sheet keeps people from changing in Excel: its cells, but for
// those whose look says they are not locked and those a protected range opens to all, and
// what may not be done to it at all.
type Locks struct {
	Sheet  string
	may    map[string]bool // what the sheet lets everybody do, as the file names it
	open   []bool          // the looks that unlock a cell
	cols   []lockedLines
	ranges []grid.Range // open to all
	cells  []byte
	rows   map[int]*lockedRow // those looked at
	all    bool               // every row was
}

type lockedLines struct {
	from, to int
	open     bool
}

type lockedRow struct {
	styled, open bool // the look of the row itself, where it has one
	cells        map[int]bool
}

var (
	protectionTag = regexp.MustCompile(`<sheetProtection\b[^>]*>`)
	openRangeTag  = regexp.MustCompile(`<protectedRange\b[^>]*>`)
	columnTag     = regexp.MustCompile(`<col\b[^>]*>`)
	cellOfRow     = regexp.MustCompile(`<c\b[^>]*>`)
)

// Locks gives those of the protected sheets among the ones wanted, by their name in lower
// case.
func (u *Unpacked) Locks(want func(sheet string) bool) map[string]*Locks {
	zr, err := zip.NewReader(bytes.NewReader(u.data), int64(len(u.data)))
	if err != nil {
		return nil
	}
	p := &pkg{files: map[string]*zip.File{}, shared: u}
	for _, f := range zr.File {
		p.files[strings.ToLower(f.Name)] = f
	}
	_, _, sheets, err := p.workbookParts()
	if err != nil {
		return nil
	}
	var out map[string]*Locks
	var open []bool
	for name, part := range sheets {
		if !want(name) {
			continue
		}
		b, err := p.readSized(part)
		if err != nil {
			continue
		}
		head, tail := outsideCells(b)
		if !bytes.Contains(tail, []byte("sheetProtection")) {
			continue
		}
		if b, _ = unprefix(b); len(b) == 0 {
			continue
		}
		head, tail = outsideCells(b)
		at := attrsOf(string(protectionTag.Find(tail)))
		if !truthy(at["sheet"]) {
			continue
		}
		if open == nil {
			open = p.unlocking()
		}
		l := &Locks{Sheet: name, may: map[string]bool{}, open: open, cells: b[len(head) : len(b)-len(tail)], rows: map[int]*lockedRow{}}
		for k := range lockedUnlessSaid {
			l.may[k] = at[k] == "0" || at[k] == "false"
		}
		for _, tag := range columnTag.FindAll(head, -1) {
			c := attrsOf(string(tag))
			from, _ := strconv.Atoi(c["min"])
			to, _ := strconv.Atoi(c["max"])
			l.cols = append(l.cols, lockedLines{from, to, l.opens(c["style"])})
		}
		for _, tag := range openRangeTag.FindAll(tail, -1) {
			r := attrsOf(string(tag))
			if r["password"]+r["hashValue"]+r["securityDescriptor"] != "" {
				continue
			}
			for _, ref := range strings.Fields(r["sqref"]) {
				if rg, err := grid.ParseRange(ref); err == nil {
					l.ranges = append(l.ranges, rg)
				}
			}
		}
		if out == nil {
			out = map[string]*Locks{}
		}
		out[strings.ToLower(name)] = l
	}
	return out
}

// unlocking are the looks of the workbook's cells, by whether they unlock one.
func (p *pkg) unlocking() []bool {
	out := []bool{}
	for part := range p.files {
		if path.Base(part) != "styles.xml" {
			continue
		}
		styles, err := p.read(part)
		if err != nil {
			continue
		}
		styles, _ = unprefix(styles)
		for _, xf := range cellFormat.FindAll(cellFormatsIn.Find(styles), -1) {
			a := attrsOf(string(cellLock.Find(xf)))
			out = append(out, a["locked"] == "0" || a["locked"] == "false")
		}
		break
	}
	return out
}

func (l *Locks) opens(style string) bool {
	i, err := strconv.Atoi(cmp.Or(style, "0"))
	return err == nil && i >= 0 && i < len(l.open) && l.open[i]
}

// May tells whether the sheet lets everybody do what the file calls so: insertRows,
// formatCells.
func (l *Locks) May(what string) bool { return l.may[what] }

// Look reads the locks of rows, nil for all, which Locked is then asked for.
func (l *Locks) Look(rows map[int]bool) {
	missing := rows == nil
	for r := range rows {
		missing = missing || l.rows[r] == nil
	}
	if l.all || !missing {
		return
	}
	l.all = rows == nil
	for r := range rows {
		if l.rows[r] == nil {
			l.rows[r] = &lockedRow{}
		}
	}
	b, row := l.cells, 0
	for {
		i := bytes.Index(b, []byte("<row"))
		if i < 0 {
			return
		}
		b = b[i:]
		end := bytes.IndexByte(b, '>')
		if end < 0 {
			return
		}
		tag := b[:end+1]
		b = b[end+1:]
		row++
		if n := tagNumber(tag, " r"); n > 0 {
			row = n
		}
		if rows != nil && !rows[row] {
			continue
		}
		at := attrsOf(string(tag))
		r := &lockedRow{styled: truthy(at["customFormat"]), open: l.opens(at["s"]), cells: map[int]bool{}}
		l.rows[row] = r
		if bytes.HasSuffix(tag, []byte("/>")) {
			continue
		}
		in := b
		if to := bytes.Index(b, []byte("</row>")); to >= 0 {
			in, b = b[:to], b[to:]
		}
		col := 0
		for _, tag := range cellOfRow.FindAll(in, -1) {
			c := attrsOf(string(tag))
			col++
			if _, n, ok := grid.ParseCell(c["r"]); ok {
				col = n
			}
			r.cells[col] = l.opens(c["s"])
		}
	}
}

func (l *Locks) column(col int) (open bool) {
	i := slices.IndexFunc(l.cols, func(c lockedLines) bool { return c.from <= col && col <= c.to })
	return i >= 0 && l.cols[i].open
}

// Locked tells whether a cell is: one the file does not have is as its row, or its column.
func (l *Locks) Locked(row, col int) bool {
	if slices.ContainsFunc(l.ranges, func(r grid.Range) bool { return r.Contains(row, col) }) {
		return false
	}
	if r := l.rows[row]; r != nil {
		if open, ok := r.cells[col]; ok {
			return !open
		}
		if r.styled {
			return !r.open
		}
	}
	return !l.column(col)
}

// MayGo tells whether a row, or a column, may be deleted: where the sheet lets people
// delete them, they are those without a locked cell.
func (l *Locks) MayGo(cols bool, line int) bool {
	if !l.May(map[bool]string{true: "deleteColumns", false: "deleteRows"}[cols]) {
		return false
	}
	l.Look(nil)
	if cols {
		for _, r := range l.rows {
			if open, ok := r.cells[line]; ok && !open {
				return false
			}
		}
		return l.column(line)
	}
	if r := l.rows[line]; r != nil {
		for _, open := range r.cells {
			if !open {
				return false
			}
		}
		if r.styled {
			return r.open
		}
	}
	covered := 0
	for _, c := range l.cols {
		if c.open {
			covered += c.to - c.from + 1
		}
	}
	return covered >= grid.MaxCols
}
