package xlsx

import (
	"bytes"
	"cmp"
	"encoding/xml"
	"path"
	"regexp"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Protection is what was protected before an edit. The workbook's structure
// is independent of the locks on individual sheets (indexed by lower case name).
type Protection struct {
	Structure bool
	Sheets    map[string]*Locks
	tabs      []lockedTab
}

type lockedTab struct {
	name, state string
	color       colorRef
}

// Locks is what a protected sheet keeps people from changing in Excel.
type Locks struct {
	Sheet   string
	may     map[string]bool
	open    []bool       // looks that unlock a cell
	ranges  []grid.Range // open to all
	data    []byte       // only read again to distinguish a filter reapplied from rows hidden by hand
	view    *readSheet
	charts  []grid.Chart
	filters map[string]string // buttons and choices of the sheet and each table
}

var (
	workbookLock  = regexp.MustCompile(`<(?:[\w.-]+:)?workbookProtection\b[^>]*>`)
	protectionTag = regexp.MustCompile(`<(?:[\w.-]+:)?sheetProtection\b[^>]*>`)
	openRangeTag  = regexp.MustCompile(`<(?:[\w.-]+:)?protectedRange\b[^>]*>`)
	tabTag        = element("tabColor")
)

// Protection looks outside the cells first. An edit of a filter or of a tab
// writes no cells, so we cannot restrict this to sheets with written cells.
// The change report has already unpacked these parts for its feature lists.
func (u *Unpacked) Protection() Protection {
	var out Protection
	p, err := packageOf(u.data)
	if err != nil {
		return out
	}
	p.shared = u
	wb, rels, sheets, err := p.workbookParts()
	if err != nil {
		return out
	}
	book, _ := p.read(wb)
	lock, _ := tagAttr(workbookLock.Find(book), "lockStructure")
	out.Structure = truthy(lock)
	if out.Structure {
		tabs, _ := p.sheetList(wb)
		for _, x := range tabs {
			tab := lockedTab{name: x.Name, state: cmp.Or(x.State, "visible")}
			if b, err := p.readSized(sheets[x.Name]); err == nil {
				head, _ := outsideCells(b)
				if color := tabTag.Find(head); color != nil {
					_ = xml.Unmarshal(color, &tab.color)
				}
			}
			out.tabs = append(out.tabs, tab)
		}
	}
	var open []bool
	for name, part := range sheets {
		b, err := p.readSized(part)
		if err != nil {
			continue
		}
		head, tail := outsideCells(b)
		if tail == nil { // chart sheet
			tail = head
		}
		if !bytes.Contains(tail, []byte("sheetProtection")) {
			continue
		}
		tag := protectionTag.Find(tail)
		enabled, _ := tagAttr(tag, "sheet")
		content, _ := tagAttr(tag, "content")
		if !truthy(enabled) && !truthy(content) {
			continue
		}
		if out.Sheets == nil {
			out.Sheets = map[string]*Locks{}
			links, _ := p.rels(rels, path.Dir(wb))
			for _, r := range links {
				if strings.HasSuffix(r.Type, "/styles") {
					open = p.unlocking(r.Target)
					break
				}
			}
		}
		l := &Locks{Sheet: name, data: u.data, may: map[string]bool{}, open: open}
		for k := range lockedUnlessSaid {
			v, _ := tagAttr(tag, k)
			l.may[k] = v == "0" || v == "false"
		}
		for k := range lockedIfSaid {
			v, _ := tagAttr(tag, k)
			l.may[k] = !truthy(v)
		}
		for _, tag := range openRangeTag.FindAll(tail, -1) {
			password, _ := tagAttr(tag, "password")
			hash, _ := tagAttr(tag, "hashValue")
			sd, _ := tagAttr(tag, "securityDescriptor")
			if password+hash+sd == "" {
				ref, _ := tagAttr(tag, "sqref")
				l.ranges = append(l.ranges, sqrefRanges(ref)...)
			}
		}
		l.read(p, part, b, tail)
		out.Sheets[strings.ToLower(name)] = l
	}
	return out
}

// TabsChanged includes their order, visibility and colours, not which is active.
func (p Protection) TabsChanged(now Protection) bool {
	return p.Structure && now.Structure && !slices.Equal(p.tabs, now.tabs)
}

func (p *pkg) unlocking(styles string) []bool {
	var x struct {
		Looks []struct {
			Protection struct {
				Locked string `xml:"locked,attr"`
			} `xml:"protection"`
		} `xml:"cellXfs>xf"`
	}
	if p.decode(styles, &x) != nil {
		return nil
	}
	open := make([]bool, len(x.Looks))
	for i, xf := range x.Looks {
		v := xf.Protection.Locked
		open[i] = v == "0" || v == "false"
	}
	return open
}

func (l *Locks) opens(i int) bool {
	return i >= 0 && i < len(l.open) && l.open[i]
}

// May tells whether the sheet lets everybody do what the file calls so.
func (l *Locks) May(what string) bool { return l.may[what] }

func (l *Locks) Locked(row, col int) bool {
	if slices.ContainsFunc(l.ranges, func(r grid.Range) bool { return r.Contains(row, col) }) {
		return false
	}
	return !l.opens(l.view.cells.At(row, col))
}

// AnyLocked checks the whole range, even for a whole-column look. Open
// ranges override the looks of cells, rows and columns alike.
func (l *Locks) AnyLocked(r grid.Range) bool {
	if r.Rows() == 1 && r.Cols() == 1 {
		return l.Locked(r.R1, r.C1)
	}
	rest := []grid.Range{r}
	for _, free := range l.ranges {
		var next []grid.Range
		for _, left := range rest {
			next = append(next, subtract(left, free)...)
		}
		rest = next
	}
	return slices.ContainsFunc(rest, l.lockedByStyle)
}

// Rows absent from the file are all alike. Of a row that is there, test
// runs of like cells and the gaps between them, never every empty cell.
func (l *Locks) lockedByStyle(r grid.Range) bool {
	st := l.view.cells
	gap := func(style, from, to int) bool {
		if from > to {
			return false
		}
		if style >= 0 {
			return !l.opens(style)
		}
		for _, c := range st.cols {
			if c.To < from || c.From > to {
				continue
			}
			if from < c.From && !l.opens(0) || !l.opens(c.Style) {
				return true
			}
			from = c.To + 1
		}
		return from <= to && !l.opens(0)
	}
	next := r.R1
	i, _ := slices.BinarySearchFunc(st.rows, r.R1, func(row sightRow, n int) int { return int(row.row) - n })
	for ; i < len(st.rows) && int(st.rows[i].row) <= r.R2; i++ {
		row := st.rows[i]
		if int(row.row) > next && gap(-1, r.C1, r.C2) {
			return true
		}
		next = int(row.row) + 1
		col := r.C1
		for _, run := range st.kinds[row.kind] {
			if int(run.to) < col || int(run.from) > r.C2 {
				continue
			}
			if gap(int(row.style), col, int(run.from)-1) || !l.opens(int(run.style>>1)) {
				return true
			}
			col = int(run.to) + 1
		}
		if gap(int(row.style), col, r.C2) {
			return true
		}
	}
	return next <= r.R2 && gap(-1, r.C1, r.C2)
}

// MayGo tells whether the line can go: Excel requires both permission to
// delete lines and every cell on the deleted line to be open.
func (l *Locks) MayGo(cols bool, line int) bool {
	if cols {
		return l.May("deleteColumns") && !l.AnyLocked(grid.Range{R1: 1, R2: grid.MaxRows, C1: line, C2: line})
	}
	return l.May("deleteRows") && !l.AnyLocked(grid.Range{R1: line, R2: line, C1: 1, C2: grid.MaxCols})
}
