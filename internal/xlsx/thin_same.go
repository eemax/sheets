package xlsx

import (
	"bytes"
	"cmp"
	"errors"
	"fmt"
	"reflect"
	"regexp"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// AsWritten compares what a version says of itself with what its file says, written and
// read from the first: its cells, its looks, what is on its sheets, and, of one an act
// made without the rows, the rest of its file to the byte. It is for tests, and takes
// as long as the acts it stands on.
func (st *State) AsWritten() error {
	data, err := st.Data()
	if err != nil {
		return fmt.Errorf("its file: %w", err)
	}
	return st.AsFile(data)
}

// AsFile is AsWritten for the file the same acts gave another way.
func (st *State) AsFile(data []byte) error {
	now := NewState(data)
	a, err := st.Grid()
	if err != nil {
		return fmt.Errorf("its cells: %w", err)
	}
	b, err := now.Grid()
	if err != nil {
		return fmt.Errorf("the cells of its file: %w", err)
	}
	if err := sameBooks(a, b); err != nil {
		return err
	}
	if st.rowless != nil {
		if err := sameButRows(st.rowless, data); err != nil {
			return err
		}
	}
	x, err1 := st.Sight()
	y, err2 := now.Sight()
	if err := cmp.Or(err1, err2); err != nil {
		return fmt.Errorf("its looks: %w", err)
	}
	if err := sameSight(x, y); err != nil {
		return err
	}
	f, err1 := st.factsOf()
	g, err2 := now.factsOf()
	if err := cmp.Or(err1, err2); err != nil {
		return fmt.Errorf("what is known of it: %w", err)
	}
	if f.slow != g.slow {
		return fmt.Errorf("edits: slow for %q, of its file for %q", f.slow, g.slow)
	}
	for k, l := range f.looks {
		if err := sameLooks(l.flat(), g.looks[k].flat()); err != nil {
			return fmt.Errorf("%s: %w", k, err)
		}
	}
	// What an act that changed no cell handed on is what would be found.
	if f.reads != nil && g.reads != nil && !(f.reads.rs.moved && f.reads.spans) {
		list := (&StreamEditor{wb: b}).formulasRead()
		if setCalc(list, g.reads.rs); !f.reads.tells(list, g.reads.rs) {
			return errors.New("what its formulas read is not what those of its file do")
		}
	}
	for _, sh := range b.Sheets {
		if r := st.usedOf(sh); r != sh.Used() {
			return fmt.Errorf("%s: %v is in use, in its file %v", sh.Name, r, sh.Used())
		}
		r1, err1 := st.Rules(sh.Name)
		r2, err2 := now.Rules(sh.Name)
		if fmt.Sprint(err1) != fmt.Sprint(err2) || !reflect.DeepEqual(r1, r2) {
			return fmt.Errorf("%s: rules %+v (%v), of its file %+v (%v)", sh.Name, r1, err1, r2, err2)
		}
	}
	return nil
}

func sameBooks(a, b *grid.Workbook) error {
	if len(a.Sheets) != len(b.Sheets) {
		return errors.New("other sheets")
	}
	x, y := *a, *b
	for _, w := range []*grid.Workbook{&x, &y} {
		w.Path, w.Size, w.Sheets, w.Resolver, w.Linked, w.Late = "", 0, nil, nil, nil, false
	}
	if s, t := fmt.Sprintf("%+v", x), fmt.Sprintf("%+v", y); s != t {
		return fmt.Errorf("the workbook: %s", apart(s, t))
	}
	for i, s := range a.Sheets {
		t := b.Sheets[i]
		if s.Used() != t.Used() {
			return fmt.Errorf("%s: used %v, in its file %v", s.Name, s.Used(), t.Used())
		}
		for row := 1; row <= max(s.Rows(), t.Rows()); row++ {
			for col := 1; col <= max(s.RowLen(row), t.RowLen(row)); col++ {
				c, d := a.AsRead(s, row, col, cellOr(s.At(row, col))), b.AsRead(t, row, col, cellOr(t.At(row, col)))
				if c != d {
					return fmt.Errorf("%s!%s is %+v, in its file %+v", s.Name, grid.CellName(row, col), c, d)
				}
			}
		}
		// All else a sheet says, by its fields.
		v, w := reflect.ValueOf(s).Elem(), reflect.ValueOf(t).Elem()
		for k := range v.NumField() {
			if name := v.Type().Field(k).Name; name != "rows" && name != "maxCol" && name != "lent" && name != "finds" {
				if x, y := fmt.Sprintf("%+v", v.Field(k)), fmt.Sprintf("%+v", w.Field(k)); x != y {
					return fmt.Errorf("%s: %s %s", s.Name, name, apart(x, y))
				}
			}
		}
	}
	return nil
}

func cellOr(c *grid.Cell) *grid.Cell {
	if c == nil {
		return &grid.Cell{}
	}
	return c
}

func sameLooks(a, b *sheetLooks) error {
	if !slices.Equal(a.cols, b.cols) {
		return fmt.Errorf("looks of columns %v, in its file %v", a.cols, b.cols)
	}
	none := lineLook{style: -1}
	for i := range max(len(a.rows), len(b.rows)) {
		x, y := none, none
		if i < len(a.rows) {
			x = a.rows[i]
		}
		if i < len(b.rows) {
			y = b.rows[i]
		}
		if x.style != y.style || x.height != y.height || !slices.Equal(x.cells, y.cells) {
			return fmt.Errorf("the looks of row %d are %+v, in its file %+v", i+1, x, y)
		}
	}
	return nil
}

func sameSight(a, b *Sight) error {
	x, y := *a, *b
	x.Sheets, y.Sheets, x.palette, y.palette = nil, nil, nil, nil
	if s, t := fmt.Sprintf("%+v", x), fmt.Sprintf("%+v", y); s != t {
		return fmt.Errorf("the look of the workbook: %s", apart(s, t))
	}
	for i := range a.Sheets {
		s, t := a.Sheets[i], b.Sheets[i]
		c, d := *s.cells, *t.cells
		s.cells, t.cells = nil, nil
		for _, x := range []*Styles{&c, &d} { // a row without a look is as one not listed
			x.rows = slices.DeleteFunc(slices.Clone(x.rows), func(r sightRow) bool { return r.style < 0 && len(x.kinds[r.kind]) == 0 })
		}
		if x, y := fmt.Sprintf("%+v", s), fmt.Sprintf("%+v", t); x != y {
			return fmt.Errorf("the look of %s: %s", s.Name, apart(x, y))
		}
		for j := range max(len(c.rows), len(d.rows)) {
			if j >= len(c.rows) || j >= len(d.rows) {
				return fmt.Errorf("the look of %s: %d rows, in its file %d", s.Name, len(c.rows), len(d.rows))
			}
			x, y := c.rows[j], d.rows[j]
			if x.row != y.row || x.style != y.style || !slices.Equal(c.kinds[x.kind], d.kinds[y.kind]) {
				return fmt.Errorf("the look of %s: row %d %v %v, in its file row %d %v %v", s.Name, x.row, x.style, c.kinds[x.kind], y.row, y.style, d.kinds[y.kind])
			}
		}
	}
	return nil
}

var (
	wholeDimension = regexp.MustCompile(`<dimension [^>]*>(</dimension>)?`)
	textsType      = regexp.MustCompile(`<Override [^>]*sharedStrings\+xml"[^>]*>(</Override>)?`)
	stampText      = regexp.MustCompile(`(?s)<vt:lpwstr>.*?</vt:lpwstr>`)
)

// sameButRows compares a package without rows with a file.
func sameButRows(thin, data []byte) error {
	p, _, err := openPkg(thin)
	if err != nil {
		return err
	}
	q, sheets, err := openPkg(data)
	if err != nil {
		return err
	}
	isSheet := map[string]bool{}
	for _, part := range sheets {
		isSheet[strings.ToLower(part)] = true
	}
	texts, chain := q.textsPart(), ""
	chain, rels := q.chainPart()
	for name := range q.files {
		if name == texts || name == chain {
			continue
		}
		b, err := q.read(name)
		if err != nil {
			return err
		}
		a, err := p.read(name)
		if err != nil {
			return fmt.Errorf("%s is in its file, and not here", name)
		}
		switch {
		case isSheet[name]:
			a, b = wholeDimension.ReplaceAll(withoutRows(a), nil), wholeDimension.ReplaceAll(withoutRows(b), nil)
		case name == "xl/_rels/workbook.xml.rels": // excelize spells it so once it looked at a text
			a, b = relsButTexts(a), relsButTexts(b)
		case strings.HasPrefix(name, "docprops/custom"):
			a, b = stampText.ReplaceAll(a, nil), stampText.ReplaceAll(b, nil)
		case chain != "" && (name == contentTypes || name == rels):
			a, b = withoutChain(a), withoutChain(b)
		}
		if name == contentTypes { // as the relation above
			a, b = textsType.ReplaceAll(a, nil), textsType.ReplaceAll(b, nil)
		}
		if !bytes.Equal(a, b) {
			return fmt.Errorf("%s: %s", name, apart(string(a), string(b)))
		}
	}
	for name := range p.files {
		if q.files[name] == nil {
			return fmt.Errorf("%s is here, and not in its file", name)
		}
	}
	return nil
}

var (
	aRelation  = regexp.MustCompile(`<Relationship [^>]*>`)
	relationID = regexp.MustCompile(` Id="[^"]*"`)
)

// relsButTexts are the relations of a workbook but for those rows alone ask for.
func relsButTexts(b []byte) []byte {
	var out [][]byte
	for _, el := range aRelation.FindAll(b, -1) {
		if !bytes.Contains(el, []byte("/sharedStrings")) && !bytes.Contains(el, []byte("/calcChain")) {
			out = append(out, bytes.TrimSuffix(bytes.TrimSuffix(relationID.ReplaceAll(el, nil), []byte(">")), []byte("/")))
		}
	}
	slices.SortFunc(out, bytes.Compare)
	return bytes.Join(out, []byte("\n"))
}

// apart shows where two texts part.
func apart(a, b string) string {
	i := 0
	for i < min(len(a), len(b)) && a[i] == b[i] {
		i++
	}
	at := func(s string) string { return s[max(0, i-80):min(len(s), i+160)] }
	return fmt.Sprintf("…%s…, in its file …%s…", at(a), at(b))
}

// Unwritten tells of a version an act made without its file.
func (st *State) Unwritten() bool { return st != nil && st.rowless != nil }

// PutAside has a version let go of what can be worked out again, as the shelf does. It is
// for tests.
func (st *State) PutAside() { st.unload() }
