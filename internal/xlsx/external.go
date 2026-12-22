package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"path"
	"regexp"
	"strconv"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Formulas that read another workbook ([1]BA!$AE$10, [1]!Sales[Units]).
//
// The file keeps the values Excel last read of each workbook it links to, in
// xl/externalLinks, and Excel answers from them until someone updates the
// links. The engine does the same (engine/external.go), with these rules for
// the results stored:
//
//   - A result Excel stored stays, and is never called wrong: the kept
//     values may be older or newer than it, and a table of a closed workbook
//     is #REF! only once Excel recalculates, showing the stored result until
//     then. What reads such a formula goes on from its stored result (the
//     formula is frozen: see calcPlan), and an edit that touches neither it
//     nor what it reads leaves it.
//   - With no result stored, or once an edit changed the formula or what it
//     reads, it is recalculated as Excel does: from the kept values, #REF!
//     for a table, unknown for a cell the file keeps nothing of.
//   - A result marked out of date (the file asks Excel to recalculate, and
//     sheets' stamp does not say otherwise) stays in the file too, where the
//     file cannot say what it should be: a table's, a cell nothing is kept
//     of, or one the kept values disagree with. So do those of the formulas
//     that read it. They are reported as unknown, with why, and the stamp
//     leaves them out, so that the next edit finds them as this one did.

// linkedBooks are the workbooks a file links to, each read when first asked
// for.
type linkedBooks struct {
	p     *pkg
	mu    sync.Mutex
	parts []string // the part of each, in the order formulas count them
	read  bool     // parts are known
	books map[int]*linkedBook
}

type linkedBook struct {
	sheets map[string]*linkedSheet // by lower-cased name
}

type linkedSheet struct {
	cells      map[[2]int]grid.Cell
	rows, cols int
}

// linked are the values a package keeps of other workbooks; nil when it
// links to none.
func (p *pkg) linked() grid.Linked {
	for name := range p.files {
		if strings.Contains(name, "externallink") {
			return &linkedBooks{p: p}
		}
	}
	return nil
}

// linkedIn is linked for a file held in memory.
func linkedIn(data []byte) grid.Linked {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil
	}
	p := &pkg{files: map[string]*zip.File{}}
	for _, f := range zr.File {
		p.files[strings.ToLower(f.Name)] = f
	}
	return p.linked()
}

func (l *linkedBooks) sheet(book int, name string) *linkedSheet {
	l.mu.Lock()
	defer l.mu.Unlock()
	if !l.read {
		l.read = true
		l.parts = l.p.linkParts()
		l.books = map[int]*linkedBook{}
	}
	if book < 1 || book > len(l.parts) {
		return nil
	}
	b := l.books[book]
	if b == nil {
		b, _ = l.p.linkedBook(l.parts[book-1])
		if b == nil {
			b = &linkedBook{}
		}
		l.books[book] = b
	}
	return b.sheets[strings.ToLower(name)]
}

func (l *linkedBooks) ExternalCell(book int, sheet string, row, col int) (grid.Cell, bool) {
	s := l.sheet(book, sheet)
	if s == nil {
		return grid.Cell{}, false
	}
	c, ok := s.cells[[2]int{row, col}]
	return c, ok
}

func (l *linkedBooks) ExternalExtent(book int, sheet string) (rows, cols int, ok bool) {
	s := l.sheet(book, sheet)
	if s == nil {
		return 0, 0, false
	}
	return s.rows, s.cols, true
}

// linkParts lists the parts of the workbooks linked to in the order the
// workbook names them: the first is [1] in formulas.
func (p *pkg) linkParts() []string {
	wbPath, relsPath, _, err := p.workbookParts()
	if err != nil {
		return nil
	}
	var x struct {
		Links []struct {
			Attrs []xml.Attr `xml:",any,attr"`
		} `xml:"externalReferences>externalReference"`
	}
	rels, err := p.rels(relsPath, path.Dir(wbPath))
	if err != nil || p.decode(wbPath, &x) != nil {
		return nil
	}
	byID := map[string]string{}
	for _, r := range rels {
		byID[r.ID] = r.Target
	}
	var out []string
	for _, ref := range x.Links {
		out = append(out, byID[xSheet{Attrs: ref.Attrs}.relID()]) // "" where there is none: it still counts
	}
	return out
}

// linkedBook reads the values kept of one workbook. nil for a link of
// another kind (DDE, OLE). Values Excel could not refresh (refreshError)
// are still the ones it shows.
func (p *pkg) linkedBook(part string) (*linkedBook, error) {
	if part == "" {
		return nil, nil
	}
	var x struct {
		Book *struct {
			Names []struct {
				Val string `xml:"val,attr"`
			} `xml:"sheetNames>sheetName"`
			Data []struct {
				ID   int `xml:"sheetId,attr"`
				Rows []struct {
					// A row may be written in several parts, one for each
					// range Excel fetched.
					Cells []struct {
						Ref  string  `xml:"r,attr"`
						Type string  `xml:"t,attr"`
						V    *string `xml:"v"`
					} `xml:"cell"`
				} `xml:"row"`
			} `xml:"sheetDataSet>sheetData"`
		} `xml:"externalBook"`
	}
	if err := p.decode(part, &x); err != nil || x.Book == nil {
		return nil, err
	}
	b := &linkedBook{sheets: map[string]*linkedSheet{}}
	byID := make([]*linkedSheet, len(x.Book.Names))
	for i, n := range x.Book.Names {
		byID[i] = &linkedSheet{cells: map[[2]int]grid.Cell{}}
		b.sheets[strings.ToLower(n.Val)] = byID[i]
	}
	for _, d := range x.Book.Data {
		if d.ID < 0 || d.ID >= len(byID) {
			continue
		}
		s := byID[d.ID]
		for _, r := range d.Rows {
			for _, c := range r.Cells {
				row, col, ok := grid.ParseCell(c.Ref)
				if !ok {
					continue
				}
				if v, ok := keptCell(c.Type, c.V); ok {
					s.cells[[2]int{row, col}] = v
				}
				s.rows, s.cols = max(s.rows, row), max(s.cols, col)
			}
		}
	}
	return b, nil
}

// keptCell reads a kept value; false for one that cannot be told (an index
// into the other workbook's strings).
func keptCell(typ string, v *string) (grid.Cell, bool) {
	text := ""
	if v != nil {
		text = *v
	}
	switch typ {
	case "str", "inlineStr":
		return grid.Cell{Kind: grid.Text, Text: unescapeOOXML(text)}, true
	case "", "n":
		if v == nil {
			return grid.Cell{}, true // kept, and blank: <cell r="B80"/>
		}
		n, err := strconv.ParseFloat(strings.TrimSpace(text), 64)
		return grid.Cell{Kind: grid.Number, Num: n}, err == nil
	case "b":
		return grid.Cell{Kind: grid.Bool, Bool: truthy(strings.TrimSpace(text))}, v != nil
	case "e":
		return grid.Cell{Kind: grid.Error, Text: strings.TrimSpace(text)}, text != ""
	}
	return grid.Cell{}, false
}

// keptValues lets the engine read them.
type keptValues struct{ grid.Linked }

func (k keptValues) ExternalCell(book int, sheet string, row, col int) (engine.Value, bool) {
	if k.Linked == nil {
		return engine.Value{}, false
	}
	c, ok := k.Linked.ExternalCell(book, sheet, row, col)
	return cellToCalc(c), ok
}

func (k keptValues) ExternalExtent(book int, sheet string) (int, int, bool) {
	if k.Linked == nil {
		return 0, 0, false
	}
	return k.Linked.ExternalExtent(book, sheet)
}

// linkNames remembers whether any name of a workbook leads to another.
type linkNames struct{ looked, any bool }

// linked tells whether a formula reads another workbook, itself or through
// a name (Rates, where that stands for [1]Data!$B$2:$B$9).
func (rs *resolver) linked(text, sheet string) bool {
	return rs.reads(text, sheet, 0, func(t string) bool { return formula.DepsOf(t).External })
}

// externalTable is a reference into a table of another workbook as files
// store it: [1]!Sales[Units].
var externalTable = regexp.MustCompile(`\[[1-9][0-9]*\]![^][()!'"+*/,&=<>^ -]+\[`)

// linkedTable tells whether a formula reads a table of another workbook.
func (rs *resolver) linkedTable(text, sheet string) bool {
	return rs.reads(text, sheet, 0, externalTable.MatchString)
}

func (rs *resolver) reads(text, sheet string, depth int, is func(string) bool) bool {
	if strings.Contains(text, "[") && is(text) {
		return true
	}
	if !rs.links.looked {
		rs.links.looked = true
		for _, defs := range rs.names {
			for _, d := range defs {
				rs.links.any = rs.links.any || strings.Contains(d.text, "[")
			}
		}
	}
	if !rs.links.any || depth > 8 {
		return false
	}
	for _, n := range formula.DepsOf(text).Names {
		if def := rs.lookup(n, sheet); def != nil && rs.reads(def.text, sheet, depth+1, is) {
			return true
		}
	}
	return false
}

// linkedReads is what a formula that reads another workbook reads of this
// one, where a plain reading (ranges) cannot tell: one with a table of this
// workbook too, or volatile only for the time or chance (TODAY, RAND). Its
// stored result is left until that changes, as an edit elsewhere would
// otherwise turn a good one into the #REF! of a closed workbook's table.
func (rs *resolver) linkedReads(f *formulaAt) (formula.Deps, []formula.Ref, bool) {
	text := rs.calcText(f)
	d := formula.DepsOf(text)
	d.Volatile = d.Volatile && !volatileFollowed(text)
	refs, ok := rs.ranges(f.sheet, f.row, f.col, d, 0)
	if !ok {
		refs, ok = rs.tableRanges(f, d)
	}
	return d, refs, ok
}

// volatileFollowed tells whether what a volatile formula reads can still be read off
// it: it changes with the time or by chance alone (TODAY, RAND).
func volatileFollowed(text string) bool {
	for _, fn := range formula.CalledFunctions(text) {
		if unfollowed[fn] || fn == "GETPIVOTDATA" {
			return false
		}
	}
	return true
}

// staleTable says why a formula with an old result has none now.
const staleTable = "it reads a table of another workbook, for which Excel gives #REF! once it recalculates, and the result it holds may be out of date"

// tableNote explains the #REF! of a table of another workbook.
const tableNote = "it reads a table of another workbook, which Excel finds only while that workbook is open"

// keepLinked keeps results marked out of date where another workbook is why
// they cannot be known, but for those of formulas an edit reached: they are
// not replaced by the #REF! of a closed workbook's table either.
func (p *calcPlan) keepLinked(fs []*formulaAt, rs *resolver, reached map[*formulaAt]bool) {
	p.kept = func(f *formulaAt) bool { return f.pending && !reached[f] && f.staleRes.Kind != grid.Empty }
	for _, f := range fs {
		if p.kept(f) && rs.linkedTable(calcOf(f), f.sheet) {
			if p.veto == nil {
				p.veto = map[*formulaAt]string{}
			}
			p.veto[f] = staleTable
		}
	}
}

// keptWarning says which formulas an edit reached were answered from the
// values kept.
func keptWarning(refs []string) string {
	one := len(refs) == 1
	list := refs
	if len(list) > 5 {
		list = append(list[:5:5], fmt.Sprintf("and %d more", len(refs)-5))
	}
	return fmt.Sprintf("%s that this change reaches %s another workbook: %s computed as Excel does without it, from the values this file keeps of it (its tables are #REF!), until the links are updated: %s",
		countOf(len(refs), "formula"), map[bool]string{true: "reads", false: "read"}[one], map[bool]string{true: "it is", false: "they are"}[one], strings.Join(list, ", "))
}
