package excel

import (
	"archive/zip"
	"bytes"
	"crypto/sha256"
	"fmt"
	"os"
	"path/filepath"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Case is a formula Excel is asked about, and what it answered.
type Case struct {
	Family  string
	Cell    string // where it stands, on the sheet named as its family
	Dynamic bool   // stored as a dynamic array, as typing it stores it
	Formula string // as a person types it, with no = before it
	Own     bool   // its family is asked in workbooks of its own (see OwnMark)
	Want    Grid   // desktop Excel's answer
	Web     Grid   // Excel for the web's, where it differs
}

// Text is the case as the lists hold it: ~= before a formula stored as a
// dynamic array, = before one stored plain.
func (c Case) Text() string {
	if c.Dynamic {
		return "~=" + c.Formula
	}
	return "=" + c.Formula
}

// Name is a name defined in the workbook of the cases.
type Name struct{ Name, Ref string }

// Data is the sheet D the cases read: by [row, column].
type Data struct {
	Sheet string // its name
	// More are the other sheets of data, which only the families that go in
	// workbooks of their own read (data-S.txt is the sheet S).
	More    []*Data
	Cells   map[[2]int]Value
	Formats map[int]string // a column's number format
	Names   []Name
}

// spillRoom is how many rows a dynamic array has before the next case.
const spillRoom = 12

// ownRoom is the same in the workbooks of a family's own.
const ownRoom = 40

// Room is how many rows a case has for its result.
func (c Case) Room() int {
	switch {
	case !c.Dynamic:
		return 1
	case c.Own:
		return ownRoom
	}
	return spillRoom
}

// Batches are the workbooks the cases are asked in: one for the lists that go
// together, and OwnBatch cases each for a family that has its own.
func Batches(cases []Case) (together []Case, own [][]Case) {
	for _, c := range cases {
		if !c.Own {
			together = append(together, c)
			continue
		}
		n := len(own) - 1
		if n < 0 || own[n][0].Family != c.Family || len(own[n]) == OwnBatch {
			own = append(own, nil)
			n++
		}
		own[n] = append(own[n], c)
	}
	return together, own
}

// OwnMark, a line of a case list, says that its family is asked in workbooks
// of its own, OwnBatch formulas each, with every sheet of data: it is recorded
// without asking the other lists again.
const OwnMark = "# In workbooks of its own."

// OwnBatch is how many formulas such a workbook holds: desktop Excel is one
// program that others wait for.
const OwnBatch = 100

// ReadCases reads the lists in a folder: a family per file, a formula per
// line. A formula's place follows from the lines before it.
func ReadCases(dir string) ([]Case, error) {
	files, err := filepath.Glob(filepath.Join(dir, "*.txt"))
	if err != nil {
		return nil, err
	}
	sort.Strings(files)
	var out []Case
	seen := map[string]string{}
	for _, f := range files {
		family := strings.TrimSuffix(filepath.Base(f), ".txt")
		if family == "data" || strings.HasPrefix(family, "data-") {
			continue
		}
		b, err := os.ReadFile(f)
		if err != nil {
			return nil, err
		}
		row, own := 2, strings.Contains(string(b), OwnMark+"\n")
		for i, line := range strings.Split(string(b), "\n") {
			line = strings.TrimRight(line, " \r")
			if line == "" || strings.HasPrefix(line, "#") {
				continue
			}
			c := Case{Family: family, Own: own}
			switch {
			case strings.HasPrefix(line, "~="):
				c.Dynamic, c.Formula = true, line[2:]
			case strings.HasPrefix(line, "="):
				c.Formula = line[1:]
			default:
				return nil, fmt.Errorf("%s:%d: a case starts with = or ~=: %s", f, i+1, line)
			}
			if at, ok := seen[line]; ok {
				return nil, fmt.Errorf("%s:%d: %s is a case already, at %s", f, i+1, line, at)
			}
			seen[line] = fmt.Sprintf("%s:%d", f, i+1)
			c.Cell = grid.CellName(row, 2)
			out = append(out, c)
			row += c.Room()
		}
	}
	return out, nil
}

// At is a cell of the data; ok is false for a sheet that holds none.
func (d *Data) At(sheet string, row, col int) (v Value, ok bool) {
	for _, s := range append([]*Data{d}, d.More...) {
		if strings.EqualFold(s.Sheet, sheet) {
			return s.Cells[[2]int{row, col}], true
		}
	}
	return v, false
}

// Extent is the last row and column of a sheet of data.
func (d *Data) Extent(sheet string) (rows, cols int, ok bool) {
	for _, s := range append([]*Data{d}, d.More...) {
		if strings.EqualFold(s.Sheet, sheet) {
			for at := range s.Cells {
				rows, cols = max(rows, at[0]), max(cols, at[1])
			}
			return rows, cols, true
		}
	}
	return 0, 0, false
}

// ReadData reads the sheet D from data.txt: a column per line (its letter,
// its number format, its values), and the names (name, what it stands for).
// The sheets beside it are in data-<name>.txt.
func ReadData(file string) (*Data, error) {
	d, err := readData(file, "D")
	if err != nil {
		return nil, err
	}
	stem := strings.TrimSuffix(file, ".txt") + "-"
	more, _ := filepath.Glob(stem + "*.txt")
	sort.Strings(more)
	for _, f := range more {
		m, err := readData(f, strings.TrimSuffix(strings.TrimPrefix(f, stem), ".txt"))
		if err != nil {
			return nil, err
		}
		d.More = append(d.More, m)
	}
	return d, nil
}

func readData(file, sheet string) (*Data, error) {
	b, err := os.ReadFile(file)
	if err != nil {
		return nil, err
	}
	d := &Data{Sheet: sheet, Cells: map[[2]int]Value{}, Formats: map[int]string{}}
	for i, line := range strings.Split(string(b), "\n") {
		if line == "" || strings.HasPrefix(line, "#") {
			continue
		}
		f := strings.Split(line, "\t")
		if f[0] == "name" && len(f) == 3 {
			d.Names = append(d.Names, Name{f[1], f[2]})
			continue
		}
		_, col, ok := grid.ParseCell(f[0] + "1")
		if !ok || len(f) < 3 {
			return nil, fmt.Errorf("%s:%d: want a column, its format and its values, between tabs", file, i+1)
		}
		if f[1] != "General" {
			d.Formats[col] = f[1]
		}
		for r, s := range f[2:] {
			v, err := ParseValue(s)
			if err != nil {
				return nil, fmt.Errorf("%s:%d: %w", file, i+1, err)
			}
			if v.Kind != Blank {
				d.Cells[[2]int{r + 1, col}] = v
			}
		}
	}
	return d, nil
}

// CaseBook writes the workbook of the cases: the sheet D, and a sheet per
// family with its formulas in column B and no results.
func CaseBook(d *Data, cases []Case) ([]byte, error) {
	w := NewWriter()
	w.data(d, len(cases) > 0 && cases[0].Own)
	family := ""
	for _, c := range cases {
		if c.Family != family {
			family = c.Family
			w.Sheet(family)
		}
		r, col, _ := grid.ParseCell(c.Cell)
		k := Plain
		if c.Dynamic {
			k = Dynamic
		}
		// Reproduce the exact input of the recordings. Excel accepted
		// the older prefixed spelling of these calls and saved both
		// without the prefix. New typed workbooks use Excel's spelling.
		f := c.Formula
		if strings.HasPrefix(f, "NETWORKDAYS.INTL(") || strings.HasPrefix(f, "WORKDAY.INTL(") {
			f = "_xlfn." + f
		}
		w.Formula(r, col, f, k)
	}
	return w.Bytes()
}

// data writes the sheets of data and the names; more, whether those beside D.
func (w *Writer) data(d *Data, more bool) {
	sheets := []*Data{d}
	if more {
		sheets = append(sheets, d.More...)
	}
	for _, s := range sheets {
		w.Sheet(s.Sheet)
		for _, at := range s.sorted() {
			w.Cell(at[0], at[1], s.Cells[at], s.Formats[at[1]])
		}
		w.Names = append(w.Names, s.Names...)
	}
}

func (d *Data) sorted() [][2]int {
	var ks [][2]int
	for k := range d.Cells {
		ks = append(ks, k)
	}
	sort.Slice(ks, func(i, j int) bool {
		return ks[i][0] < ks[j][0] || ks[i][0] == ks[j][0] && ks[i][1] < ks[j][1]
	})
	return ks
}

// Writer writes a small workbook: what the cases need, with formulas stored
// as Excel stores them and no results, so that Excel computes each.
type Writer struct {
	Names []Name
	// Tail is XML put after every sheet's cells, and Raw writes formulas
	// without the prefixes Excel needs: both to plant faults.
	Tail string
	Raw  bool
	// Kept leaves out the mark that asks Excel to recalculate on opening.
	Kept   bool
	sheets []*wSheet
	styles []string
	fail   error // a cell written out of order
}

type wSheet struct {
	name string
	tail string // XML after the cells
	body strings.Builder
	row  int
	col  int
}

func NewWriter() *Writer { return &Writer{styles: []string{"General"}} }

// Sheet starts a sheet; the cells after it go on it, row by row.
func (w *Writer) Sheet(name string) { w.sheets = append(w.sheets, &wSheet{name: name}) }

func (w *Writer) at(row, col int, format string) (*strings.Builder, string) {
	s := w.sheets[len(w.sheets)-1]
	if row < s.row || row == s.row && col <= s.col {
		w.fail = fmt.Errorf("%s!%s is written after a later cell: Excel calls such a file damaged", s.name, grid.CellName(row, col))
	}
	s.col = col
	if s.row != row {
		if s.row > 0 {
			s.body.WriteString("</row>")
		}
		fmt.Fprintf(&s.body, `<row r="%d">`, row)
		s.row = row
	}
	style := ""
	if format != "" {
		n := -1
		for i, f := range w.styles {
			if f == format {
				n = i
			}
		}
		if n < 0 {
			n = len(w.styles)
			w.styles = append(w.styles, format)
		}
		style = fmt.Sprintf(` s="%d"`, n)
	}
	return &s.body, fmt.Sprintf(` r="%s"%s`, grid.CellName(row, col), style)
}

// Cell writes a constant.
func (w *Writer) Cell(row, col int, v Value, format string) {
	b, attrs := w.at(row, col, format)
	if v.Kind == Text {
		fmt.Fprintf(b, `<c%s t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>`, attrs, escape(v.Str))
		return
	}
	b.WriteString(cellXML("", attrs, "", v))
}

// Formula writes a formula, as a person types it.
func (w *Writer) Formula(row, col int, f string, kind FormulaKind) {
	b, attrs := w.at(row, col, "")
	open := "<f>"
	switch kind {
	case Dynamic:
		attrs += ` cm="1"`
		fallthrough
	case Legacy:
		open = fmt.Sprintf(`<f t="array" ref="%s">`, grid.CellName(row, col))
	}
	if !w.Raw {
		f = toFile(f, kind)
	}
	fmt.Fprintf(b, `<c%s>%s%s</f></c>`, attrs, open, escape(f))
}

const (
	xmlHead = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"
	mainNS  = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`
	relNS   = `http://schemas.openxmlformats.org/officeDocument/2006/relationships`
	pkgRel  = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
)

// Bytes gives the file.
func (w *Writer) Bytes() ([]byte, error) {
	if w.fail != nil {
		return nil, w.fail
	}
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	var fail error
	put := func(name, body string) {
		f, err := zw.Create(name)
		if err == nil {
			_, err = f.Write([]byte(xmlHead + body))
		}
		if err != nil {
			fail = err
		}
	}
	const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml."
	types := `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
		`<Override PartName="/xl/workbook.xml" ContentType="` + ct + `sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="` + ct + `styles+xml"/><Override PartName="/xl/metadata.xml" ContentType="` + ct + `sheetMetadata+xml"/>`
	sheets, rels, names := "", "", ""
	for i, s := range w.sheets {
		n := i + 1
		types += fmt.Sprintf(`<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="%sworksheet+xml"/>`, n, ct)
		sheets += fmt.Sprintf(`<sheet name="%s" sheetId="%d" r:id="rId%d"/>`, escape(s.name), n, n)
		rels += fmt.Sprintf(`<Relationship Id="rId%d" Type="%s/worksheet" Target="worksheets/sheet%d.xml"/>`, n, relNS, n)
		body := s.body.String()
		if s.row > 0 {
			body += "</row>"
		}
		put(fmt.Sprintf("xl/worksheets/sheet%d.xml", n), `<worksheet `+mainNS+`><sheetData>`+body+`</sheetData>`+s.tail+w.Tail+`</worksheet>`)
	}
	for _, n := range w.Names {
		names += fmt.Sprintf(`<definedName name="%s">%s</definedName>`, escape(n.Name), escape(formula.ToFile(n.Ref)))
	}
	if names != "" {
		names = "<definedNames>" + names + "</definedNames>"
	}
	onLoad := ` fullCalcOnLoad="1"`
	if w.Kept {
		onLoad = ""
	}
	put("[Content_Types].xml", types+`</Types>`)
	put("_rels/.rels", pkgRel+`<Relationship Id="rId1" Type="`+relNS+`/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
	put("xl/workbook.xml", `<workbook `+mainNS+` xmlns:r="`+relNS+`"><sheets>`+sheets+`</sheets>`+names+`<calcPr calcId="191029"`+onLoad+`/></workbook>`)
	put("xl/_rels/workbook.xml.rels", pkgRel+rels+`<Relationship Id="rIdS" Type="`+relNS+`/styles" Target="styles.xml"/><Relationship Id="rIdM" Type="`+relNS+`/sheetMetadata" Target="metadata.xml"/></Relationships>`)
	fmts, xfs := "", ""
	for i, f := range w.styles {
		id := 0
		if i > 0 {
			id = 163 + i
			fmts += fmt.Sprintf(`<numFmt numFmtId="%d" formatCode="%s"/>`, id, escape(f))
		}
		xfs += fmt.Sprintf(`<xf numFmtId="%d" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`, id)
	}
	if fmts != "" {
		fmts = fmt.Sprintf(`<numFmts count="%d">%s</numFmts>`, len(w.styles)-1, fmts)
	}
	put("xl/styles.xml", `<styleSheet `+mainNS+`>`+fmts+`<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`+
		fmt.Sprintf(`<cellXfs count="%d">%s</cellXfs></styleSheet>`, len(w.styles), xfs))
	put("xl/metadata.xml", `<metadata `+mainNS+` xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`)
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return buf.Bytes(), fail
}

// Source says where answers come from.
type Source struct {
	App      string `json:"app"`      // desktop Excel for Mac, or Excel for the web
	Version  string `json:"version"`  // its version and build
	Language string `json:"language"` // its language and region, and the separators and currency it uses
	Date     string `json:"date"`     // the day it answered
}

func (s Source) String() string {
	return strings.Join([]string{s.App, s.Version, s.Language, s.Date}, "; ")
}

// Answers is one recorded file: a family's cases with Excel's answers.
type Answers struct {
	Desktop, Web string // the sources, as Source writes them
	Cases        []Case
}

const answersHead = `# What Excel answers, recorded by scripts/oracle.sh record. Never edit this file by
# hand: change the list in cases/ and record again (docs/excel-oracle.md). The
# sum is of everything below it; the tests refuse a file whose sum is wrong.
`

// Bytes writes the file: a header, then a line per case, its cell, formula
// and answer between tabs, and Excel for the web's answer where it differs.
func (a *Answers) Bytes() []byte {
	var b strings.Builder
	fmt.Fprintf(&b, "desktop\t%s\nweb\t%s\n", a.Desktop, a.Web)
	for _, c := range a.Cases {
		fmt.Fprintf(&b, "%s\t%s\t%s", c.Cell, c.Text(), c.Want)
		if c.Web != nil {
			fmt.Fprintf(&b, "\tweb %s", c.Web)
		}
		b.WriteByte('\n')
	}
	return []byte(fmt.Sprintf("%ssum\t%x\n%s", answersHead, sha256.Sum256([]byte(b.String())), b.String()))
}

// ParseAnswers reads a recorded file, and refuses one changed by hand.
func ParseAnswers(family string, data []byte) (*Answers, error) {
	_, rest, ok := strings.Cut(string(data), "\nsum\t")
	sum, body, ok2 := strings.Cut(rest, "\n")
	if !ok || !ok2 {
		return nil, fmt.Errorf("%s: no sum: not a file scripts/oracle.sh recorded", family)
	}
	if got := fmt.Sprintf("%x", sha256.Sum256([]byte(body))); got != sum {
		return nil, fmt.Errorf("%s: its sum is wrong: it was changed by hand. Record it again (docs/excel-oracle.md)", family)
	}
	a := &Answers{}
	for _, line := range strings.Split(strings.TrimSuffix(body, "\n"), "\n") {
		f := strings.Split(line, "\t")
		switch {
		case f[0] == "desktop" && len(f) == 2:
			a.Desktop = f[1]
			continue
		case f[0] == "web" && len(f) == 2:
			a.Web = f[1]
			continue
		case len(f) < 3:
			return nil, fmt.Errorf("%s: cannot read %q", family, line)
		}
		c := Case{Family: family, Cell: f[0], Dynamic: strings.HasPrefix(f[1], "~")}
		c.Formula = strings.TrimPrefix(strings.TrimPrefix(f[1], "~"), "=")
		var err error
		if c.Want, err = ParseGrid(f[2]); err != nil {
			return nil, fmt.Errorf("%s %s: %w", family, c.Cell, err)
		}
		if len(f) > 3 {
			if c.Web, err = ParseGrid(strings.TrimPrefix(f[3], "web ")); err != nil {
				return nil, fmt.Errorf("%s %s: %w", family, c.Cell, err)
			}
		}
		a.Cases = append(a.Cases, c)
	}
	return a, nil
}

// Unfold gives a formula as Excel reads it from a file: the @ a person
// types is no operator there. In a dynamic array it is stored as
// SINGLE(…); in a plain formula it goes without saying.
func Unfold(f string, kind FormulaKind) string {
	var b strings.Builder
	quoted := false
	for i := 0; i < len(f); i++ {
		if f[i] == '"' {
			quoted = !quoted
		}
		if f[i] != '@' || quoted {
			b.WriteByte(f[i])
			continue
		}
		j := i + 1
		for j < len(f) && (strings.IndexByte("_.$!:", f[j]) >= 0 || f[j] >= '0' && f[j] <= '9' || f[j]|0x20 >= 'a' && f[j]|0x20 <= 'z') {
			j++
		}
		if j < len(f) && f[j] == '(' {
			for depth := 0; j < len(f); j++ {
				if f[j] == '(' {
					depth++
				} else if f[j] == ')' {
					if depth--; depth == 0 {
						j++
						break
					}
				}
			}
		}
		if kind == Dynamic {
			b.WriteString("SINGLE(" + f[i+1:j] + ")")
		} else {
			b.WriteString(f[i+1 : j])
		}
		i = j - 1
	}
	return b.String()
}

// toFile gives a formula the names files store functions under.
func toFile(f string, kind FormulaKind) string {
	return formula.ToFile(Unfold(f, kind))
}
