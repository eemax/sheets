package excel

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"regexp"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// FormulaKind is how a file stores a formula.
type FormulaKind uint8

const (
	Constant FormulaKind = iota
	Plain
	Legacy  // entered with Ctrl+Shift+Enter
	Dynamic // its results may spill
)

func (k FormulaKind) String() string { return [...]string{"constant", "plain", "legacy", "dynamic"}[k] }

// Cell is a cell as a file stores it.
type Cell struct {
	Row, Col    int
	V           Value
	Formula     string // as a person types it: no _xlfn. prefixes
	Stored      string // as the file stores it
	Kind        FormulaKind
	Fill        grid.Range // the cells an array formula fills
	Format      string     // its number format's code
	StoredError string     // the error its <v> holds, which for a new one is not V
	Marked      bool       // it carries a dynamic array's metadata
}

// Sheet is one worksheet of a file, its cells by [row, column].
type Sheet struct {
	Name   string
	Cells  map[[2]int]*Cell
	Merges []string
	Notes  map[string]string
	Tables []Table
	// Lines are its grouped, folded and hidden rows and columns, in order.
	Lines []Line
	// Above and Left: the line that sums up a group is above it, left of it.
	Above, Left bool
	// Extra is how far (rows, columns) results may lie in cells the file does
	// not have: what Excel said it used.
	Extra [2]int
	fills []grid.Range
	part  string
}

// Table is an Excel table: its name, cells and column names.
type Table struct {
	Name, Ref string
	Columns   []string
	Filter    string   // the cells its filter buttons cover
	Style     string   // with what of it is on: firstColumn, lastColumn, rowStripes, columnStripes
	Totals    []string // what its total row holds, by column; nil with none
	Filled    []string // the formula of each calculated column
}

// Line is a run of rows or columns alike: their outline level, whether they
// are hidden, and whether they carry the mark of a folded group beside them.
type Line struct {
	Cols           bool
	From, To       int
	Level          int
	Hidden, Folded bool
}

func (l Line) String() string {
	s := fmt.Sprintf("rows %d:%d", l.From, l.To)
	if l.Cols {
		s = fmt.Sprintf("cols %s:%s", grid.ColName(l.From), grid.ColName(l.To))
	}
	if l.Level > 0 {
		s += fmt.Sprintf(" level %d", l.Level)
	}
	if l.Hidden {
		s += " hidden"
	}
	if l.Folded {
		s += " folded"
	}
	return s
}

// addLine adds lines from..to, to the run before when they are like it.
func (s *Sheet) addLine(l Line) {
	if l.Level == 0 && !l.Hidden && !l.Folded {
		return
	}
	if n := len(s.Lines); n > 0 {
		last := s.Lines[n-1]
		if last.To+1 == l.From && last.Cols == l.Cols && last.Level == l.Level && last.Hidden == l.Hidden && last.Folded == l.Folded {
			s.Lines[n-1].To = l.To
			return
		}
	}
	s.Lines = append(s.Lines, l)
}

// Book is a workbook file, read as it is stored.
type Book struct {
	Sheets []*Sheet
	files  map[string][]byte
	order  []string
}

// Sheet finds a sheet by its name.
func (b *Book) Sheet(name string) *Sheet {
	for _, s := range b.Sheets {
		if strings.EqualFold(s.Name, name) {
			return s
		}
	}
	return nil
}

// Result gives the whole result of the formula in a cell.
func (s *Sheet) Result(row, col int) Grid {
	c := s.Cells[[2]int{row, col}]
	if c == nil {
		return One(Value{})
	}
	if c.Kind != Dynamic && c.Kind != Legacy {
		return One(c.V)
	}
	var g Grid
	for r := c.Fill.R1; r <= c.Fill.R2; r++ {
		var line []Value
		for k := c.Fill.C1; k <= c.Fill.C2; k++ {
			var v Value
			if x := s.Cells[[2]int{r, k}]; x != nil {
				v = x.V
			}
			line = append(line, v)
		}
		g = append(g, line)
	}
	return g
}

// Sorted gives a sheet's cells row by row.
func (s *Sheet) Sorted() []*Cell {
	out := make([]*Cell, 0, len(s.Cells))
	for _, c := range s.Cells {
		out = append(out, c)
	}
	sort.Slice(out, func(i, j int) bool {
		if out[i].Row != out[j].Row {
			return out[i].Row < out[j].Row
		}
		return out[i].Col < out[j].Col
	})
	return out
}

type xmlRels struct {
	Rel []struct {
		ID     string `xml:"Id,attr"`
		Type   string `xml:"Type,attr"`
		Target string `xml:"Target,attr"`
	} `xml:"Relationship"`
}

// rels gives a part's relationships: the parts by id, and by type.
func (b *Book) rels(part string) (byID map[string]string, byType map[string][]string) {
	byID, byType = map[string]string{}, map[string][]string{}
	var x xmlRels
	at := "_rels/.rels" // the package's own
	if part != "" {
		at = path.Join(path.Dir(part), "_rels", path.Base(part)+".rels")
	}
	if xml.Unmarshal(b.files[at], &x) != nil {
		return
	}
	for _, r := range x.Rel {
		t := r.Target
		if strings.HasPrefix(t, "/") {
			t = t[1:]
		} else {
			t = path.Join(path.Dir(part), t)
		}
		byID[r.ID] = t
		kind := path.Base(r.Type)
		byType[kind] = append(byType[kind], t)
	}
	return
}

type xmlText struct {
	T string `xml:"t"`
	R []struct {
		T string `xml:"t"`
	} `xml:"r"`
}

func (t xmlText) text() string {
	s := t.T
	for _, r := range t.R {
		s += r.T
	}
	return unescape(s)
}

var escaped = regexp.MustCompile(`_x[0-9A-Fa-f]{4}_`)

// unescape reads _x000D_ and the like, as Excel stores what XML cannot hold.
func unescape(s string) string {
	return escaped.ReplaceAllStringFunc(s, func(m string) string {
		n, _ := strconv.ParseUint(m[2:6], 16, 32)
		return string(rune(n))
	})
}

// escape writes a text as Excel stores it.
func escape(s string) string {
	var b strings.Builder
	for i, r := range s {
		if r < 0x20 && r != '\t' && r != '\n' || r == '_' && escaped.MatchString(s[i:min(i+7, len(s))]) {
			fmt.Fprintf(&b, "_x%04X_", r)
			continue
		}
		b.WriteRune(r)
	}
	var out bytes.Buffer
	xml.EscapeText(&out, []byte(b.String()))
	return out.String()
}

// richErrors are the errors Excel stores as #VALUE!, for readers older than
// they are, with the error itself in the cell's rich value (errorType).
var richErrors = map[string]string{"8": "#SPILL!", "9": "#CONNECT!", "10": "#BLOCKED!", "11": "#UNKNOWN!", "12": "#FIELD!", "13": "#CALC!", "14": "#EXTERNAL!"}

// ReadBook reads a workbook.
func ReadBook(data []byte) (*Book, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	b := &Book{files: map[string][]byte{}}
	for _, f := range zr.File {
		r, err := f.Open()
		if err != nil {
			return nil, err
		}
		d, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			return nil, fmt.Errorf("%s: %w", f.Name, err)
		}
		b.files[f.Name] = d
		b.order = append(b.order, f.Name)
	}
	_, top := b.rels("")
	if len(top["officeDocument"]) == 0 {
		return nil, fmt.Errorf("no workbook in the file")
	}
	main := top["officeDocument"][0]
	var wb struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
			ID   string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"sheets>sheet"`
	}
	if err := xml.Unmarshal(b.files[main], &wb); err != nil {
		return nil, err
	}
	byID, byType := b.rels(main)
	var sst struct {
		SI []xmlText `xml:"si"`
	}
	for _, p := range byType["sharedStrings"] {
		if err := xml.Unmarshal(b.files[p], &sst); err != nil {
			return nil, err
		}
	}
	var formats []string
	for _, p := range byType["styles"] {
		formats = numberFormats(b.files[p])
	}
	rich := b.richErrors()
	dynamic := b.dynamicMeta()
	for _, s := range wb.Sheets {
		sh := &Sheet{Name: s.Name, part: byID[s.ID], Cells: map[[2]int]*Cell{}, Notes: map[string]string{}}
		if !strings.Contains(sh.part, "worksheets") {
			continue // a chart sheet
		}
		if err := b.sheet(sh, sst.SI, formats, rich, dynamic); err != nil {
			return nil, fmt.Errorf("%s: %w", s.Name, err)
		}
		b.Sheets = append(b.Sheets, sh)
	}
	return b, nil
}

// numberFormats gives the number format of each cell style.
func numberFormats(styles []byte) []string {
	var x struct {
		Fmts []struct {
			ID   int    `xml:"numFmtId,attr"`
			Code string `xml:"formatCode,attr"`
		} `xml:"numFmts>numFmt"`
		Xfs []struct {
			ID int `xml:"numFmtId,attr"`
		} `xml:"cellXfs>xf"`
	}
	xml.Unmarshal(styles, &x)
	code := map[int]string{0: "General"}
	for _, f := range x.Fmts {
		code[f.ID] = f.Code
	}
	var out []string
	for _, xf := range x.Xfs {
		c, ok := code[xf.ID]
		if !ok {
			c = fmt.Sprintf("builtin %d", xf.ID)
		}
		out = append(out, c)
	}
	return out
}

// richErrors gives, by a cell's vm index, the error its rich value holds.
func (b *Book) richErrors() map[string]string {
	out := map[string]string{}
	var meta struct {
		Types []struct {
			Name string `xml:"name,attr"`
		} `xml:"metadataTypes>metadataType"`
		Value []struct {
			RC struct {
				T int `xml:"t,attr"`
				V int `xml:"v,attr"`
			} `xml:"rc"`
		} `xml:"valueMetadata>bk"`
		Future []struct {
			Name string `xml:"name,attr"`
			BK   []struct {
				RVB struct {
					I int `xml:"i,attr"`
				} `xml:"extLst>ext>rvb"`
			} `xml:"bk"`
		} `xml:"futureMetadata"`
	}
	var vals struct {
		RV []struct {
			S int      `xml:"s,attr"`
			V []string `xml:"v"`
		} `xml:"rv"`
	}
	var shapes struct {
		S []struct {
			T string `xml:"t,attr"`
			K []struct {
				N string `xml:"n,attr"`
			} `xml:"k"`
		} `xml:"s"`
	}
	xml.Unmarshal(b.files["xl/metadata.xml"], &meta)
	xml.Unmarshal(b.files["xl/richData/rdrichvalue.xml"], &vals)
	xml.Unmarshal(b.files["xl/richData/rdrichvaluestructure.xml"], &shapes)
	for i, v := range meta.Value {
		if v.RC.T < 1 || v.RC.T > len(meta.Types) {
			continue
		}
		for _, f := range meta.Future {
			if f.Name != meta.Types[v.RC.T-1].Name || v.RC.V >= len(f.BK) {
				continue
			}
			n := f.BK[v.RC.V].RVB.I
			if n >= len(vals.RV) || vals.RV[n].S >= len(shapes.S) || shapes.S[vals.RV[n].S].T != "_error" {
				continue
			}
			for k, key := range shapes.S[vals.RV[n].S].K {
				if key.N == "errorType" && k < len(vals.RV[n].V) {
					if code, ok := richErrors[vals.RV[n].V[k]]; ok {
						out[strconv.Itoa(i+1)] = code
					}
				}
			}
		}
	}
	return out
}

// dynamicMeta gives the cm indexes that mark a dynamic array.
func (b *Book) dynamicMeta() map[string]bool {
	var meta struct {
		Types []struct {
			Name string `xml:"name,attr"`
		} `xml:"metadataTypes>metadataType"`
		Cell []struct {
			RC struct {
				T int `xml:"t,attr"`
			} `xml:"rc"`
		} `xml:"cellMetadata>bk"`
	}
	xml.Unmarshal(b.files["xl/metadata.xml"], &meta)
	out := map[string]bool{}
	for i, c := range meta.Cell {
		if c.RC.T >= 1 && c.RC.T <= len(meta.Types) && meta.Types[c.RC.T-1].Name == "XLDAPR" {
			out[strconv.Itoa(i+1)] = true
		}
	}
	return out
}

func (b *Book) sheet(sh *Sheet, sst []xmlText, formats []string, rich map[string]string, dynamic map[string]bool) error {
	type xmlCell struct {
		R  string `xml:"r,attr"`
		S  int    `xml:"s,attr"`
		T  string `xml:"t,attr"`
		CM string `xml:"cm,attr"`
		VM string `xml:"vm,attr"`
		F  *struct {
			T    string `xml:"t,attr"`
			Ref  string `xml:"ref,attr"`
			SI   string `xml:"si,attr"`
			Text string `xml:",chardata"`
		} `xml:"f"`
		V  *string  `xml:"v"`
		IS *xmlText `xml:"is"`
	}
	type outline struct {
		Level  int  `xml:"outlineLevel,attr"`
		Hidden bool `xml:"hidden,attr"`
		Folded bool `xml:"collapsed,attr"`
	}
	var x struct {
		Pr struct {
			Below *bool `xml:"summaryBelow,attr"`
			Right *bool `xml:"summaryRight,attr"`
		} `xml:"sheetPr>outlinePr"`
		Cols []struct {
			Min int `xml:"min,attr"`
			Max int `xml:"max,attr"`
			outline
		} `xml:"cols>col"`
		Rows []struct {
			R int       `xml:"r,attr"`
			C []xmlCell `xml:"c"`
			outline
		} `xml:"sheetData>row"`
		Merges []struct {
			Ref string `xml:"ref,attr"`
		} `xml:"mergeCells>mergeCell"`
	}
	if err := xml.Unmarshal(b.files[sh.part], &x); err != nil {
		return err
	}
	for _, m := range x.Merges {
		sh.Merges = append(sh.Merges, m.Ref)
	}
	sh.Above, sh.Left = x.Pr.Below != nil && !*x.Pr.Below, x.Pr.Right != nil && !*x.Pr.Right
	for _, c := range x.Cols {
		sh.addLine(Line{Cols: true, From: c.Min, To: c.Max, Level: c.Level, Hidden: c.Hidden, Folded: c.Folded})
	}
	shared := map[string]*Cell{}
	row := 0
	for _, r := range x.Rows {
		row++
		if r.R > 0 {
			row = r.R
		}
		sh.addLine(Line{From: row, To: row, Level: r.Level, Hidden: r.Hidden, Folded: r.Folded})
		col := 0
		for _, c := range r.C {
			col++
			if c.R != "" {
				_, col, _ = grid.ParseCell(c.R)
			}
			k := &Cell{Row: row, Col: col}
			if c.S < len(formats) {
				k.Format = formats[c.S]
			}
			raw := ""
			if c.V != nil {
				raw = *c.V
			}
			switch c.T {
			case "s":
				if n, err := strconv.Atoi(raw); err == nil && n < len(sst) {
					k.V = Str(sst[n].text())
				}
			case "str":
				if c.V != nil {
					k.V = Str(unescape(raw))
				}
			case "inlineStr":
				if c.IS != nil {
					k.V = Str(c.IS.text())
				}
			case "b":
				k.V = Boolean(raw == "1")
			case "e":
				k.V, k.StoredError = Err(raw), raw
				if code, ok := rich[c.VM]; ok {
					k.V.Str = code
				}
			default:
				if raw != "" {
					n, err := strconv.ParseFloat(raw, 64)
					if err != nil {
						return fmt.Errorf("%s holds %q as a number", c.R, raw)
					}
					k.V = Num(n)
				}
			}
			if c.F != nil {
				k.Marked = dynamic[c.CM]
				k.Kind, k.Formula, k.Stored = Plain, typed(c.F.Text), c.F.Text
				switch c.F.T {
				case "array":
					k.Kind = Legacy
					if dynamic[c.CM] {
						k.Kind = Dynamic
					}
					rg, ok := grid.ParseRange(c.F.Ref)
					if ok != nil {
						return fmt.Errorf("%s fills %q", c.R, c.F.Ref)
					}
					k.Fill = rg
				case "shared":
					if c.F.Text != "" {
						shared[c.F.SI] = k
					} else if m := shared[c.F.SI]; m != nil {
						k.Formula = formula.Shift(m.Formula, row-m.Row, col-m.Col)
					}
				}
			}
			sh.Cells[[2]int{row, col}] = k
		}
	}
	_, parts := b.rels(sh.part)
	for _, p := range parts["comments"] {
		var n struct {
			C []struct {
				Ref  string  `xml:"ref,attr"`
				Text xmlText `xml:"text"`
			} `xml:"commentList>comment"`
		}
		if err := xml.Unmarshal(b.files[p], &n); err != nil {
			return err
		}
		for _, c := range n.C {
			sh.Notes[c.Ref] = c.Text.text()
		}
	}
	for _, p := range parts["table"] {
		var t struct {
			Name   string `xml:"displayName,attr"`
			Ref    string `xml:"ref,attr"`
			Rows   int    `xml:"totalsRowCount,attr"`
			Filter struct {
				Ref string `xml:"ref,attr"`
			} `xml:"autoFilter"`
			Style *struct {
				Name  string `xml:"name,attr"`
				First bool   `xml:"showFirstColumn,attr"`
				Last  bool   `xml:"showLastColumn,attr"`
				Rows  bool   `xml:"showRowStripes,attr"`
				Cols  bool   `xml:"showColumnStripes,attr"`
			} `xml:"tableStyleInfo"`
			Cols []struct {
				Name  string `xml:"name,attr"`
				Func  string `xml:"totalsRowFunction,attr"`
				Label string `xml:"totalsRowLabel,attr"`
				Total string `xml:"totalsRowFormula"`
				Fill  string `xml:"calculatedColumnFormula"`
			} `xml:"tableColumns>tableColumn"`
		}
		if err := xml.Unmarshal(b.files[p], &t); err != nil {
			return err
		}
		tb := Table{Name: t.Name, Ref: t.Ref, Filter: t.Filter.Ref}
		if s := t.Style; s != nil {
			tb.Style = s.Name
			for _, on := range []struct {
				yes  bool
				what string
			}{{s.First, "firstColumn"}, {s.Last, "lastColumn"}, {s.Rows, "rowStripes"}, {s.Cols, "columnStripes"}} {
				if on.yes {
					tb.Style += " " + on.what
				}
			}
		}
		for _, c := range t.Cols {
			tb.Columns = append(tb.Columns, unescape(c.Name))
			tb.Filled = append(tb.Filled, typed(c.Fill))
			if t.Rows > 0 {
				tb.Totals = append(tb.Totals, strings.TrimSpace(c.Label+" "+c.Func+" "+typed(c.Total)))
			}
		}
		sh.Tables = append(sh.Tables, tb)
	}
	return nil
}

// typed is a stored formula as the answers hold it: as sheets holds it in memory,
// but for the marks of LET's and LAMBDA's names that read as columns. One that is
// called keeps its mark, LET(_xlpm.rate,…,_xlpm.rate(5)): without it, it is RATE.
func typed(stored string) string {
	f := formula.FromFile(stored)
	var out strings.Builder
	at := 0
	for _, m := range columnMark.FindAllStringSubmatchIndex(f, -1) {
		if m[1] < len(f) && f[m[1]] == '(' {
			continue
		}
		out.WriteString(f[at:m[0]])
		at = m[2]
	}
	return out.String() + f[at:]
}

var columnMark = regexp.MustCompile(`(?i)\b_xlpm\.([a-z]{1,3})\b`)
