package fuzz

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// The table invariant: the parts that hold Excel tables (xl/tables/*.xml) are
// ones Excel opens with no repair. It reads the parts and the cells of the
// file itself, with no code of sheets:
//
//   - a table's columns are as many as its range has, and as their count says;
//     their ids and names (without regard to case) are each there once, and so
//     are the tables' ids and names in the workbook; no two tables overlap;
//   - a header cell holds, as text, its column's name;
//   - the filter covers the table's header and rows, and not its totals;
//   - a reference by name, in a cell or in a column's formula
//     (calculatedColumnFormula), names a table and columns that exist, and a
//     column's formula has a #REF! only when a cell of the column does, and
//     has one when all of them do.

// tablePart is a table as its part says it.
type tablePart struct {
	part, sheet string // the names of the parts
	name        string
	rg          grid.Range
	headers     int
	totals      int
	columns     []string
	calc        []string
}

// checkTableParts judges a saved workbook's tables: the first thing wrong, ""
// for nothing. cells are its formulas (inspect).
func checkTableParts(data []byte, cells []formulaCell) string {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return err.Error()
	}
	files := map[string]*zip.File{}
	any := false
	for _, zf := range zr.File {
		files[zf.Name] = zf
		any = any || strings.HasPrefix(zf.Name, "xl/tables/")
	}
	if !any {
		return ""
	}
	var tables []tablePart
	ids, names, held := map[string]string{}, map[string]string{}, map[string]bool{}
	for _, zf := range zr.File {
		if path.Dir(zf.Name) != "xl/worksheets" || path.Ext(zf.Name) != ".xml" {
			continue
		}
		rels := files["xl/worksheets/_rels/"+path.Base(zf.Name)+".rels"]
		if rels == nil {
			continue
		}
		var list element
		if err := decodePart(rels, &list); err != nil {
			return err.Error()
		}
		for i := range list.In {
			if !strings.HasSuffix(list.In[i].attr("Type"), "/table") {
				continue
			}
			target := list.In[i].attr("Target")
			if !strings.HasPrefix(target, "/") {
				target = "/xl/worksheets/" + target
			}
			target = strings.TrimPrefix(path.Clean(target), "/")
			if files[target] == nil {
				return fmt.Sprintf("%s names the part %s, which is not there", rels.Name, target)
			}
			if held[target] {
				return fmt.Sprintf("%s is the table of two sheets", target)
			}
			held[target] = true
			var e element
			if err := decodePart(files[target], &e); err != nil {
				return err.Error()
			}
			t, msg := readTablePart(&e)
			if msg != "" {
				return target + ": " + msg
			}
			t.part, t.sheet = target, path.Base(zf.Name)
			if o := ids[e.attr("id")]; o != "" {
				return fmt.Sprintf("%s and %s have one id, %s", o, target, e.attr("id"))
			}
			if o := names[strings.ToLower(t.name)]; o != "" {
				return fmt.Sprintf("%s and %s have one name, %s", o, target, t.name)
			}
			ids[e.attr("id")], names[strings.ToLower(t.name)] = target, target
			for _, o := range tables {
				if o.sheet == t.sheet && !o.rg.Intersect(t.rg).Empty() {
					return fmt.Sprintf("%s: the tables %s at %s and %s at %s overlap", t.sheet, o.name, o.rg, t.name, t.rg)
				}
			}
			tables = append(tables, t)
		}
	}
	for name := range files {
		if strings.HasPrefix(name, "xl/tables/") && path.Ext(name) == ".xml" && !held[name] {
			return name + " is the table of no sheet"
		}
	}
	if msg := checkHeaders(files, tables); msg != "" {
		return msg
	}
	return checkTableFormulas(tables, cells)
}

func decodePart(zf *zip.File, v any) error {
	r, err := zf.Open()
	if err != nil {
		return err
	}
	defer r.Close()
	if err := xml.NewDecoder(r).Decode(v); err != nil {
		return fmt.Errorf("%s: %v", zf.Name, err)
	}
	return nil
}

// readTablePart reads a table's part, and says what is wrong in it by itself.
func readTablePart(e *element) (t tablePart, msg string) {
	t.name, t.headers = e.attr("displayName"), 1
	rg, err := grid.ParseRange(e.attr("ref"))
	if err != nil || t.name == "" {
		return t, fmt.Sprintf("a table named %q at %q", t.name, e.attr("ref"))
	}
	t.rg = rg
	if v := e.attr("headerRowCount"); v != "" {
		t.headers, _ = strconv.Atoi(v)
	}
	t.totals, _ = strconv.Atoi(e.attr("totalsRowCount"))
	if t.rg.Rows() <= t.headers+t.totals {
		return t, fmt.Sprintf("table %s at %s has no row of data (headers %d, totals %d)", t.name, t.rg, t.headers, t.totals)
	}
	cols := e.child("tableColumns")
	if cols == nil {
		return t, "table " + t.name + " has no columns"
	}
	if n := len(cols.In); n != t.rg.Cols() || cols.attr("count") != strconv.Itoa(n) {
		return t, fmt.Sprintf("table %s at %s, %d columns wide, lists %d and says count=%q", t.name, t.rg, t.rg.Cols(), n, cols.attr("count"))
	}
	ids, names := map[string]bool{}, map[string]bool{}
	for i := range cols.In {
		c := &cols.In[i]
		id, name := c.attr("id"), decodeEscapes(c.attr("name"))
		if n, _ := strconv.Atoi(id); n < 1 || ids[id] {
			return t, fmt.Sprintf("table %s: column %q has the id %q, of another or no number", t.name, name, id)
		}
		if low := strings.ToLower(name); name == "" || names[low] {
			return t, fmt.Sprintf("table %s: the column name %q is empty or there twice", t.name, name)
		}
		ids[id], names[strings.ToLower(name)] = true, true
		t.columns = append(t.columns, name)
		calc := ""
		if f := c.child("calculatedColumnFormula"); f != nil {
			calc = f.Text
		}
		t.calc = append(t.calc, calc)
	}
	if f := e.child("autoFilter"); f != nil {
		want := t.rg
		want.R2 -= t.totals
		if rg, err := grid.ParseRange(f.attr("ref")); err != nil || rg != want {
			return t, fmt.Sprintf("table %s at %s (totals %d) has its filter at %q, not %s", t.name, t.rg, t.totals, f.attr("ref"), want)
		}
	}
	return t, ""
}

var escapeRE = regexp.MustCompile(`_x([0-9A-Fa-f]{4})_`)

// decodeEscapes reads the _xHHHH_ a file holds characters as.
func decodeEscapes(s string) string {
	return escapeRE.ReplaceAllStringFunc(s, func(m string) string {
		n, _ := strconv.ParseUint(m[2:6], 16, 16)
		return string(rune(n))
	})
}

// allText is the text of an element, its runs' too, but not its phonetic
// guides'.
func (e *element) allText() string {
	s := ""
	if e.XMLName.Local == "t" {
		s = e.Text
	}
	for i := range e.In {
		if e.In[i].XMLName.Local != "rPh" {
			s += e.In[i].allText()
		}
	}
	return s
}

// checkHeaders holds the header cells against the columns' names.
func checkHeaders(files map[string]*zip.File, tables []tablePart) string {
	var shared *element
	bySheet := map[string][]tablePart{}
	var sheets []string
	for _, t := range tables {
		if t.headers > 0 {
			if bySheet[t.sheet] == nil {
				sheets = append(sheets, t.sheet)
			}
			bySheet[t.sheet] = append(bySheet[t.sheet], t)
		}
	}
	for _, sheet := range sheets {
		last := 0
		want := map[string]string{}
		for _, t := range bySheet[sheet] {
			last = max(last, t.rg.R1)
			for i, c := range t.columns {
				want[grid.CellName(t.rg.R1, t.rg.C1+i)] = c
			}
		}
		r, err := files["xl/worksheets/"+sheet].Open()
		if err != nil {
			return err.Error()
		}
		defer r.Close()
		got := map[string]string{}
		for d := xml.NewDecoder(r); ; {
			tok, err := d.Token()
			if err == io.EOF {
				break
			}
			if err != nil {
				return err.Error()
			}
			se, ok := tok.(xml.StartElement)
			if !ok {
				continue
			}
			if se.Name.Local == "row" {
				if n, _ := strconv.Atoi(attr(se, "r")); n > last {
					break
				}
			}
			if _, ok := want[attr(se, "r")]; se.Name.Local != "c" || !ok {
				continue
			}
			var c element
			if err := d.DecodeElement(&c, &se); err != nil {
				return err.Error()
			}
			at, text := attr(se, "r"), ""
			if c.child("f") != nil {
				return fmt.Sprintf("%s %s: a table's header holds a formula", sheet, at)
			}
			switch v := c.child("v"); attr(se, "t") {
			case "s":
				if shared == nil {
					shared = &element{}
					if files["xl/sharedStrings.xml"] == nil {
						return "no shared strings"
					}
					if err := decodePart(files["xl/sharedStrings.xml"], shared); err != nil {
						return err.Error()
					}
				}
				if v == nil {
					break
				}
				if n, err := strconv.Atoi(strings.TrimSpace(v.Text)); err == nil && n >= 0 && n < len(shared.In) {
					text = shared.In[n].allText()
				}
			case "inlineStr":
				if is := c.child("is"); is != nil {
					text = is.allText()
				}
			case "str":
				if v != nil {
					text = v.Text
				}
			default:
				if v != nil {
					return fmt.Sprintf("%s %s: the header of the column %q is no text (%s)", sheet, at, want[at], v.Text)
				}
			}
			got[at] = decodeEscapes(text)
		}
		for _, t := range bySheet[sheet] {
			for i, c := range t.columns {
				at := grid.CellName(t.rg.R1, t.rg.C1+i)
				if flatLines(got[at]) != flatLines(c) {
					return fmt.Sprintf("%s: table %s names a column %q, and its header %s holds %q", t.part, t.name, c, at, got[at])
				}
			}
		}
	}
	return ""
}

func flatLines(s string) string { return strings.ReplaceAll(s, "\r\n", "\n") }

// namelessRE finds a reference to the row's own cell with no table's name.
var namelessRE = regexp.MustCompile(`(?i)(^|[^\p{L}\p{N}_.\\])\[(\[#This Row\]|@)`)

// checkTableFormulas judges the references by name, and the columns' formulas
// beside their cells'.
func checkTableFormulas(tables []tablePart, cells []formulaCell) string {
	in := func(sheet string, r, c int) (own string) {
		for _, t := range tables {
			if t.sheet == sheet && t.rg.Contains(r, c) {
				own = t.name
			}
		}
		return own
	}
	names := func(f, own string) string {
		if !strings.Contains(f, "[") {
			return ""
		}
		if own == "" && namelessRE.MatchString(stringsOut(f)) {
			return "a table's column with no table's name, in a cell of no table"
		}
		for _, g := range structured(stringsOut(f), own) {
			i := slices.IndexFunc(tables, func(t tablePart) bool { return strings.EqualFold(t.name, g.table) })
			if i < 0 {
				return "the table " + g.table + ", which is not there"
			}
			for _, c := range g.columns {
				if !slices.ContainsFunc(tables[i].columns, func(n string) bool { return strings.EqualFold(n, c) }) {
					return fmt.Sprintf("the column %q of table %s, which has %q", c, tables[i].name, tables[i].columns)
				}
			}
		}
		return ""
	}
	type tally struct{ formulas, dead int }
	columns := map[[2]string]*tally{} // by sheet and column of a table
	for _, f := range cells {
		r, c, ok := grid.ParseCell(f.cell)
		if !ok {
			continue
		}
		if msg := names(f.text, in(f.sheet, r, c)); msg != "" {
			return fmt.Sprintf("%s %s: =%s names %s", f.sheet, f.cell, f.text, msg)
		}
		for _, t := range tables {
			if t.sheet == f.sheet && t.rg.Contains(r, c) && r >= t.rg.R1+t.headers && r <= t.rg.R2-t.totals {
				k := [2]string{t.part, strconv.Itoa(c - t.rg.C1)}
				if columns[k] == nil {
					columns[k] = &tally{}
				}
				columns[k].formulas++
				columns[k].dead += btoi(strings.Contains(f.text, "#REF!"))
			}
		}
	}
	for _, t := range tables {
		for i, f := range t.calc {
			if f == "" {
				continue
			}
			if msg := names(f, t.name); msg != "" {
				return fmt.Sprintf("%s: the column %q is calculated by =%s, which names %s", t.part, t.columns[i], f, msg)
			}
			n, dead := columns[[2]string{t.part, strconv.Itoa(i)}], strings.Contains(f, "#REF!")
			switch {
			case n == nil:
			case dead && n.dead == 0:
				return fmt.Sprintf("%s: the column %q is calculated by =%s, and none of its %d formulas has a #REF!", t.part, t.columns[i], f, n.formulas)
			case !dead && n.dead == n.formulas && n.formulas == t.rg.Rows()-t.headers-t.totals:
				return fmt.Sprintf("%s: the column %q is calculated by =%s, and all its %d formulas have a #REF!", t.part, t.columns[i], f, n.formulas)
			}
		}
	}
	return ""
}
