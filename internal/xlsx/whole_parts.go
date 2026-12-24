package xlsx

import (
	"bytes"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// The format lets a file leave out much that excelize takes for granted. It is put in
// before excelize has the file: nothing of it changes how anything looks.

// wholeStyles fills in what a styles part leaves out: excelize goes by the first font, its
// name, and the first of each list of looks.
func wholeStyles(b []byte) []byte {
	root := stylesRoot.FindSubmatchIndex(b)
	if root == nil {
		return b
	}
	prefix := string(b[root[2]:root[3]])
	p := regexp.QuoteMeta(prefix)
	if b[root[1]-2] == '/' { // nothing in it
		b = append(append(bytes.Clone(b[:root[1]-2]), ">\n</"+prefix+"styleSheet>"...), b[root[1]:]...)
	}
	end := bytes.LastIndex(b, []byte("</"+prefix+"styleSheet"))
	if end < 0 {
		return b
	}
	// Each list stands before those that follow it here.
	next := end
	for i := len(styleLists) - 1; i >= 0; i-- {
		l := styleLists[i]
		at := regexp.MustCompile(`<` + p + l.name + `(?:\s[^>]*?)?(/>|>)`).FindSubmatchIndex(b)
		tagged := func(s string) []byte {
			return []byte(strings.NewReplacer("</", "</"+prefix, "<", "<"+prefix).Replace(s))
		}
		put := func(from, to int, s []byte) { b = append(append(bytes.Clone(b[:from]), s...), b[to:]...) }
		if at == nil {
			if l.first != "" {
				put(next, next, tagged(`<`+l.name+` count="1">`+l.first+`</`+l.name+`>`))
			}
			continue
		}
		if next = at[0]; l.first == "" {
			continue
		}
		empty := string(b[at[2]:at[3]]) == "/>"
		to := at[1]
		if !empty {
			shut := []byte("</" + prefix + l.name + ">")
			rest := bytes.TrimLeft(b[at[1]:], " \t\r\n")
			if empty = bytes.HasPrefix(rest, shut); empty {
				to = len(b) - len(rest) + len(shut)
			}
		}
		if empty {
			put(at[0], to, tagged(`<`+l.name+` count="1">`+l.first+`</`+l.name+`>`))
		} else if l.name == "fonts" {
			b = namedFont(b, at[1], prefix)
		}
	}
	return b
}

var stylesRoot = regexp.MustCompile(`<((?:[\w.-]+:)?)styleSheet(?:\s[^>]*)?>`)

// styleLists are the elements of a styles part in their order, each with its first
// where it has to have one.
var styleLists = []struct{ name, first string }{
	{"numFmts", ""},
	{"fonts", `<font><sz val="11"/><name val="Calibri"/></font>`},
	{"fills", `<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>`},
	{"borders", `<border><left/><right/><top/><bottom/><diagonal/></border>`},
	{"cellStyleXfs", `<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>`},
	{"cellXfs", `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`},
	{"cellStyles", `<cellStyle name="Normal" xfId="0" builtinId="0"/>`},
	{"dxfs", ""}, {"tableStyles", ""}, {"colors", ""}, {"extLst", ""},
}

// namedFont gives the first font, which stands after from, the name and size it is
// drawn with where it says none.
func namedFont(b []byte, from int, prefix string) []byte {
	font := regexp.MustCompile(`^(?s:\s*|\s*<!--.*?-->\s*)<` + regexp.QuoteMeta(prefix) + `font(?:\s[^>]*?)?(/>|>)`).FindSubmatchIndex(b[from:])
	if font == nil {
		return b
	}
	open, body := from+font[2], from+font[1]
	shut := "</" + prefix + "font>"
	if string(b[open:body]) == "/>" {
		return append(append(bytes.Clone(b[:open]), "><"+prefix+`sz val="11"/><`+prefix+`name val="Calibri"/>`+shut...), b[body:]...)
	}
	end := bytes.Index(b[body:], []byte(shut))
	if end < 0 {
		return b
	}
	end += body
	add := ""
	for _, el := range []struct{ name, val string }{{"sz", "11"}, {"name", "Calibri"}} {
		if !regexp.MustCompile(`<` + regexp.QuoteMeta(prefix) + el.name + `\s[^>]*\bval=`).Match(b[body:end]) {
			add += "<" + prefix + el.name + ` val="` + el.val + `"/>`
		}
	}
	if add == "" {
		return b
	}
	return append(append(bytes.Clone(b[:end]), add...), b[end:]...)
}

// fillStyles has excelize read a styles part that lacks something with it put in.
func fillStyles(f *excelize.File) {
	v, ok := f.Pkg.Load(stylesPart)
	b, isBytes := v.([]byte)
	if !ok || !isBytes {
		return
	}
	if now := wholeStyles(b); len(now) != len(b) {
		f.Pkg.Store(stylesPart, now)
		f.Styles = nil // read from there when next asked for
	}
}

// numberedRows gives a sheet's part with the number of each row and the reference of
// each cell, which a file may leave out: excelize keeps nothing of a row without.
func numberedRows(b []byte) []byte {
	if !unnumbered(b) {
		return b
	}
	in, row, col := false, 0, 0
	return anyTag.ReplaceAllFunc(b, func(tag []byte) []byte {
		g := rowOrCell.FindSubmatch(tag)
		if g == nil {
			return tag
		}
		if name := string(g[2]); name == "sheetData" {
			in = len(g[1]) == 0 && tag[len(tag)-2] != '/'
			return tag
		} else if !in || len(g[1]) > 0 {
			return tag
		} else if name == "row" {
			row, col = row+1, 0
			if v, ok := tagAttr(tag, "r"); ok {
				if n, err := strconv.Atoi(v); err == nil {
					row = n
				}
				return tag
			}
			return withAttr(tag, len(g[0]), "r", strconv.Itoa(row))
		}
		col++
		if v, ok := tagAttr(tag, "r"); ok {
			if _, c, ok := grid.ParseCell(v); ok {
				col = c
			}
			return tag
		}
		if col > grid.MaxCols {
			return tag
		}
		return withAttr(tag, len(g[0]), "r", grid.CellName(row, col))
	})
}

var rowOrCell = regexp.MustCompile(`^<(/?)(?:[\w.-]+:)?(sheetData|row|c)\b`)

func withAttr(tag []byte, at int, name, value string) []byte {
	return []byte(string(tag[:at]) + ` ` + name + `="` + value + `"` + string(tag[at:]))
}

// unnumbered tells whether a row or a cell may lack its number: quickly, by how most are
// written, and else one by one.
func unnumbered(b []byte) bool {
	from := bytes.Index(b, []byte("sheetData"))
	if from < 0 {
		return false
	}
	b = b[from:]
	if to := bytes.LastIndex(b, []byte("sheetData>")); to > 0 {
		b = b[:to]
	}
	count := func(s string) int { return bytes.Count(b, []byte(s)) }
	if count("<row") == count(`<row r="`) && count("<c") == count(`<c r="`) && !bytes.Contains(b, []byte(":row")) {
		return false
	}
	for _, tag := range anyTag.FindAll(b, -1) {
		if g := rowOrCell.FindSubmatch(tag); g != nil && len(g[1]) == 0 && string(g[2]) != "sheetData" {
			if _, ok := tagAttr(tag, "r"); !ok {
				return true
			}
		}
	}
	return false
}
