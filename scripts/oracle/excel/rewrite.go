package excel

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"regexp"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

var (
	sheetDataRE = regexp.MustCompile(`(?s)<((?:\w+:)?)sheetData\s*(?:/>|>.*</(?:\w+:)?sheetData>)`)
	rowRE       = regexp.MustCompile(`(?s)<(?:\w+:)?row\b([^>]*?)(?:/>|>(.*?)</(?:\w+:)?row>)`)
	cellRE      = regexp.MustCompile(`(?s)<(?:\w+:)?c\b((?:[^>"]|"[^"]*")*?)(?:/>|>(.*?)</(?:\w+:)?c>)`)
	valueRE     = regexp.MustCompile(`(?s)<(?:\w+:)?(?:v|is)\b[^>]*?(?:/>|>.*?</(?:\w+:)?(?:v|is)>)`)
	hasFormula  = regexp.MustCompile(`<(?:\w+:)?f\b`)
	typeAttr    = regexp.MustCompile(`\s(?:t|vm)="[^"]*"`)
	refAttr     = regexp.MustCompile(`\sr="([^"]*)"`)
	calcFlag    = regexp.MustCompile(`\s(?:fullCalcOnLoad|forceFullCalc)="[^"]*"`)
)

// Strip takes out every result a file stores for its formulas, as if no
// program had computed them yet.
func (b *Book) Strip() ([]byte, error) {
	return b.rewrite(func(s *Sheet, at [2]int, isFormula bool) (Value, bool) {
		return Value{}, isFormula || s.Filled(at[0], at[1])
	})
}

// Inject stores answers as the results of the file's formulas, and takes
// out the mark that asks for a recalculation, so that sheets reads them as
// results Excel vouches for. answers gives a cell's value.
func (b *Book) Inject(answers func(sheet string, row, col int) (Value, bool)) ([]byte, error) {
	return b.rewrite(func(s *Sheet, at [2]int, isFormula bool) (Value, bool) {
		if c := s.Cells[at]; !isFormula && !s.Filled(at[0], at[1]) && c != nil && c.V.Kind != Blank {
			return Value{}, false // a constant
		}
		v, ok := answers(s.Name, at[0], at[1])
		return v, ok && (isFormula || v.Kind != Blank)
	})
}

// Filled tells whether a cell lies in an array formula's stored result.
func (s *Sheet) Filled(row, col int) bool {
	for _, a := range s.arrays() {
		if a.Contains(row, col) {
			return true
		}
	}
	return false
}

func (s *Sheet) arrays() []grid.Range {
	if s.fills == nil {
		s.fills = []grid.Range{}
		for _, c := range s.Cells {
			if c.Kind == Legacy || c.Kind == Dynamic {
				s.fills = append(s.fills, c.Fill)
			}
		}
	}
	return s.fills
}

// rewrite writes the file again with other results: set gives a cell's, and
// whether to change it. Cells the file lacks are asked about too, as far as
// Extra says a sheet reaches.
func (b *Book) rewrite(set func(s *Sheet, at [2]int, isFormula bool) (Value, bool)) ([]byte, error) {
	changed := map[string][]byte{}
	for _, s := range b.Sheets {
		data := b.files[s.part]
		loc := sheetDataRE.FindIndex(data)
		if loc == nil {
			continue
		}
		p := string(sheetDataRE.FindSubmatch(data)[1])
		type rowX struct {
			attrs string
			cells map[int]string
		}
		rows := map[int]*rowX{}
		done := map[[2]int]bool{}
		n := 0
		for _, m := range rowRE.FindAllSubmatch(data[loc[0]:loc[1]], -1) {
			n++
			if r := refAttr.FindSubmatch(m[1]); r != nil {
				fmt.Sscan(string(r[1]), &n)
			}
			rx := &rowX{attrs: string(m[1]), cells: map[int]string{}}
			rows[n] = rx
			col := 0
			for _, c := range cellRE.FindAllSubmatch(m[2], -1) {
				col++
				if r := refAttr.FindSubmatch(c[1]); r != nil {
					_, col, _ = grid.ParseCell(string(r[1]))
				}
				at := [2]int{n, col}
				done[at] = true
				isF := hasFormula.Match(c[2])
				v, ok := set(s, at, isF)
				if !ok {
					rx.cells[col] = string(c[0])
					continue
				}
				rx.cells[col] = cellXML(p, typeAttr.ReplaceAllString(string(c[1]), ""), valueRE.ReplaceAllString(string(c[2]), ""), v)
			}
		}
		for r := 1; r <= s.Extra[0]; r++ {
			for c := 1; c <= s.Extra[1]; c++ {
				at := [2]int{r, c}
				if done[at] {
					continue
				}
				if v, ok := set(s, at, false); ok && v.Kind != Blank {
					if rows[r] == nil {
						rows[r] = &rowX{attrs: fmt.Sprintf(` r="%d"`, r), cells: map[int]string{}}
					}
					rows[r].cells[c] = cellXML(p, fmt.Sprintf(` r="%s"`, grid.CellName(r, c)), "", v)
				}
			}
		}
		var out strings.Builder
		fmt.Fprintf(&out, "<%ssheetData>", p)
		for _, r := range sorted(rows) {
			fmt.Fprintf(&out, "<%srow%s>", p, rows[r].attrs)
			for _, c := range sorted(rows[r].cells) {
				out.WriteString(rows[r].cells[c])
			}
			fmt.Fprintf(&out, "</%srow>", p)
		}
		fmt.Fprintf(&out, "</%ssheetData>", p)
		changed[s.part] = append(append(append([]byte{}, data[:loc[0]]...), out.String()...), data[loc[1]:]...)
	}
	for name, d := range b.files {
		if strings.HasSuffix(name, "workbook.xml") {
			changed[name] = calcFlag.ReplaceAll(d, nil)
		}
	}
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for _, name := range b.order {
		d := b.files[name]
		if c, ok := changed[name]; ok {
			d = c
		}
		w, err := zw.Create(name)
		if err != nil {
			return nil, err
		}
		if _, err := w.Write(d); err != nil {
			return nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return nil, err
	}
	return buf.Bytes(), nil
}

func cellXML(prefix, attrs, inner string, v Value) string {
	t, text := "", ""
	switch v.Kind {
	case Number:
		text = v.String()
	case Text:
		t, text = ` t="str"`, escape(v.Str)
	case Bool:
		t, text = ` t="b"`, "0"
		if v.Bool {
			text = "1"
		}
	case Error:
		t, text = ` t="e"`, v.Str
	}
	val := ""
	if v.Kind != Blank {
		val = fmt.Sprintf(`<%sv>%s</%sv>`, prefix, text, prefix)
	}
	return fmt.Sprintf(`<%sc%s%s>%s%s</%sc>`, prefix, attrs, t, inner, val, prefix)
}

func sorted[V any](m map[int]V) []int {
	out := make([]int, 0, len(m))
	for k := range m {
		out = append(out, k)
	}
	sort.Ints(out)
	return out
}

// Anonymous takes who saved a workbook, and where, out of it.
func Anonymous(data []byte) ([]byte, error) {
	z, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	var out bytes.Buffer
	w := zip.NewWriter(&out)
	for _, f := range z.File {
		r, err := f.Open()
		if err != nil {
			return nil, err
		}
		b, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			return nil, err
		}
		switch f.Name {
		case "docProps/core.xml":
			b = person.ReplaceAll(b, []byte("$1$3"))
		case "xl/workbook.xml":
			b = savedAt.ReplaceAll(b, []byte("$1$3"))
		}
		if strings.HasSuffix(f.Name, ".rels") {
			b = ownPath.ReplaceAll(b, []byte("$1$2")) // a consolidation names its file's folder
		}
		part, err := w.Create(f.Name)
		if err != nil {
			return nil, err
		}
		part.Write(b)
	}
	if err := w.Close(); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

var (
	person  = regexp.MustCompile(`(<(?:dc:creator|cp:lastModifiedBy)>)([^<]*)(<)`)
	ownPath = regexp.MustCompile(`(Target=")(?:file://)?/(?:Users|private|var)/[^"]*/([^"/]*")`)
	savedAt = regexp.MustCompile(`(absPath[^>]* url=")([^"]*)(")`)
)
