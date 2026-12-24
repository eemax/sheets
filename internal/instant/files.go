package main

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"strings"
)

// The files are made up here, the same each time: a list of products as people
// keep them, its texts in the shared strings, as Excel has it.

var (
	things  = []string{"Jacket", "Shirt", "Mug", "Cap", "Bag", "Towel", "Vest", "Bottle", "Sock", "Glove"}
	colours = []string{"Black", "White", "Navy", "Red", "Moss", "Sand", "Grey", "Sky"}
	groups  = []string{"Alder", "Birch", "Cedar", "Elm", "Fir", "Hazel", "Juniper", "Larch", "Maple", "Oak", "Pine", "Rowan"}
	states  = []string{"Open", "Done", "Late", "Held"}
	heads   = []string{"Code", "Name", "Group", "Colour", "Size", "State", "Units", "Cost", "Price", "Weight", "Made", "Note"}
)

type cell struct {
	text    string // or
	num     float64
	style   int // 1 is a head, 2 0.00, 3 a date
	formula string
}

// product is row i of the list, from 0.
func product(i int) []cell {
	n := i*7919 + i/13 // about at random, and the same each time
	c := []cell{
		{text: fmt.Sprintf("P-%06d", (i*48271+11)%1000003)},
		{text: things[n%10] + " " + colours[n/10%8] + " " + fmt.Sprint(n%400)},
		{text: groups[n/7%12]}, {text: colours[n/10%8]},
		{text: []string{"XS", "S", "M", "L", "XL"}[n/3%5]},
		{text: states[n/11%4]},
		{num: float64(n % 977)},
		{num: float64(n%20011) / 100, style: 2},
		{num: float64(n%50021) / 100, style: 2},
		{num: float64(n%3000) / 1000},
		{num: float64(44000 + n%2000), style: 3},
		{},
	}
	if n%5 == 0 {
		c[11].text = "check " + fmt.Sprint(n%60)
	}
	return c
}

// covered puts a sheet of three rows before a workbook's own, as many have: a
// program that opens one draws that first.
func covered(data []byte) []byte {
	in, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		fatal(err)
	}
	var out bytes.Buffer
	z := zip.NewWriter(&out)
	put := func(name, s string) {
		w, _ := z.Create(name)
		_, _ = w.Write([]byte(s))
	}
	for _, f := range in.File {
		r := must(f.Open())
		s := string(must(io.ReadAll(r)))
		for _, x := range [][2]string{
			{`<sheets>`, `<sheets><sheet name="Cover" sheetId="2" r:id="rId9"/>`},
			{`</Relationships>`, `<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`},
			{`</Types>`, `<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`},
		} {
			if x[0] != `</Relationships>` || f.Name == "xl/_rels/workbook.xml.rels" {
				s = strings.Replace(s, x[0], x[1], 1)
			}
		}
		put(f.Name, s)
	}
	put("xl/worksheets/sheet2.xml", `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Products</t></is></c></row><row r="3"><c r="A3"><v>2026</v></c></row></sheetData></worksheet>`)
	_ = z.Close()
	return out.Bytes()
}

// xlsxOf writes a workbook of one sheet, Products, of rows under heads.
func xlsxOf(heads []string, rows int, row func(i int) []cell) []byte {
	var sheet, shared strings.Builder
	at := map[string]int{}
	str := func(s string) int {
		n, ok := at[s]
		if !ok {
			n = len(at)
			at[s] = n
			fmt.Fprintf(&shared, "<si><t>%s</t></si>", s)
		}
		return n
	}
	const ns = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`
	const top = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"
	sheet.WriteString(top + `<worksheet ` + ns + `><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="12" customWidth="1"/><col min="2" max="2" width="24" customWidth="1"/></cols><sheetData>`)
	put := func(r int, cells []cell) {
		fmt.Fprintf(&sheet, `<row r="%d" spans="1:%d">`, r, len(cells))
		for i, c := range cells {
			ref := fmt.Sprintf("%c%d", 'A'+i, r)
			style := ""
			if c.style > 0 {
				style = fmt.Sprintf(` s="%d"`, c.style)
			}
			switch {
			case c.formula != "":
				fmt.Fprintf(&sheet, `<c r="%s"%s><f>%s</f><v>%v</v></c>`, ref, style, c.formula, c.num)
			case c.text != "":
				fmt.Fprintf(&sheet, `<c r="%s"%s t="s"><v>%d</v></c>`, ref, style, str(c.text))
			case c.num != 0 || c.style > 0:
				fmt.Fprintf(&sheet, `<c r="%s"%s><v>%v</v></c>`, ref, style, c.num)
			}
		}
		sheet.WriteString("</row>")
	}
	head := make([]cell, len(heads))
	for i, h := range heads {
		head[i] = cell{text: h, style: 1}
	}
	put(1, head)
	for i := range rows {
		put(i+2, row(i))
	}
	sheet.WriteString(`</sheetData></worksheet>`)
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	const kind = "application/vnd.openxmlformats-officedocument.spreadsheetml."
	var out bytes.Buffer
	z := zip.NewWriter(&out)
	for _, p := range [][2]string{
		{"[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="` + kind + `sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="` + kind + `worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="` + kind + `styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="` + kind + `sharedStrings+xml"/></Types>`},
		{"_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="` + rel + `/officeDocument" Target="xl/workbook.xml"/></Relationships>`},
		{"xl/workbook.xml", `<workbook ` + ns + ` xmlns:r="` + rel + `"><sheets><sheet name="Products" sheetId="1" r:id="rId1"/></sheets></workbook>`},
		{"xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="` + rel + `/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="` + rel + `/styles" Target="styles.xml"/><Relationship Id="rId3" Type="` + rel + `/sharedStrings" Target="sharedStrings.xml"/></Relationships>`},
		{"xl/worksheets/sheet1.xml", sheet.String()},
		{"xl/styles.xml", `<styleSheet ` + ns + `><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`},
		{"xl/sharedStrings.xml", fmt.Sprintf(`<sst %s uniqueCount="%d">%s</sst>`, ns, len(at), shared.String())},
	} {
		w, _ := z.Create(p[0])
		if !strings.HasPrefix(p[1], "<?xml") {
			p[1] = top + p[1]
		}
		_, _ = w.Write([]byte(p[1]))
	}
	_ = z.Close()
	return out.Bytes()
}

func csvOf(rows int) []byte {
	var b bytes.Buffer
	b.WriteString(strings.Join(heads, ",") + "\n")
	for i := range rows {
		for k, c := range product(i) {
			if k > 0 {
				b.WriteByte(',')
			}
			switch {
			case c.text != "":
				b.WriteString(c.text)
			case k == 10:
				fmt.Fprintf(&b, "%d-%02d-%02d", 2020+i%6, 1+i%12, 1+i%28)
			case k < 11:
				fmt.Fprint(&b, c.num)
			}
		}
		b.WriteByte('\n')
	}
	return b.Bytes()
}

// sums is a sheet of formulas, ten to a row, each of which reads the one before.
func sums(rows int) []byte {
	heads := []string{"Code", "Units"}
	for i := range 10 {
		heads = append(heads, fmt.Sprintf("Step %d", i+1))
	}
	return xlsxOf(heads, rows, func(i int) []cell {
		v := float64(i%90 + 1)
		out := []cell{{text: fmt.Sprintf("P-%06d", i)}, {num: v}}
		for k := range 10 {
			v += float64(k + 1)
			out = append(out, cell{num: v, formula: fmt.Sprintf("%c%d+%d", 'B'+k, i+2, k+1)})
		}
		return out
	})
}

type file struct {
	name, what   string
	data         func() []byte
	rows, cols   int
	column, cond string // a filter
	choices      string // a column whose choices are asked
	sort         string
}

var files = []file{
	{"large.xlsx", "100,000 by 12", func() []byte { return xlsxOf(heads, 100_000, product) }, 100_001, 12, "Group", "= Birch", "Name", "Price"},
	{"cover.xlsx", "the same after a sheet of 3 rows", func() []byte { return covered(xlsxOf(heads, 100_000, product)) }, 100_001, 12, "Group", "= Birch", "Name", "Price"},
	{"large.csv", "100,000 by 12", func() []byte { return csvOf(100_000) }, 100_001, 12, "Group", "= Birch", "Name", "Price"},
	{"formulas.xlsx", "40,000 formulas", func() []byte { return sums(4_000) }, 4_001, 12, "Step 9", "> 60", "Units", "Step 10"},
	{"ordinary.xlsx", "300 by 12", func() []byte { return xlsxOf(heads, 300, product) }, 301, 12, "Group", "= Birch", "Name", "Price"},
}
