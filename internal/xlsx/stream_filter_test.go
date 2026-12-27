package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"html"
	"io"
	"os"
	"path/filepath"
	"reflect"
	"regexp"
	"slices"
	"sort"
	"strings"
	"sync/atomic"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/testwork"
	"github.com/xuri/excelize/v2"
)

// filteredWith makes one change of a filter on a workbook and gives the file, what
// was said of it, and whether it streamed.
func filteredWith(t *testing.T, data []byte, sheet string, o FilterOptions, full bool) (out []byte, said string, streamed bool) {
	t.Helper()
	path := filepath.Join(t.TempDir(), "b.xlsx")
	must(t, os.WriteFile(path, data, 0o644))
	var e interface {
		Filter(string, FilterOptions) (FilterResult, error)
		Save(bool) error
		Workbook() *grid.Workbook
		Warnings() []string
		Effects() []Effects
		Close() error
	}
	var a *Auto
	var err error
	if full {
		e, err = OpenEditor(path, false)
	} else {
		a, err = OpenAuto(path, data)
		a.allow(time.Hour)
		e = a
	}
	must(t, err)
	defer e.Close()
	res, err := e.Filter(sheet, o)
	if err != nil {
		return data, err.Error(), a != nil && a.Streaming()
	}
	must(t, e.Save(false))
	out, err = os.ReadFile(path)
	must(t, err)
	streamed = a != nil && a.Streaming()
	if streamed { // the workbook it leaves in memory is the file's
		sameGrid(t, e.Workbook(), out, fmt.Sprintf("%s %+v", sheet, o))
	}
	says := []string{fmt.Sprintf("%+v", res)}
	seen := map[string]bool{}
	for _, ef := range e.Effects() {
		if ef.Hid {
			seen["hides rows"] = true
		}
		for _, c := range ef.Results {
			seen[fmt.Sprintf("result %+v", c)] = true
		}
		if ef.Written.Len()+len(ef.Ops)+len(ef.Looks)+len(ef.Kept)+len(ef.Apart)+len(ef.Went) > 0 {
			seen[fmt.Sprintf("other %+v", ef)] = true
		}
	}
	for _, w := range e.Warnings() {
		seen["warning "+w] = true
	}
	for s := range seen {
		says = append(says, s)
	}
	sort.Strings(says)
	return out, strings.Join(says, "\n"), streamed
}

// sameGrid holds a workbook in memory to the file it is of.
func sameGrid(t *testing.T, now *grid.Workbook, file []byte, label string) {
	t.Helper()
	as, err := ReadBytes(file)
	must(t, err)
	for i, want := range as.Sheets {
		if got := now.Sheets[i].Used(); got != want.Used() {
			t.Errorf("%s: %s is %s in memory, %s in the file", label, want.Name, got, want.Used())
		}
		got := now.Sheets[i]
		for _, f := range []string{"Name", "Hidden", "Merges", "HiddenRows", "HiddenCols", "Outline", "Filter", "FilterMode", "FilterChoice", "FilterXML", "Tables", "Notes", "Links", "Spills", "Arrays", "WhatIf"} {
			x, y := reflect.ValueOf(got).Elem().FieldByName(f).Interface(), reflect.ValueOf(want).Elem().FieldByName(f).Interface()
			if f == "Tables" { // of a filter's element, what is chosen counts
				x, y = chosenIn(got.Tables), chosenIn(want.Tables)
			} else if f == "FilterXML" {
				x, y = chosenXML(got.FilterXML), chosenXML(want.FilterXML)
			}
			if fmt.Sprintf("%+v", x) != fmt.Sprintf("%+v", y) {
				t.Errorf("%s: %s of %s in memory\n%+v\nin the file\n%+v", label, f, want.Name, x, y)
			}
		}
		want.Each(want.Used().Union(got.Used()), func(r, c int, w *grid.Cell) {
			g := got.Get(r, c)
			if w.Pending && g.Pending { // tried already, in memory
				g.Computed = w.Computed
			}
			if fmt.Sprintf("%+v", g) != fmt.Sprintf("%+v", *w) {
				t.Errorf("%s: %s!%s in memory %+v, in the file %+v", label, want.Name, grid.CellName(r, c), g, *w)
			}
		})
	}
	charts := slices.ContainsFunc(as.Sheets, func(s *grid.Sheet) bool { return len(s.Charts) > 0 }) // may be given names as the file is written
	if now.Styled != as.Styled && !charts || !reflect.DeepEqual(now.Names, as.Names) || !reflect.DeepEqual(now.Formats, as.Formats) {
		t.Errorf("%s: names in memory %d %v, in the file %d %v", label, now.Styled, now.Names, as.Styled, as.Names)
	}
	if (now.Resolver == nil) != (as.Resolver == nil) {
		t.Errorf("%s: formulas without a result in memory: %v, in the file: %v", label, now.Resolver != nil, as.Resolver != nil)
	}
}

func chosenXML(el string) string {
	if f, _ := filter.Parse(el); f != nil {
		return f.XML()
	}
	return ""
}

func chosenIn(tables []grid.NamedTable) []grid.NamedTable {
	tables = slices.Clone(tables)
	for i := range tables {
		tables[i].FilterXML = chosenXML(tables[i].FilterXML)
	}
	return tables
}

// filterCases are changes to try on a sheet's filters, one after the other.
func filterCases(wb *grid.Workbook, s *grid.Sheet) (out [][]FilterOptions) {
	try := func(o FilterOptions, at grid.Range) {
		col := func(n int) int { return min(at.C1+n, at.C2) }
		shown := func(col int) string {
			for r := at.R1 + 1; r <= at.R2; r++ {
				if c, ok := filter.CellOf(wb, wb.Value(s, r, col)); ok && c.Shown != "" && !strings.ContainsAny(c.Shown, ",*?~\"") {
					return "= " + c.Shown
				}
			}
			return "blank"
		}
		with := func(f func(o *FilterOptions)) FilterOptions { x := o; f(&x); return x }
		alone := with(func(o *FilterOptions) { o.Range = grid.Range{} })
		on := func(f func(o *FilterOptions)) FilterOptions { x := alone; f(&x); return x }
		out = append(out, []FilterOptions{
			with(func(o *FilterOptions) { o.Set = []FilterChoice{{Col: col(0), Cond: shown(col(0))}} }),
			on(func(o *FilterOptions) { o.Set = []FilterChoice{{Col: col(1), Cond: "not blank"}} }),
			on(func(o *FilterOptions) { o.Reapply = true }),
			on(func(o *FilterOptions) { o.Alone, o.Set = true, []FilterChoice{{Col: col(2), Cond: "bottom 2"}} }),
			on(func(o *FilterOptions) { o.Clear = []int{col(1)} }),
			on(func(o *FilterOptions) { o.All = true }),
			on(func(o *FilterOptions) { o.Set = []FilterChoice{{Col: col(1), Cond: shown(col(1))}} }),
			on(func(o *FilterOptions) { o.Off = true }),
			on(func(o *FilterOptions) { o.Reapply = true }), // refused
		})
	}
	for _, x := range s.Tables {
		try(FilterOptions{Table: x.Name}, x.Range)
	}
	if s.Filter.R1 > 0 {
		try(FilterOptions{}, s.Filter)
	}
	for _, reg := range analyze.Regions(wb, s) {
		if r := (grid.Range{R1: reg.HeaderRow, C1: reg.Range.C1, R2: reg.Body.R2, C2: reg.Range.C2}); reg.IsTable() && s.TableAt(r) == nil && s.Filter.R1 == 0 {
			try(FilterOptions{Range: r}, r)
			break
		}
	}
	if u := s.Used(); len(out) == 0 && u.Rows() > 2 {
		u.R2-- // what is right below is taken in, or said
		try(FilterOptions{Range: u}, u)
	}
	return out
}

// TestFilterMatchesFull filters every sheet of the workbooks kept for tests with
// both editors: of a workbook with many sheets a few, spread over it, and under the
// race detector one. SHEETS_FILTER_ALL=1 takes every sheet, for a few minutes (of sheets
// with charts in the house style, one of a kind).
func TestFilterMatchesFull(t *testing.T) {
	if os.Getenv("SHEETS_STREAM") == "never" {
		t.Skip("the full editor only")
	}
	var books []string
	for _, at := range []string{"testdata/*.xlsx", "testdata/*/*.xlsx", "../fuzz/testdata/pool/*.xlsx", "../cli/testdata/excel-edits/books/*.xlsx"} {
		found, err := filepath.Glob(at)
		must(t, err)
		books = append(books, found...)
	}
	var streamed, handed atomic.Int64
	t.Run("books", func(t *testing.T) {
		for i, book := range books {
			if testwork.Sampling() || testwork.Whole() {
				if !testwork.Take(i, len(books)) && filepath.Base(book) != "aud_plain.xlsx" && filepath.Base(book) != "table_xlsxwriter.xlsx" {
					continue
				}
			} else if raceSlow > 1 && i%8 != 0 {
				continue // the race detector: what it finds; the plain run has them all
			}
			data, err := os.ReadFile(book)
			must(t, err)
			wb, err := ReadBytes(data)
			if err != nil {
				continue
			}
			if filepath.Base(book) == "refused.xlsx" {
				continue // merges that overlap, which excelize puts right
			}
			t.Run(filepath.Base(book), func(t *testing.T) {
				t.Parallel()
				tried := oneOfAKind(t, data)
				sheets := slices.DeleteFunc(slices.Clone(wb.Sheets), func(s *grid.Sheet) bool { return !tried(s.Name) })
				if most := map[bool]int{true: 1, false: 4}[raceSlow > 1]; len(sheets) > most && os.Getenv("SHEETS_FILTER_ALL") == "" {
					few := make([]*grid.Sheet, most)
					for n := range few {
						few[n] = sheets[(i+n*len(sheets)/most)%len(sheets)]
					}
					sheets = few
				}
				for _, sh := range sheets {
					cases := filterCases(wb, sh)
					if most := map[bool]int{true: 1, false: 2}[raceSlow > 1]; len(cases) > most {
						cases = cases[:most]
					}
					for _, steps := range cases {
						if raceSlow > 1 && len(sh.Charts) > 0 {
							steps = steps[:2] // charts are read anew for each change: the plain run has them all
						}
						now := data
						for i, o := range steps {
							label := fmt.Sprintf("%s %s step %d %+v", book, sh.Name, i, o)
							stream, got, did := filteredWith(t, now, sh.Name, o, false)
							if !did {
								if handed.Add(1); testing.Verbose() {
									t.Logf("handed over: %s", label)
								}
								now = stream
								continue
							}
							streamed.Add(1)
							full, want, _ := filteredWith(t, now, sh.Name, o, true)
							if got != want {
								t.Errorf("%s: the full editor says\n%.2500s\nthe streaming one\n%.2500s", label, want, got)
							}
							dir := t.TempDir()
							a, b := filepath.Join(dir, "full.xlsx"), filepath.Join(dir, "stream.xlsx")
							must(t, os.WriteFile(a, full, 0o644))
							must(t, os.WriteFile(b, stream, 0o644))
							first, second := sameFile(t, a, b, label)
							sameOutside(t, first, second, full, stream, label)
							if t.Failed() {
								return
							}
							now = stream
						}
					}
				}
			})
		}
	})
	t.Logf("%d changes streamed, %d handed over", streamed.Load(), handed.Load())
	if raceSlow == 1 && streamed.Load() < 700 {
		t.Errorf("only %d changes of filters streamed", streamed.Load())
	}
}

// sameOutside holds what two files say of filters outside the cells to each other.
func sameOutside(t *testing.T, a, b *grid.Workbook, full, stream []byte, label string) {
	t.Helper()
	for i, x := range a.Sheets {
		y := b.Sheets[i]
		if x.FilterMode != y.FilterMode || x.FilterChoice != y.FilterChoice || fmt.Sprintf("%+v", x.Outline) != fmt.Sprintf("%+v", y.Outline) {
			t.Errorf("%s: %s: full %v %v %+v, stream %v %v %+v", label, x.Name, x.FilterMode, x.FilterChoice, x.Outline, y.FilterMode, y.FilterChoice, y.Outline)
		}
		fx, _ := filter.Parse(x.FilterXML)
		fy, _ := filter.Parse(y.FilterXML)
		if fx != nil && fy != nil && fx.XML() != fy.XML() {
			t.Errorf("%s: %s: full %s, stream %s", label, x.Name, fx.XML(), fy.XML())
		}
	}
	hidden := func(data []byte) (out []string) { // each once: excelize leaves a second one of a sheet be
		p, _, err := openPkg(data)
		must(t, err)
		at, _, _, err := p.workbookParts()
		must(t, err)
		wb, err := p.read(at)
		must(t, err)
		for _, m := range definedNameEl.FindAllSubmatch(wb, -1) {
			index, _ := attrOf(m[1], "localSheetId")
			hid, _ := attrOf(m[1], "hidden")
			comment, _ := attrOf(m[1], "comment")
			if name := string(m[2]); strings.HasPrefix(name, "_") {
				ref := html.UnescapeString(string(m[3]))
				if sheet, r, ok := parseAbsRef(ref); ok { // one quotes every sheet's name
					ref = absRef(sheet, r)
				}
				out = append(out, fmt.Sprint(name, " ", index, " ", truthy(hid), " ", comment, " ", ref))
			}
		}
		sort.Strings(out)
		return slices.Compact(out)
	}
	if x, y := hidden(full), hidden(stream); !reflect.DeepEqual(x, y) {
		t.Errorf("%s: names\nfull   %q\nstream %q", label, x, y)
	}
}

// A sheet with what a filter's change goes around: rows not in the file, a folded
// group, what stands between the rows and the filter, a custom view with a filter of
// its own, an apostrophe in the name. Then a table on a sheet beside one.
func TestFilterParts(t *testing.T) {
	if os.Getenv("SHEETS_STREAM") == "never" {
		t.Skip("the full editor only")
	}
	const ns = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
	const kind = "application/vnd.openxmlformats-officedocument.spreadsheetml."
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
	row := func(r int, attrs, a string, b int) string {
		return fmt.Sprintf(`<row r="%d"%s><c r="A%d" t="str"><v>%s</v></c><c r="B%d"><v>%d</v></c></row>`, r, attrs, r, a, r, b)
	}
	sheet := func(pr, rows, after string) string {
		return `<worksheet ` + ns + `>` + pr + `<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Kind</t></is></c><c r="B1" t="inlineStr"><is><t>Units</t></is></c><c r="D1"><f>SUBTOTAL(109,B2:B9)</f><v>28</v></c><c r="E1"><f>D1*2</f><v>56</v></c></row>` + rows + `</sheetData>` + after + `</worksheet>`
	}
	const fold = ` hidden="1" outlineLevel="1"`
	var zipped bytes.Buffer
	zw := zip.NewWriter(&zipped)
	for _, part := range [][2]string{
		{"[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="` + kind + `sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="` + kind + `worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="` + kind + `worksheet+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="` + kind + `table+xml"/></Types>`},
		{"_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="` + rel + `officeDocument" Target="xl/workbook.xml"/></Relationships>`},
		{"xl/workbook.xml", `<workbook ` + ns + `><sheets><sheet name="Bob's &amp; Co" sheetId="1" r:id="rId1"/><sheet name="T" sheetId="2" r:id="rId2"/></sheets></workbook>`},
		{"xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="` + rel + `worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="` + rel + `worksheet" Target="worksheets/sheet2.xml"/></Relationships>`},
		{"xl/worksheets/sheet1.xml", sheet(`<sheetPr><tabColor rgb="FF00AA00"/></sheetPr>`, row(2, fold, "ash", 1)+row(3, fold, "bay", 2)+row(4, ` collapsed="1"`, "ash", 3)+row(6, "", "cob", 4)+row(7, "", "ash", 5)+row(8, "", "bay", 6)+row(9, "", "ash", 7),
			`<protectedRanges><protectedRange sqref="A1:B2" name="mine"/></protectedRanges><customSheetViews><customSheetView guid="{11111111-2222-3333-4444-555555555555}"><autoFilter ref="A1:B9"/></customSheetView></customSheetViews><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>`)},
		{"xl/worksheets/sheet2.xml", sheet("", row(2, "", "ash", 1)+row(3, "", "bay", 2)+row(4, "", "ash", 3)+row(5, "", "cob", 4)+row(6, "", "ash", 5)+row(7, "", "bay", 6)+row(8, "", "cob", 0)+row(9, "", "ash", 7), `<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`)},
		{"xl/worksheets/_rels/sheet2.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="` + rel + `table" Target="../tables/table1.xml"/></Relationships>`},
		{"xl/tables/table1.xml", `<table ` + ns + ` id="1" name="Stock" displayName="Stock" ref="A1:B9"><autoFilter ref="A1:B9"/><tableColumns count="2"><tableColumn id="1" name="Kind"/><tableColumn id="2" name="Units"/></tableColumns></table>`},
	} {
		w, err := zw.Create(part[0])
		must(t, err)
		_, err = w.Write([]byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" + part[1]))
		must(t, err)
	}
	must(t, zw.Close())
	data := zipped.Bytes()
	own := grid.Range{R1: 1, C1: 1, R2: 9, C2: 2}
	set := func(col int, cond string) []FilterChoice { return []FilterChoice{{Col: col, Cond: cond}} }
	for _, of := range []struct {
		sheet string
		steps []FilterOptions
		shows []string // the rows that show then, of 2 to 9
		sum   []float64
	}{
		{"Bob's & Co", []FilterOptions{{Range: own, Set: set(1, "= ash")}, {Set: set(2, "> 3")}, {Reapply: true}, {Alone: true, Set: set(1, "blank")}, {Alone: true, Set: set(1, "= bay")}, {Clear: []int{1}}, {Set: set(2, "top 2")}, {Off: true}},
			[]string{"2479", "79", "79", "5", "38", "23456789", "89", "23456789"}, []float64{16, 12, 12, 0, 8, 28, 13, 28}},
		{"T", []FilterOptions{{Table: "Stock", Set: set(1, "= ash")}, {Table: "Stock", Set: set(2, "> 3")}, {Table: "Stock", Reapply: true}, {Table: "Stock", All: true}, {Table: "Stock", Set: set(2, "< 3")}, {Table: "Stock", Off: true}},
			[]string{"2469", "69", "69", "23456789", "238", "23456789"}, []float64{16, 12, 12, 28, 3, 28}},
	} {
		now := data
		for i, o := range of.steps {
			label := fmt.Sprintf("%s step %d %+v", of.sheet, i, o)
			stream, got, did := filteredWith(t, now, of.sheet, o, false)
			if !did {
				t.Fatalf("%s: did not stream: %s", label, got)
			}
			full, want, _ := filteredWith(t, now, of.sheet, o, true)
			if got != want {
				t.Errorf("%s: the full editor says\n%s\nthe streaming one\n%s", label, want, got)
			}
			dir := t.TempDir()
			a, b := filepath.Join(dir, "full.xlsx"), filepath.Join(dir, "stream.xlsx")
			must(t, os.WriteFile(a, full, 0o644))
			must(t, os.WriteFile(b, stream, 0o644))
			first, second := sameFile(t, a, b, label)
			sameOutside(t, first, second, full, stream, label)
			sh := read(t, b).Sheet(of.sheet)
			shows := ""
			for r := 2; r <= 9; r++ {
				if !sh.RowHidden(r) {
					shows += fmt.Sprint(r)
				}
			}
			if sum := sh.Get(1, 4).Num; shows != of.shows[i] || sum != of.sum[i] || sh.Get(1, 5).Num != 2*sum {
				t.Errorf("%s: rows %s show, SUBTOTAL says %v (and after it %v), not %s and %v", label, shows, sum, sh.Get(1, 5).Num, of.shows[i], of.sum[i])
			}
			now = stream
		}
	}
}

// After a filter the next edit is the full editor's, and leaves what it would alone.
func TestFilterThenEdit(t *testing.T) {
	data, err := os.ReadFile("testdata/choir.xlsx")
	must(t, err)
	wb, err := ReadBytes(data)
	must(t, err)
	sh := wb.Sheets[0]
	o := filterCases(wb, sh)[0][0]
	var out [2]string
	for i, full := range []bool{true, false} {
		out[i] = filepath.Join(t.TempDir(), "b.xlsx")
		must(t, os.WriteFile(out[i], data, 0o644))
		var e interface {
			editor
			Filter(string, FilterOptions) (FilterResult, error)
			Close() error
		}
		if full {
			e, err = OpenEditor(out[i], false)
		} else {
			e, err = OpenAuto(out[i], data)
		}
		must(t, err)
		_, err = e.Filter(sh.Name, o)
		must(t, err)
		must(t, e.Set(sh.Name, sh.Used().R2+2, 1, input.Parse("12", false)))
		must(t, e.Save(false))
		must(t, e.Close())
	}
	sameFile(t, out[0], out[1], "a filter, then a cell")
}

// A workbook spelled otherwise than Excel spells it, and valid, is filtered and edited
// as the one it is the same as.
func TestFilterRespelled(t *testing.T) {
	plain, err := os.ReadFile("testdata/choir.xlsx")
	must(t, err)
	wb, err := ReadBytes(plain)
	must(t, err)
	sheet := wb.Sheets[0].Name
	tags := regexp.MustCompile(`<[a-zA-Z][^>]*>`)
	inTags := func(from, to string) func(string) string {
		return func(s string) string {
			return tags.ReplaceAllStringFunc(s, func(tag string) string { return strings.ReplaceAll(tag, from, to) })
		}
	}
	const sheetXML, book = "xl/worksheets/sheet1.xml", "xl/workbook.xml"
	o := FilterOptions{Range: grid.Range{R1: 2, C1: 1, R2: 8, C2: 3}, Set: []FilterChoice{{Col: 1, Cond: "<> Bo"}}}
	cells := func(data []byte) (out string) {
		wb, err := ReadBytes(data)
		must(t, err)
		wb.Sheets[0].Each(wb.Sheets[0].Used(), func(r, c int, x *grid.Cell) { out += fmt.Sprintln(r, c, x.Kind, x.Num, x.Text, x.Formula) })
		return out
	}
	for _, name := range []string{"filter", "set"} {
		for what, c := range map[string]struct {
			part string
			edit func(string) string
		}{
			"single quotes":   {sheetXML, inTags(`"`, `'`)},
			"a line for each": {sheetXML, inTags(` `, "\n")},
			"tabs":            {sheetXML, inTags(` `, "\t")},
			"hidden before":   {sheetXML, func(s string) string { return strings.ReplaceAll(s, `<row `, "<row hidden='0' ") }},
			"comments":        {sheetXML, func(s string) string { return strings.ReplaceAll(s, `</row><row`, "</row><!-- x --><row") }},
			"quotes after": {sheetXML, func(s string) string {
				return strings.Replace(s, "</sheetData>", "</sheetData><!-- x --><phoneticPr fontId='1'/>", 1)
			}},
			"a blank in the end of rows": {sheetXML, func(s string) string { return strings.ReplaceAll(s, "</row>", "</row >") }},
			"a > in a value": {sheetXML, func(s string) string {
				return strings.NewReplacer("<row ", `<row x="a>b" `).Replace(s)
			}},
			"and of cells":    {sheetXML, func(s string) string { return strings.ReplaceAll(s, "</c>", "</c\n>") }},
			"and of all rows": {sheetXML, func(s string) string { return strings.ReplaceAll(s, "</sheetData>", "</sheetData >") }},
			"and of the sheets": {book, func(s string) string {
				return strings.NewReplacer("</sheets>", "</sheets >", "</definedNames>", "</definedNames >").Replace(s)
			}},
			"names in singles": {book, inTags(`"`, `'`)},
		} {
			odd := patchZip(t, plain, c.part, c.edit)
			if name == "set" {
				var now [2]string
				for i, data := range [][]byte{plain, odd} {
					at := filepath.Join(t.TempDir(), "a.xlsx")
					must(t, os.WriteFile(at, data, 0o644))
					e, err := OpenAuto(at, data)
					must(t, err)
					must(t, e.Set(sheet, 3, 2, input.Value{Kind: grid.Number, Num: 41}))
					must(t, e.Save(false))
					e.Close()
					out, err := os.ReadFile(at)
					must(t, err)
					now[i] = cells(out)
				}
				if now[0] != now[1] {
					t.Errorf("set, %s:\n%s\nand not\n%s", what, now[1], now[0])
				}
				continue
			}
			var shown [2]string
			for i, data := range [][]byte{plain, odd} {
				out, said, _ := filteredWith(t, data, sheet, o, false)
				again, err := ReadBytes(out)
				must(t, err)
				shown[i] = fmt.Sprint(said, again.Sheets[0].HiddenRows, again.Sheets[0].Filter)
				if hits := strings.Count(partOf(t, out, book), "_FilterDatabase"); hits != 1 {
					t.Errorf("%s: the filter is named %d times", what, hits)
				}
			}
			if shown[0] != shown[1] {
				t.Errorf("%s:\n%s\nand not\n%s", what, shown[1], shown[0])
			}
		}
	}
}

// A filter there already, on a sheet spelled otherwise: applied again, chosen anew and
// cleared, it leaves the part an XML reader opens, and what the plain sheet has.
func TestFilterRespelledAgain(t *testing.T) {
	plain, err := os.ReadFile("testdata/choir.xlsx")
	must(t, err)
	wb, err := ReadBytes(plain)
	must(t, err)
	sheet := wb.Sheets[0].Name
	const sheetXML = "xl/worksheets/sheet1.xml"
	o := FilterOptions{Range: grid.Range{R1: 2, C1: 1, R2: 8, C2: 3}, Set: []FilterChoice{{Col: 1, Cond: "<> Bo"}}}
	plain, _, _ = filteredWith(t, plain, sheet, o, false)
	// Changed by a hand too, as the others are: its results are nobody's word.
	plain = patchZip(t, plain, sheetXML, func(s string) string { return strings.Replace(s, "<sheetData>", "<sheetData >", 1) })
	tags := regexp.MustCompile(`<[a-zA-Z/][^>]*>`)
	spell := func(from ...string) func(string) string {
		return func(s string) string { return tags.ReplaceAllStringFunc(s, strings.NewReplacer(from...).Replace) }
	}
	ends := regexp.MustCompile(`</([a-zA-Z]+)>`)
	for what, edit := range map[string]func(string) string{
		"single quotes": spell(`"`, `'`),
		"lines":         spell(` `, "\n"),
		"blanks at =":   spell(`="`, ` = "`),
		"ends":          func(s string) string { return ends.ReplaceAllString(s, "</$1 >") },
		"all": func(s string) string {
			return ends.ReplaceAllString(spell(`="`, " =\t'", `"`, `'`, ` `, "\n ")(s), "</$1\n>")
		},
	} {
		odd := patchZip(t, plain, sheetXML, edit)
		for how, o := range map[string]FilterOptions{"again": {Reapply: true}, "the same": o, "off": {Off: true}, "clear": {All: true},
			"another": {Range: o.Range, Set: []FilterChoice{{Col: 1, Cond: "= Bo"}}}} {
			var got [2]string
			for i, data := range [][]byte{plain, odd} {
				out, said, _ := filteredWith(t, data, sheet, o, false)
				part := partOf(t, out, sheetXML)
				d := xml.NewDecoder(strings.NewReader(part))
				for {
					tok, err := d.Token()
					if err == io.EOF {
						break
					}
					must(t, err)
					el, _ := tok.(xml.StartElement)
					met := map[xml.Name]bool{}
					for _, a := range el.Attr {
						if met[a.Name] {
							t.Errorf("%s, %s: <%s> has %s twice", what, how, el.Name.Local, a.Name.Local)
						}
						met[a.Name] = true
					}
				}
				again, err := ReadBytes(out)
				must(t, err)
				s := again.Sheets[0]
				got[i] = fmt.Sprint(said, s.HiddenRows, s.Filter, strings.Contains(part, "filterMode"), strings.Count(part, "<filterColumn"))
			}
			if got[0] != got[1] {
				t.Errorf("%s, %s:\n%s\nand not\n%s", what, how, got[1], got[0])
			}
		}
	}
}

// Rows put in and taken out move the filter, the names and the tables of a workbook
// however its parts are spelled.
func TestLinesRespelled(t *testing.T) {
	filtered, err := os.ReadFile("testdata/choir.xlsx")
	must(t, err)
	o := FilterOptions{Range: grid.Range{R1: 2, C1: 1, R2: 8, C2: 3}, Set: []FilterChoice{{Col: 1, Cond: "<> Bo"}}}
	filtered, _, _ = filteredWith(t, filtered, "Attendance", o, false)
	tables, err := os.ReadFile("testdata/tables.xlsx")
	must(t, err)
	named, err := os.ReadFile("testdata/names.xlsx")
	must(t, err)
	tags := regexp.MustCompile(`<[a-zA-Z][^>]*>`)
	parts := regexp.MustCompile(`^xl/(?:workbook|worksheets/sheet\d+|tables/table\d+)\.xml$`)
	tried := 0
	for file, data := range map[string][]byte{"filtered": filtered, "tables": tables, "named": named} {
		zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
		must(t, err)
		moved := func(data []byte) (out string) {
			for _, del := range []bool{false, true} {
				at := filepath.Join(t.TempDir(), "a.xlsx")
				must(t, os.WriteFile(at, data, 0o644))
				e, err := OpenAuto(at, data)
				must(t, err)
				e.allow(time.Hour)
				for _, s := range e.Workbook().Sheets {
					if del {
						err = e.DeleteRows(s.Name, 4, 4)
					} else {
						err = e.InsertRows(s.Name, 4, 2)
					}
					if err != nil {
						out += fmt.Sprintln(err)
					}
				}
				must(t, e.Save(false))
				e.Close()
				b, err := os.ReadFile(at)
				must(t, err)
				wb, err := ReadBytes(b)
				must(t, err)
				out += fmt.Sprintln(wb.Names, strings.Count(partOf(t, b, "xl/workbook.xml"), "_FilterDatabase"))
				for _, m := range definedNameEl.FindAllStringSubmatch(partOf(t, b, "xl/workbook.xml"), -1) {
					if strings.Contains(m[2], "_FilterDatabase") {
						out += m[3] + "\n"
					}
				}
				for _, s := range wb.Sheets {
					out += fmt.Sprintln(s.Name, s.Filter, s.HiddenRows)
					for _, x := range s.Tables {
						out += fmt.Sprintln(x.Name, x.Range, x.FilterXML)
					}
					s.Each(s.Used(), func(r, c int, x *grid.Cell) { out += fmt.Sprintln(r, c, x.Kind, x.Num, x.Text, x.Formula) })
				}
			}
			return out
		}
		want := moved(data)
		for _, f := range zr.File {
			if !parts.MatchString(f.Name) {
				continue
			}
			for what, r := range map[string]*strings.Replacer{
				"single quotes": strings.NewReplacer(`="`, `='`, `"`, `'`),
				"blanks at =":   strings.NewReplacer(`="`, ` = "`),
				"lines":         strings.NewReplacer(` `, "\n"),
			} {
				tried++
				odd := patchZip(t, data, f.Name, func(s string) string { return tags.ReplaceAllStringFunc(s, r.Replace) })
				if got := moved(odd); got != want {
					t.Errorf("%s, %s of %s: %s", file, what, f.Name, firstApart(got, want))
				}
			}
		}
	}
	if tried < 20 {
		t.Errorf("only %d tried", tried)
	}
}

// Rows and cells may do without their numbers, each then standing after the one before. An
// edit gives them, and goes by them.
func TestEditsWithoutNumbers(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	for row := 1; row <= 4; row++ {
		must(t, f.SetSheetRow("Sheet1", grid.CellName(row, 1), &[]any{row, row * 10, row * 100}))
	}
	must(t, f.SetCellFormula("Sheet1", "D4", "SUM(A1:C3)"))
	var b bytes.Buffer
	must(t, f.Write(&b))
	for what, r := range map[string]*regexp.Regexp{
		"rows":  regexp.MustCompile(`(<row) r="\d+"`),
		"cells": regexp.MustCompile(`(<c) r="\w+"`),
		"both":  regexp.MustCompile(`(<row|<c) r="\w+"`),
		"some":  regexp.MustCompile(`(<c) r="[B-D]\d+"`),
	} {
		data := patchZip(t, b.Bytes(), "xl/worksheets/sheet1.xml", func(s string) string { return r.ReplaceAllString(s, "$1") })
		for how, edit := range map[string]func(e *Auto) error{
			"a cell emptied": func(e *Auto) error { return e.Set("Sheet1", 2, 2, input.Value{}) },
			"a row put in":   func(e *Auto) error { return e.InsertRows("Sheet1", 2, 1) },
			"rows hidden": func(e *Auto) error {
				_, err := e.Filter("Sheet1", FilterOptions{Range: grid.Range{R1: 1, C1: 1, R2: 4, C2: 3}, Set: []FilterChoice{{Col: 1, Cond: "> 2"}}})
				return err
			},
		} {
			says := func(data []byte) (out string) {
				at := filepath.Join(t.TempDir(), "a.xlsx")
				must(t, os.WriteFile(at, data, 0o644))
				e, err := OpenAuto(at, data)
				must(t, err)
				defer e.Close()
				must(t, edit(e))
				must(t, e.Save(false))
				now, err := os.ReadFile(at)
				must(t, err)
				wb, err := ReadBytes(now)
				must(t, err)
				s := wb.Sheets[0]
				out = fmt.Sprintln(s.HiddenRows)
				s.Each(s.Used(), func(r, c int, x *grid.Cell) { out += fmt.Sprintln(r, c, x.Num, x.Formula) })
				return out
			}
			if got, want := says(data), says(b.Bytes()); got != want {
				t.Errorf("%s without numbers, %s: %s", what, how, firstApart(got, want))
			}
		}
	}
}

// firstApart is the first line two texts differ in.
func firstApart(got, want string) string {
	g, w := strings.Split(got, "\n"), strings.Split(want, "\n")
	for i := range min(len(g), len(w)) {
		if g[i] != w[i] {
			return fmt.Sprintf("line %d is %q and not %q", i+1, g[i], w[i])
		}
	}
	return fmt.Sprintf("%d lines and not %d", len(g), len(w))
}
