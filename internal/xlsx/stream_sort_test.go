package xlsx

import (
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"sort"
	"strings"
	"sync/atomic"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/testwork"
)

// sortedBy sorts one copy of a workbook with the full editor and one with the
// streaming one, holds what they say against each other, and gives the files;
// streamed tells whether the second needed no full editor.
func sortedBy(t *testing.T, data []byte, sheet string, r grid.Range, keys []SortKey) (full, stream string, streamed bool) {
	t.Helper()
	dir := t.TempDir()
	full, stream = filepath.Join(dir, "full.xlsx"), filepath.Join(dir, "stream.xlsx")
	must(t, os.WriteFile(full, data, 0o644))
	must(t, os.WriteFile(stream, data, 0o644))
	said := func(res SortResult, err error, effects []Effects, warnings []string) string {
		var out []string
		for _, ef := range effects {
			for k, name := range ef.Written.all() {
				out = append(out, fmt.Sprintf("wrote %v %s", k, name))
			}
			for _, c := range ef.Results {
				out = append(out, fmt.Sprintf("result %+v", c))
			}
			out = append(out, fmt.Sprintf("other %v %v %v %v", ef.Ops, ef.Looks, ef.Kept, ef.Apart))
		}
		sort.Strings(out)
		return fmt.Sprintf("%+v %v %q\n%s", res, err, warnings, strings.Join(out, "\n"))
	}
	e, err := OpenEditor(full, false)
	must(t, err)
	defer e.Close()
	res, sortErr := e.SortRange(sheet, r, keys)
	if sortErr == nil {
		must(t, e.Save(false))
	}
	want := said(res, sortErr, e.Effects(), e.Warnings())

	a, err := OpenAuto(stream, data)
	must(t, err)
	defer a.Close()
	res, sortErr = a.SortRange(sheet, r, keys)
	if sortErr == nil {
		must(t, a.Save(false))
	}
	if streamed = a.Streaming(); !streamed {
		return full, stream, false
	}
	if got, was := said(res, sortErr, a.Effects(), a.Warnings()), want; got != was {
		t.Errorf("%s!%s by %v: the full editor says\n%.1500s\nthe streaming one\n%.1500s", sheet, r, keys, want, got)
	}
	return full, stream, streamed && sortErr == nil && res.Moved > 0
}

// TestSortMatchesFull sorts every sheet of the workbooks kept for tests with
// both editors (of sheets with charts in the house style, one of a kind).
func TestSortMatchesFull(t *testing.T) {
	var books []string
	for _, at := range []string{"testdata/*.xlsx", "testdata/*/*.xlsx", "../fuzz/testdata/pool/*.xlsx"} {
		found, err := filepath.Glob(at)
		must(t, err)
		books = append(books, found...)
	}
	var sorted atomic.Int64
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
			t.Run(filepath.Base(book), func(t *testing.T) {
				t.Parallel()
				tried := oneOfAKind(t, data)
				for _, sh := range wb.Sheets {
					if !tried(sh.Name) {
						continue
					}
					areas := []grid.Range{}
					for _, tb := range sh.Tables {
						areas = append(areas, grid.Range{R1: tb.Range.R1 + 1, C1: tb.Range.C1, R2: tb.Range.R2, C2: tb.Range.C2})
					}
					if u := sh.Used(); u.Rows() > 2 {
						u.R1++
						areas = append(areas, u, grid.Range{R1: u.R1, C1: u.C1, R2: u.R2 - 1, C2: max(u.C1, u.C2-1)},
							grid.Range{R1: u.R1, C1: u.C1, R2: grid.MaxRows, C2: u.C2})
					}
					cols := 2
					if raceSlow > 1 && len(sh.Charts) > 0 && len(areas) > 0 {
						areas, cols = areas[:1], 1 // charts are read anew for each sort: the plain run has them all
					}
					for _, r := range areas {
						for col := r.C1; col <= min(r.C2, r.C1+cols-1); col++ {
							full, stream, ok := sortedBy(t, data, sh.Name, r, []SortKey{{Col: col, Desc: col%2 == 0}})
							if ok {
								sorted.Add(1)
								sameFile(t, full, stream, fmt.Sprintf("%s %s!%s by %s", book, sh.Name, r, grid.ColName(col)))
							}
						}
					}
				}
			})
		}
	})
	if t.Logf("%d sorts streamed", sorted.Load()); raceSlow == 1 && sorted.Load() < 60 {
		t.Errorf("only %d sorts streamed", sorted.Load())
	}
}

// sortBook is a small table with formulas, blanks and looks, and what reads it.
func sortBook(t *testing.T) []byte {
	t.Helper()
	p := styledBook(t)
	e, err := OpenEditor(p, false)
	must(t, err)
	name, _, err := e.EnsureSheet("Plain")
	must(t, err)
	for i, row := range [][]string{
		{"Item", "Units", "Price", "Total", "Share", "Tag"},
		{"pear", "3", "2.5", "=B2*C2", "=D2/SUM(D$2:D$7)", "x"},
		{"Apple", "7", "1", "=B3*C3", "=D3/SUM(D$2:D$7)", ""},
		{"fig", "", "4", "=B4*C4", "=D4/SUM(D$2:D$7)", ""},
		{"apple", "7", "0", "=C5/B5", "=D5/SUM(D$2:D$7)", "y"},
		{"", "", "", "", "", ""},
		{"quince", "1", "0", "=B7/C7", "=IFERROR(D7,0)", "TRUE"},
		{"", "", "", "", "", ""},
		{"All", "=SUM(B2:B7)", "", "=B3", "", ""},
	} {
		for j, v := range row {
			if v != "" {
				must(t, e.Set(name, i+1, j+1, input.Parse(v, false)))
			}
		}
	}
	must(t, e.Save(false))
	must(t, e.Close())
	data, err := os.ReadFile(p)
	must(t, err)
	return data
}

func TestSortStreams(t *testing.T) {
	data := sortBook(t)
	r := grid.Range{R1: 2, C1: 1, R2: 7, C2: 6}
	for _, keys := range [][]SortKey{{{Col: 1}}, {{Col: 2, Desc: true}, {Col: 1}}, {{Col: 3}}, {{Col: 6}}} {
		full, stream, ok := sortedBy(t, data, "Plain", r, keys)
		if !ok {
			t.Fatalf("%v: did not stream", keys)
		}
		sameFile(t, full, stream, fmt.Sprint(keys))
	}
}

// What comes after a sort in the same session goes to the full editor, with
// the rows sorted.
func TestSortThenEdit(t *testing.T) {
	data := sortBook(t)
	r := grid.Range{R1: 2, C1: 1, R2: 7, C2: 6}
	steps := map[string]func(ed interface {
		editor
		SortRange(string, grid.Range, []SortKey) (SortResult, error)
	}) error{
		"set": func(ed interface {
			editor
			SortRange(string, grid.Range, []SortKey) (SortResult, error)
		}) error {
			return ed.Set("Plain", 2, 2, input.Parse("99", false))
		},
		"insert": func(ed interface {
			editor
			SortRange(string, grid.Range, []SortKey) (SortResult, error)
		}) error {
			return ed.InsertRows("Plain", 3, 2)
		},
		"sort": func(ed interface {
			editor
			SortRange(string, grid.Range, []SortKey) (SortResult, error)
		}) error {
			_, err := ed.SortRange("Plain", r, []SortKey{{Col: 2}})
			return err
		},
	}
	for name, step := range steps {
		dir := t.TempDir()
		full, stream := filepath.Join(dir, "full.xlsx"), filepath.Join(dir, "stream.xlsx")
		must(t, os.WriteFile(full, data, 0o644))
		must(t, os.WriteFile(stream, data, 0o644))
		e, err := OpenEditor(full, false)
		must(t, err)
		a, err := OpenAuto(stream, data)
		must(t, err)
		_, err = e.SortRange("Plain", r, []SortKey{{Col: 1}})
		must(t, err)
		_, err = a.SortRange("Plain", r, []SortKey{{Col: 1}})
		must(t, err)
		if !a.Streaming() {
			t.Fatal("the sort did not stream")
		}
		must(t, step(e))
		must(t, step(a))
		must(t, e.Save(false))
		must(t, a.Save(false))
		sameFile(t, full, stream, name)
	}
}

func TestSortPart(t *testing.T) {
	head, tail := `<worksheet><cols><col min="1" max="1" width="9"/></cols><sheetData>`, `</sheetData><x/></worksheet>`
	r := grid.Range{R1: 2, C1: 1, R2: 4, C2: 2}
	text := func(row, col int) string {
		if row == 4 && col == 2 {
			return "A4&\"<\""
		}
		return ""
	}
	rows := `<row r="1"><c r="A1"><v>0</v></c></row>` +
		`<row r="2" spans="1:3" ht="20"><c r="A2" s="3" t="s"><v>5</v></c><c r="B2" t="str"><f t="shared" ref="B2" si="0">x</f><v>q</v></c><c r="C2"><v>2</v></c></row>` +
		`<row r="4"><c r="A4"><v>4</v></c><c r="C4"><v>4</v></c></row>` +
		`<row r="6"/>`
	out, touched, ok := sortPart([]byte(head+rows+tail), r, r, []int{2, 1, 0}, text)
	want := head + `<row r="1"><c r="A1"><v>0</v></c></row>` +
		`<row r="2" ht="20"><c r="A2"><v>4</v></c><c r="C2"><v>2</v></c></row>` +
		`<row r="4"><c r="A4" s="3" t="s"><v>5</v></c><c r="B4"><f>A4&amp;&#34;&lt;&#34;</f></c><c r="C4"><v>4</v></c></row>` +
		`<row r="6"/>` + tail
	if !ok || string(out) != want {
		t.Errorf("got\n%s\nwant\n%s", out, want)
	}
	var at []string
	for row, col := range touched.All() {
		at = append(at, grid.CellName(row, col))
	}
	if slices.Sort(at); strings.Join(at, " ") != "A2 A4 B2 B4" {
		t.Errorf("reached %v", at)
	}
	for _, odd := range []string{
		`<row r="2" s="4" customFormat="1"><c r="A2"><v>1</v></c></row>`,
		`<row r="2"><c r="A2" vm="1" t="e"><v>#VALUE!</v></c></row>`,
		`<row r="2"><c r="B2"><f t="array" ref="B2">x</f><v>1</v></c></row>`,
		`<row r="2"><c><v>1</v></c></row>`,
		`<row><c r="A2"><v>1</v></c></row>`,
		`<row r="3"><c r="A3"><v>1</v></c></row><row r="2"><c r="A2"><v>1</v></c></row>`,
		`<row r="2"><!-- a note --><c r="A2"><v>1</v></c></row>`,
	} {
		if _, _, ok := sortPart([]byte(head+odd+tail), r, r, []int{2, 1, 0}, text); ok {
			t.Errorf("sorted %s", odd)
		}
	}
}
