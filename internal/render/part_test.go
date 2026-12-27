package render

import (
	"archive/zip"
	"bytes"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/testwork"
	"github.com/eemax/sheets/internal/xlsx"
)

// Every sheet of every test workbook looks the same drawn from all of the
// file and from the rows drawn alone: its top, and rows further down.
func TestPartLooksTheSame(t *testing.T) {
	var files []string
	for _, root := range []string{"../xlsx/testdata", "../cli/testdata", "../../cmd/sheets/testdata"} {
		filepath.WalkDir(root, func(name string, d fs.DirEntry, err error) error {
			if err == nil && strings.HasSuffix(name, ".xlsx") {
				files = append(files, name)
			}
			return nil
		})
	}
	if len(files) < 100 {
		t.Fatalf("only %d files", len(files))
	}
	for i, file := range files {
		if !testwork.Take(i, len(files)) && filepath.Base(file) != "drawn.xlsx" && filepath.Base(file) != "aud_plain.xlsx" {
			continue
		}
		t.Run(filepath.Base(file), func(t *testing.T) { samePart(t, file) })
	}
}

func samePart(t *testing.T, file string) {
	wb, err := xlsx.Read(file)
	if err != nil {
		t.Skip(err)
	}
	// Charts draw with shared fonts. Finish those files before letting
	// the other books compare their two renderings side by side.
	charts := false
	for _, s := range wb.Sheets {
		charts = charts || len(s.Charts) != 0
	}
	if !charts {
		t.Parallel()
	}
	for _, s := range wb.Sheets {
		used := s.Used()
		for _, rg := range []grid.Range{{R1: 1, C1: 1, R2: 6, C2: 9}, {R1: used.R2/2 + 1, C1: 1, R2: used.R2/2 + 7, C2: 12}} {
			draw := func(o opening) string {
				var buf bytes.Buffer
				res, err := HTML(file, &buf, Options{Sheet: s.Name, Range: &rg, Headers: true, open: o})
				if err != nil {
					return err.Error()
				}
				return res.Missing + buf.String()
			}
			if all, part := draw(openAll), draw(openPart); all != part {
				t.Errorf("%s, %s %v: from its rows alone\n%s\nfrom all\n%s", file, s.Name, rg, tail(part, all), tail(all, part))
			}
		}
	}
}

// tail is a from shortly before where it differs from b.
func tail(a, b string) string {
	i := 0
	for i < len(a) && i < len(b) && a[i] == b[i] {
		i++
	}
	a = a[max(0, i-200):]
	return a[:min(len(a), 500)]
}

// Of a workbook's rows only those asked for are left, and those a formula
// without a result needs are asked for.
func TestRowsRead(t *testing.T) {
	data, err := os.ReadFile(rich)
	if err != nil {
		t.Fatal(err)
	}
	rows := xlsx.SheetRows{}
	rows.Add("Data", 2, 3)
	part, _ := xlsx.RowsOnly(data, rows)
	wb, err := xlsx.ReadBytes(part)
	if err != nil {
		t.Fatal(err)
	}
	if u := wb.Sheet("Data").Used(); u.R1 != 2 || u.R2 != 3 {
		t.Errorf("rows left: %v", u)
	}

	a, b := grid.NewSheet("A"), grid.NewSheet("B")
	wb = &grid.Workbook{Sheets: []*grid.Sheet{a, b}, Formats: []grid.Format{{}}}
	a.Set(1, 1, grid.Cell{Formula: "B!A50+1", Pending: true})
	a.Set(2, 1, grid.Cell{Formula: "A900", Kind: grid.Number, Num: 1}) // has its result
	b.Set(50, 1, grid.Cell{Formula: "SUM(A70:A72)", Pending: true})
	b.Set(71, 1, grid.Cell{Kind: grid.Number, Num: 4})
	got, ok := rowsRead(wb, a, grid.Range{R1: 1, C1: 1, R2: 2, C2: 1})
	if !ok || got["A"][900] || !got["B"][50] || !got["B"][72] || got["B"][51] {
		t.Errorf("rows read: %v, %v", got, ok)
	}
	for _, f := range []string{"SUM(B!A:A)", "Rate*2", "INDIRECT(\"B!A9\")", "SUM(T[x])", "[1]B!A1"} {
		a.Set(1, 1, grid.Cell{Formula: f, Pending: true})
		if _, ok := rowsRead(wb, a, grid.Range{R1: 1, C1: 1, R2: 2, C2: 1}); ok {
			t.Errorf("%s: taken as read from its rows", f)
		}
	}
}

// Parts of a sheet of many wide rows, from its top to past its end.
func TestPartOfLargeSheet(t *testing.T) {
	s := grid.NewSheet("Data")
	const rows = 500
	for r := 1; r <= rows; r++ {
		for c := 1; c <= 150; c++ {
			s.Set(r, c, grid.Cell{Kind: grid.Number, Num: float64(r*7919 + c)})
		}
	}
	data, err := xlsx.FromWorkbook(&grid.Workbook{Formats: []grid.Format{{}}, Sheets: []*grid.Sheet{s}})
	if err != nil {
		t.Fatal(err)
	}
	file := filepath.Join(t.TempDir(), "large.xlsx")
	if err := os.WriteFile(file, data, 0o644); err != nil {
		t.Fatal(err)
	}
	wb, err := xlsx.Read(file)
	if err != nil {
		t.Fatal(err)
	}
	for at := 1; at <= rows+20; at += 13 {
		var buf bytes.Buffer
		rg := grid.Range{R1: at, C1: 1, R2: at + 4, C2: 3}
		if _, err := HTML(file, &buf, Options{Sheet: "Data", Range: &rg, open: openPart, Workbook: wb}); err != nil {
			t.Fatal(err)
		}
		for r := at; r < at+5; r++ {
			if want := strconv.Itoa(r*7919 + 2); strings.Contains(buf.String(), want) != (r <= rows) {
				t.Errorf("rows from %d: %s of row %d is drawn: %v", at, want, r, r > rows)
			}
		}
	}
}

// withSheets is the workbook rich with each sheet's part replaced: rows, and
// what follows them.
func withSheets(t *testing.T, rows, after string) []byte {
	t.Helper()
	data, err := os.ReadFile(rich)
	if err != nil {
		t.Fatal(err)
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, f := range zr.File {
		if !strings.HasPrefix(f.Name, "xl/worksheets/sheet") {
			if err := zw.Copy(f); err != nil {
				t.Fatal(err)
			}
			continue
		}
		w, err := zw.Create(f.Name)
		if err != nil {
			t.Fatal(err)
		}
		io.WriteString(w, `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>`+rows+`</sheetData>`+after+`</worksheet>`)
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

// A sheet that cannot be read is said to be so, not drawn as a blank one.
func TestUnreadableSheetIsNoPicture(t *testing.T) {
	if f, err := openSheet(withSheets(t, `<row r="1"><c r="A1"><v>1</v></c></row><row r="2"></ro>`, ""), "Data"); err == nil {
		f.Close()
		t.Error("opened")
	} else if !strings.Contains(err.Error(), `sheet "Data" cannot be drawn`) {
		t.Error(err)
	}
}

// One thing wrong in a sheet, a merge or a cell, does not cost the picture of
// the rest.
func TestOddSheetIsDrawn(t *testing.T) {
	const good, rest = `<c r="A1"><v>1</v></c>`, `</row><row r="2"><c r="B2"><v>4711</v></c></row><row r="90"><c r="B90"><v>5</v></c></row>`
	merge := func(ref string) string {
		return `<mergeCells count="1"><mergeCell ref="` + ref + `"/></mergeCells>`
	}
	for name, c := range map[string]struct{ first, after string }{
		"plain":            {good, ""},
		"merge of nothing": {good, merge("")},
		"merge deleted":    {good, merge("#REF!")},
		"merge of columns": {good, merge("A:C")},
		"merge of rows":    {good, merge("1:2")},
		"merge half given": {good, merge("A1:")},
		"no such text":     {`<c r="A1" t="s"><v>99999</v></c>`, ""},
		"no such style":    {`<c r="A1" s="9999"><v>1</v></c>`, ""},
	} {
		file := filepath.Join(t.TempDir(), "odd.xlsx")
		if err := os.WriteFile(file, withSheets(t, `<row r="1">`+c.first+rest, c.after), 0o644); err != nil {
			t.Fatal(err)
		}
		for _, o := range []opening{openAll, openPart} {
			var buf bytes.Buffer
			rg := grid.Range{R1: 1, C1: 1, R2: 5, C2: 4}
			if _, err := HTML(file, &buf, Options{Sheet: "Data", Range: &rg, open: o}); err != nil {
				t.Errorf("%s, opening %d: %v", name, o, err)
			} else if !strings.Contains(buf.String(), "4711") {
				t.Errorf("%s, opening %d: B2 is not drawn", name, o)
			}
		}
	}
}
