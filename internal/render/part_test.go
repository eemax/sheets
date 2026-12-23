package render

import (
	"bytes"
	"io/fs"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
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
	for _, file := range files {
		t.Run(filepath.Base(file), func(t *testing.T) { t.Parallel(); samePart(t, file) })
	}
}

func samePart(t *testing.T, file string) {
	wb, err := xlsx.Read(file)
	if err != nil {
		t.Skip(err)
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
	wb, err := xlsx.ReadBytes(xlsx.RowsOnly(data, rows))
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
