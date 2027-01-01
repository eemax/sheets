package cli

import (
	"fmt"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// The reader and both editors take shortcuts for aggregates of references.
// Each kind must give the same answer on demand and in the saved file.
func TestAggregateKinds(t *testing.T) {
	fns := []string{"COUNTA", "COUNT", "SUM", "AVERAGE", "MIN", "MAX"}
	cases := []struct {
		refs string
		kind grid.Kind
		want string // in fns order; ? means no stored result
	}{
		{"A2:A3", grid.Picture, "2 ? ? ? ? ?"},
		{"B2:B3", grid.Text, "2 0 0 #DIV/0! 0 0"},
		{"C2:C3", grid.Number, "2 2 10 5 3 7"},
		{"D2:D3", grid.Bool, "1 0 0 #DIV/0! 0 0"},
		{"E2:E3", grid.Error, "1 0 #N/A #N/A #N/A #N/A"},
		{"F2:F3", grid.Empty, "0 0 0 #DIV/0! 0 0"},
		{"G2:G3", grid.Empty, "? ? ? ? ? ?"}, // unreadable, not blank
	}
	parts, order := partsOf(t, mustRead(t, pictureBook))
	const sheet = "xl/worksheets/sheet1.xml"
	xml := strings.Replace(parts[sheet], "A1:B3", "A1:G10", 1)
	xml = strings.ReplaceAll(xml, ` spans="1:2"`, "")
	xml = strings.Replace(xml, `</row><row r="3"`, `<c r="C2"><v>7</v></c><c r="D2" t="b"><v>1</v></c><c r="E2" t="e"><v>#N/A</v></c><c r="G2" t="d"><v>not-a-date</v></c></row><row r="3"`, 1)
	var rows strings.Builder
	rows.WriteString(`<c r="C3"><v>3</v></c></row>`)
	for i, fn := range fns {
		fmt.Fprintf(&rows, `<row r="%d">`, i+4)
		for j, tc := range cases {
			fmt.Fprintf(&rows, `<c r="%s"><f>%s(%s)</f></c>`, grid.CellName(i+4, j+1), fn, tc.refs)
		}
		rows.WriteString(`</row>`)
	}
	rows.WriteString(`<row r="10"><c r="A10"><f>COUNTA(A2:B3)</f><v>4</v></c><c r="B10"><f>COUNTA(C2,A2:A3)</f></c><c r="C10"><f>MAX(C2,A2:A3)</f></c></row>`)
	parts[sheet] = strings.Replace(xml, "</row></sheetData>", rows.String()+"</sheetData>", 1)
	data := zipOf(t, parts, order)
	for _, mode := range []string{"read", "always", "never", "held"} {
		t.Run(mode, func(t *testing.T) {
			var wb *grid.Workbook
			var err error
			switch mode {
			case "read":
				wb, err = xlsx.ReadBytes(data)
			case "held":
				t.Setenv("SHEETS_STREAM", "always")
				st := xlsx.NewState(data)
				st.Warm()
				run, e := RunHeld("book.xlsx", st, []HeldStep{{Args: []string{"set", "D!B2", "Crimson"}}})
				if e != nil {
					t.Fatal(e)
				}
				wb, err = run.After.Cells()
			default:
				t.Setenv("SHEETS_STREAM", mode)
				file := filepath.Join(t.TempDir(), "book.xlsx")
				writeText(t, file, string(data))
				if out, code := runCLI("", "set", file, "D!B2", "Crimson"); code != 0 {
					t.Fatal(out)
				}
				wb, err = xlsx.Read(file)
			}
			if err != nil {
				t.Fatal(err)
			}
			sh := wb.Sheet("D")
			check := func(r, c int, want string) {
				t.Helper()
				v := sh.At(r, c)
				if mode == "read" {
					v = wb.Value(sh, r, c)
				}
				if v == nil || v.Formula == "" {
					t.Fatalf("%s: missing formula", grid.CellName(r, c))
				}
				kind := grid.Number
				switch want[0] {
				case '?':
					kind, want = grid.Empty, ""
				case '#':
					kind = grid.Error
				}
				if v.Kind != kind || v.Pending != (kind == grid.Empty) || grid.Display(v, grid.Format{}, false) != want {
					t.Errorf("%s: %+v, want %v %q", grid.CellName(r, c), v, kind, want)
				}
			}
			for j, tc := range cases {
				if got := sh.Get(2, j+1).Kind; got != tc.kind {
					t.Fatalf("%s: got %v, want %v", tc.refs, got, tc.kind)
				}
				for i, want := range strings.Fields(tc.want) {
					check(i+4, j+1, want)
				}
			}
			check(10, 1, "4")
			check(10, 2, "3")
			check(10, 3, "?")
			if why, _ := xlsx.WhyUnknown(wb, "D", 6, 1, nil); !strings.Contains(why, "picture") {
				t.Errorf("SUM(A2:A3): missing reason for unknown result: %s", why)
			}
		})
	}
}
