package cli

import (
	"fmt"
	"runtime"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
)

// Several workers update different rows of a held sheet. Check before
// asking for the file, since replaying the edit can hide a lost write.
func TestTallColumnFormat(t *testing.T) {
	was := runtime.GOMAXPROCS(4)
	defer runtime.GOMAXPROCS(was)
	const n = 30000
	var rows strings.Builder
	for i := 1; i <= n; i++ {
		fmt.Fprintf(&rows, `<row r="%d"><c r="A%d"><v>%d</v></c></row>`, i, i, i)
	}
	before := xlsx.NewState(modeBook(t, "", rows.String(), ""))
	step := HeldStep{Args: []string{"style", "Sheet1!A:A", "format=0.000"}}
	run, by, err := runOn("tall.xlsx", before, []HeldStep{step}, nil, runKind{thin: true})
	if err != nil || by.Why() != "" || !run.After.Unwritten() {
		t.Fatal(err, by.Why())
	}
	check := func(stage string, st *xlsx.State, want string) {
		t.Helper()
		wb, err := st.Grid()
		if err != nil {
			t.Fatal(err)
		}
		s := wb.Sheet("Sheet1")
		wrong := 0
		for i := 1; i <= n; i++ {
			c := s.Get(i, 1)
			code := "<missing format>"
			if int(c.Fmt) < len(wb.Formats) {
				code = wb.Formats[c.Fmt].Code
			}
			if c.Num != float64(i) || code != want {
				if wrong == 0 {
					t.Errorf("%s: A%d holds %v, format %q, want %q", stage, i, c.Num, code, want)
				}
				wrong++
			}
		}
		if wrong != 0 {
			t.Errorf("%s: %d of %d cells wrong", stage, wrong, n)
		}
	}
	check("held", run.After, "0.000")
	check("original", before, "")
	run.tell()
	check("reopened", xlsx.NewState(mustData(t, run.After)), "0.000")
}
