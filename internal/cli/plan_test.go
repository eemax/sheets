package cli

import (
	"bytes"
	"fmt"
	"math"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

// A made-up range plan of 3,000 rows, summed by the newer functions in a
// workbook sheets writes itself. Desktop Excel opened the files both editors
// wrote, without a repair, and testdata/plan/excel.txt is what it computed.
// To ask it again (docs/excel-oracle.md, with the lock):
//
//	SHEETS_PLAN_OUT=/tmp/plan go test ./internal/cli -run TestRangePlan
//	scripts/oracle.sh desktop --no-pdf --out /tmp/plan/excel /tmp/plan/*.xlsx
//	SHEETS_PLAN_SAVED=/tmp/plan/excel/plan-always.saved.xlsx go test ./internal/cli -run TestRangePlan
const planAnswer = "testdata/plan/excel.txt"

func planRows() string {
	seasons := []string{"SS26", "AW26", "SS27", "AW27"}
	brands := []string{"Alder", "Birch", "Cedar", "Hazel", "Maple", "Rowan"}
	kinds := []string{"Jackets", "Knitwear", "Shirts", "Shoes", "Trousers"}
	sizes := []string{"XS", "S", "M", "L", "XL"}
	states := []string{"Kept", "Kept", "Kept", "New", "Dropped"}
	x := uint64(20261223)
	pick := func(n int) int { x = x*6364136223846793005 + 1442695040888963407; return int((x >> 33) % uint64(n)) }
	var b strings.Builder
	b.WriteString("Season\tBrand\tCategory\tStyle\tUnits\tCost\tPrice\tStatus\n")
	for i := range 3000 {
		brand := brands[pick(6)]
		cost := 500 + pick(9000)
		fmt.Fprintf(&b, "%s\t%s\t%s\t%s-%03d-%s\t%d\t%d.%02d\t%d.95\t%s\n", seasons[pick(4)], brand, kinds[pick(5)],
			strings.ToUpper(brand[:2]), 100+i%900, sizes[pick(5)], 10+pick(490), cost/100, cost%100, cost/40, states[pick(5)])
	}
	return b.String()
}

// planSums are the formulas, by their cell on the sheet Sums.
var planSums = [][2]string{
	{"A1", `=GROUPBY(Plan!A1:B3001,Plan!E1:E3001,SUM,3,2)`},
	{"E1", `=PIVOTBY(Plan!B1:B3001,Plan!A1:A3001,Plan!E1:E3001,SUM,3)`},
	{"M1", `=GROUPBY(Plan!B2:B3001,Plan!E2:E3001*Plan!G2:G3001,HSTACK(SUM,AVERAGE,PERCENTOF),,,-2,Plan!H2:H3001<>"Dropped")`},
	{"S1", `=LET(b,SORT(UNIQUE(Plan!B2:B3001)),HSTACK(b,MAP(b,LAMBDA(x,SUMIFS(Plan!E2:E3001,Plan!B2:B3001,x)))))`},
	{"V1", `=GROUPBY(Plan!C1:.C5000,TRIMRANGE(Plan!E1:E5000),LAMBDA(v,ROUND(SUM(v)/COUNT(v),6)),3)`},
	{"Y1", `=TAKE(REGEXEXTRACT(Plan!D2:D3001,"^[A-Z]{2}-\d{3}"),5)`},
	{"Y7", `=SUM(--REGEXTEST(Plan!D2:D3001,"-X[SL]$"))`},
	{"Y8", `=REGEXREPLACE(Plan!D2,"^([A-Z]+)-(\d+)-(\w+)$","$3/$1$2")`},
	{"AA1", `=TREND(Plan!G2:G3001,Plan!F2:F3001,{10;50;90})`},
	{"AA5", `=LINEST(Plan!G2:G3001,Plan!F2:F3001)`},
	{"AD1", `=GROUPBY(Plan!A2:A3001,Plan!E2:E3001,SUM)`}, // blocked by AD3
	{"AG1", `=BYROW(Plan!E2:G6,SUM)`},
	{"AH1", `=SCAN(0,Plan!E2:E6,LAMBDA(a,v,a+v))`},
	{"AI1", `=REDUCE(0,Plan!E2:E3001,LAMBDA(a,v,a+v))`},
	{"AI2", `=SUM(E1#)`},
	{"AI3", `=LAMBDA(x,y,x+y)(Plan!E2,Plan!E3)`},
	{"AK1", `=MAKEARRAY(3,3,LAMBDA(r,c,r*c))`},
	{"AK5", `=BYCOL(Plan!E2:G3001,LAMBDA(c,ROUND(SUM(c),2)))`},
}

func TestRangePlanAsExcel(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	if saved := os.Getenv("SHEETS_PLAN_SAVED"); saved != "" {
		b, err := os.ReadFile(saved)
		if err != nil {
			t.Fatal(err)
		}
		lines := planDump(t, b)
		head := "# What desktop Excel computes for the formulas of plan_test.go, which says how to ask it again. Never edit this file by hand.\n"
		if err := os.WriteFile(planAnswer, []byte(head+strings.Join(lines, "\n")+"\n"), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	for _, editor := range []string{"always", "never"} {
		t.Run(editor, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", editor)
			book := filepath.Join(t.TempDir(), "plan-"+editor+".xlsx")
			run := func(in string, args ...string) {
				t.Helper()
				var out bytes.Buffer
				if code := Main(args, strings.NewReader(in), &out, &out); code != 0 {
					t.Fatalf("%v: %s", args, out.String())
				}
			}
			run(planRows(), "write", book, "Plan!A1")
			run("", "sheet", "add", book, "Sums")
			run("", "set", book, "Sums!AD3", "in the way")
			args := []string{"set", book}
			for _, f := range planSums {
				args = append(args, "Sums!"+f[0], f[1])
			}
			start := time.Now()
			run("", args...)
			t.Logf("all %d formulas written and computed in %v", len(planSums), time.Since(start))
			b, err := os.ReadFile(book)
			if err != nil {
				t.Fatal(err)
			}
			if out := os.Getenv("SHEETS_PLAN_OUT"); out != "" {
				if err := os.WriteFile(filepath.Join(out, filepath.Base(book)), b, 0o644); err != nil {
					t.Fatal(err)
				}
				return
			}
			w, err := os.ReadFile(planAnswer)
			if err != nil {
				t.Fatal(err)
			}
			_, text, _ := strings.Cut(string(w), "\n")
			want, got := strings.Split(strings.TrimSpace(text), "\n"), planDump(t, b)
			for i := range max(len(want), len(got)) {
				if i >= len(want) || i >= len(got) || want[i] != got[i] && !nearly(want[i], got[i]) {
					t.Fatalf("not what Excel computes, from line %d:\ngot  %q\nwant %q", i+2, got[min(i, len(got)):min(i+8, len(got))], want[min(i, len(want)):min(i+8, len(want))])
				}
			}
		})
	}
}

// nearly tells whether two lines hold the same number, of the last digit Excel
// shows; for TREND and LINEST, whose sums Excel rounds as it goes, of ten digits: sheets
// works them out exactly (docs/excel-findings.md, linest-digits).
func nearly(a, b string) bool {
	x, y := strings.SplitN(a, "\t", 3), strings.SplitN(b, "\t", 3)
	if len(x) < 2 || len(x) != len(y) || x[0] != y[0] || len(x) == 3 && x[2] != y[2] {
		return false
	}
	p, err1 := strconv.ParseFloat(x[1], 64)
	q, err2 := strconv.ParseFloat(y[1], 64)
	off := 1e-14
	if strings.HasPrefix(x[0], "AA") || strings.HasPrefix(x[0], "AB") {
		off = 1e-10
	}
	return err1 == nil && err2 == nil && math.Abs(p-q) <= off*math.Abs(p)
}

// planDump is what the sheet Sums holds, each cell with its value.
func planDump(t *testing.T, book []byte) []string {
	b, err := excel.ReadBook(book)
	if err != nil {
		t.Fatal(err)
	}
	all := b.Dump()
	return all[slices.Index(all, "sheet Sums"):]
}
