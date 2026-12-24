package xlsx

import (
	"os"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// An edit reads for its charts the rows they draw, and nothing of a large sheet
// beside them or of the rows below: a small edit of a large workbook took four
// times as long with a chart in it.
func TestChartsReadTheirRows(t *testing.T) {
	path := fixture(t, "charts/house_excel.xlsx")
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	whole, err := openCharts(data)
	if err != nil || len(whole.charts) < 3 {
		t.Fatal(err, len(whole.charts))
	}
	if whole.wb, err = ReadBytes(data); err != nil {
		t.Fatal(err)
	}
	o, _ := openCharts(data)
	last := o.reads()
	if last("no such sheet") != 0 {
		t.Error("a sheet no chart draws is read")
	}
	wb, err := o.book()
	if err != nil {
		t.Fatal(err)
	}
	if again, _ := (&openedCharts{data: data, p: o.p}).book(); again != wb {
		t.Error("the same file is read twice")
	}
	for _, sh := range wb.Sheets {
		if to := last(sh.Name); sh.Used() != (grid.Range{}) && sh.Used().R2 > to {
			t.Errorf("%s is read to row %d, drawn to %d", sh.Name, sh.Used().R2, to)
		}
	}
	for i, c := range o.charts {
		a, _, ok1 := whole.spec(whole.charts[i])
		b, _, ok2 := o.spec(c)
		if ok1 != ok2 || !sameChart(a, b) {
			t.Errorf("%s: another chart when only its rows are read", c.at())
		}
	}
}
