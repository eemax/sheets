package sheets_test

import (
	"os"
	"strings"
	"testing"

	"github.com/eemax/sheets"
)

// A chart brought with its sheet from another workbook has the number of one here:
// each stays about its own, and has a hidden name of its own.
func TestBroughtChart(t *testing.T) {
	here := ledHistory(t, landSales, "chart add Sales!A1:B6 --at Sales!E1 --type bar --title 'Norway leads'").Now()
	for _, about := range []string{"Denmark", "Pear", "none"} {
		other := ledHistory(t, strings.NewReplacer("Sales", "Fruit", "Iceland", "Pear", "980", "98", "530", "2000").Replace(landSales),
			"chart add Fruit!A1:B6 --at Fruit!E1 --type bar --title 'How it stands' --focus "+about).Now()
		data, err := other.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		c, err := here.Run(sheets.Command{Words: []string{"sheet", "copy", "Fruit", "--from", "other.xlsx"}, Files: map[string][]byte{"other.xlsx": data}})
		if err != nil {
			t.Fatal(err)
		}
		want := strings.TrimPrefix(about, "none")
		if a, b := loudest(t, c.After, "Sales"), loudest(t, c.After, "Fruit"); a != "Norway" || b != want {
			t.Errorf("Norway and %s stood out; now %q and %q do", about, a, b)
		}
		files := chartFiles(t, c.After)
		for _, on := range []string{"Sales", "Fruit"} {
			if on == "Fruit" && about == "none" {
				continue
			}
			if n := strings.Count(files, "=&#34;"+map[string]string{"Sales": "Norway", "Fruit": about}[on]+"&#34;,SUBTOTAL(103,INDEX("+on+"!"); n != 2 { // the cover and the follow
				t.Errorf("%s: %d hidden names cover what stands out on %s", about, n, on)
			}
		}
	}
}

// A theme that came with a chart is that chart's alone: beside it the workbook's own
// charts are drawn as before, and an edit elsewhere leaves both as they are.
func TestBroughtChartTheme(t *testing.T) {
	data, err := os.ReadFile("internal/xlsx/testdata/charts/house_excel.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	here := ledHistory(t, landSales, "chart add Sales!A1:B6 --at Sales!E1 --type bar --title 'Norway leads'").Now()
	c, err := here.Run(sheets.Command{Words: []string{"sheet", "copy", "trend", "--from", "other.xlsx"}, Files: map[string][]byte{"other.xlsx": data}})
	if err != nil {
		t.Fatal(err)
	}
	charts := func(w *sheets.Workbook) string {
		all, _, _ := strings.Cut(chartFiles(t, w), "xl/workbook.xml")
		return all
	}
	was := charts(c.After)
	for range 8 { // maps are read in another order each time
		d, err := c.After.Run(sheets.Cmd("rows", "insert", "Sales!30"))
		if err != nil {
			t.Fatal(err)
		}
		if charts(d.After) != was {
			t.Fatal("a row far below the charts changed one")
		}
	}
}
