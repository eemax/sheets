package xlsx

import (
	"math"
	"os"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// followed_excel.xlsx was filtered, sorted, renamed and had rows hidden in desktop Excel
// (16.118) after sheets drew its charts: a sheet for each. What Excel worked out
// for the two hidden names of each chart stands in the chart, and is what sheets
// works out: the grey over every bar, and the colour on the one the chart is about,
// wherever it is now, or on none where it is not shown.
func TestColourFollowsItsRowInExcel(t *testing.T) {
	data, err := os.ReadFile("testdata/charts/followed_excel.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	o, err := openCharts(data)
	if err != nil {
		t.Fatal(err)
	}
	wb, err := ReadBytes(data)
	if err != nil {
		t.Fatal(err)
	}
	tried := 0
	for _, c := range o.charts {
		raw, _ := o.p.raw(c.part)
		for _, g := range plotGroups(parseNode(raw)) {
			for _, s := range g.ser {
				if !isHelper(s.vals) {
					continue
				}
				tried++
				var excel []float64
				for _, pt := range s.node.at("val", "numRef", "numCache").all("pt") {
					v, _ := strconv.ParseFloat(pt.at("v").text, 64)
					excel = append(excel, v)
				}
				got, area, ok := ChartName(wb, c.sheet, o.names[nameRead(s.vals)])
				if area != "" { // read as any area is: what is hidden left out
					sheet, r, _ := chartArea(area)
					for row := r.R1; row <= r.R2; row++ {
						if sh := wb.Sheet(sheet); !sh.RowHidden(row) {
							got = append(got, sh.Get(row, r.C1).Num)
						}
					}
				}
				if !ok || !slices.Equal(got, excel) {
					t.Errorf("%s: sheets works out %v (%v), and Excel %v", s.vals, got, ok, excel)
				}
				if on := strings.HasSuffix(s.vals, ".follow") && slices.Max(excel) > 0; strings.HasSuffix(s.vals, ".follow") {
					if gone := strings.HasSuffix(c.sheet, "Gone") || c.sheet == "Renamed"; on == gone {
						t.Errorf("%s: the colour is on a bar: %v", c.sheet, on)
					}
				}
			}
		}
	}
	if tried != 20 {
		t.Errorf("%d hidden names, want 20", tried)
	}
}

// Whichever rows are hidden or changed about after a chart is drawn, its hidden names
// put the colour on the row it is about, among those shown, or on none.
func TestHiddenNamesFindTheRow(t *testing.T) {
	names, values := []string{"Ada", "Bo", "Cy", "Dov", "Eli"}, []float64{4, 9, 6, 8, 3}
	book := func(order []int, hidden int) *grid.Workbook {
		wb := &grid.Workbook{Sheets: []*grid.Sheet{grid.NewSheet("S")}}
		sh := wb.Sheets[0]
		sh.Set(1, 1, grid.Cell{Kind: grid.Text, Text: "Site"})
		sh.Set(1, 2, grid.Cell{Kind: grid.Text, Text: "Units"})
		for i, k := range order {
			sh.Set(i+2, 1, grid.Cell{Kind: grid.Text, Text: names[k]})
			sh.Set(i+2, 2, grid.Cell{Kind: grid.Number, Num: values[k]})
			if hidden>>i&1 == 1 {
				sh.HiddenRows = append(sh.HiddenRows, grid.Run{From: i + 2, To: i + 2})
			}
		}
		return wb
	}
	first := []int{0, 1, 2, 3, 4}
	orders := [][]int{first, {1, 3, 2, 0, 4}, {3, 0, 1, 2, 4}}
	for _, kind := range []string{"column", "pie"} {
		for was := range 31 { // which rows were hidden as it was drawn: not all of them
			s := ChartSpec{Type: kind, Categories: "S!$A$2:$A$6", CategoryName: "S!$A$1", Focus: FocusCategory, FocusText: "Dov",
				Series: []SeriesSpec{{Name: "S!$B$1", Values: "S!$B$2:$B$6"}}, Width: 640, Height: 360}
			if err := s.fill(book(first, was)); err != nil {
				t.Fatal(err)
			}
			if at := s.rowOf(s.seen().FocusAt); s.seen().FocusAt >= 0 && at != 3 {
				t.Fatalf("hidden %05b: the point with the colour is of row %d", was, at)
			}
			f := focusFormulas(&s)
			colour := s.seen().FocusAt
			for _, order := range orders {
				for now := range 31 {
					wb := book(order, now)
					var shown []int
					for i, k := range order {
						if now>>i&1 == 0 {
							shown = append(shown, k)
						}
					}
					at := slices.Index(shown, 3)
					grey, area, ok := ChartName(wb, "S", f.cover)
					follow, _, ok2 := ChartName(wb, "S", f.follow)
					if !ok || !ok2 {
						t.Fatalf("hidden %05b, then %05b: not worked out", was, now)
					}
					if kind == "pie" {
						want := []float64{0}
						if at >= 0 {
							want = make([]float64, 3)
							for i, k := range shown {
								want[1+min(max(i-at, -1), 1)] += values[k]
							}
						}
						if area == "" || !slices.Equal(follow, want) {
							t.Fatalf("a pie, hidden %05b, then %05b of %v: the slice is %v, want %v (%s)", was, now, order, follow, want, area)
						}
						continue
					}
					seen := make([]float64, len(shown)) // what is in colour in the end
					if colour >= 0 && colour < len(shown) && area == "" {
						seen[colour] = values[shown[colour]]
					}
					for i, v := range follow {
						if v != 0 {
							seen[i] = v
						}
					}
					want := make([]float64, len(shown))
					if at >= 0 {
						want[at] = 8
					}
					if !slices.Equal(seen, want) {
						t.Fatalf("hidden %05b, then %05b of %v: the colour is on %v, want %v (grey %v %s, over it %v)", was, now, order, seen, want, grey, area, follow)
					}
				}
			}
		}
	}
}

// Dates that share a month or a year have an axis in days: in months, one bar
// would stand on the other.
func TestDatesApartOnTheirAxis(t *testing.T) {
	day := func(s string) float64 { v, _ := isoSerial(s, false); return v }
	for _, c := range []struct {
		dates string
		unit  string
	}{
		{"2026-01-01 2026-02-01 2026-03-01", "months"},
		{"2026-03-20 2026-01-10 2026-04-25", "months"},
		{"2026-01-01 2026-01-01 2026-02-01", "months"}, // twice the same, not two
		{"2026-01-31 2026-02-28 2026-03-31", "months"},
		{"2026-01-01 2026-01-29 2026-02-26 2026-03-26", "days"},
		{"2026-03-20 2026-01-10 2026-04-05 2026-01-25", "days"},
		{"2024-01-01 2025-01-01 2026-01-01", "years"},
		{"2026-06-30 2024-06-30 2025-06-30", "years"},
		{"2022-01-02 2023-01-01 2023-12-31 2024-12-29", "months"},
		{"2025-12-31 2026-01-01", "days"},
	} {
		var at []float64
		for _, d := range strings.Fields(c.dates) {
			at = append(at, day(d))
		}
		if unit, _ := dateSpan(append(at, math.NaN()), false); unit != c.unit {
			t.Errorf("%s: an axis in %s, want %s", c.dates, unit, c.unit)
		}
	}
}
