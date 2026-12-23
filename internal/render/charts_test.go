package render

import (
	"image"
	"image/color"
	"image/draw"
	"image/png"
	"math"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// testdata/charts holds a workbook with 24 charts sheets made (their data is
// made up), and Excel's own picture of each, one pixel to a pixel at 100%.
const houseBook = "testdata/charts/house.xlsx"

// pixels is a picture as numbers, laid on white.
type pixels struct {
	w, h int
	p    [][3]int
}

func (x pixels) at(px, py int) [3]int { return x.p[py*x.w+px] }

func readPixels(t *testing.T, path string) pixels {
	t.Helper()
	f, err := os.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	img, err := png.Decode(f)
	if err != nil {
		t.Fatal(err)
	}
	return toPixels(img, 1)
}

// toPixels averages squares of by pixels.
func toPixels(img image.Image, by int) pixels {
	b := img.Bounds()
	full := image.NewRGBA(image.Rect(0, 0, b.Dx(), b.Dy()))
	draw.Draw(full, full.Bounds(), image.White, image.Point{}, draw.Src)
	draw.Draw(full, full.Bounds(), img, b.Min, draw.Over)
	x := pixels{w: b.Dx() / by, h: b.Dy() / by}
	for py := range x.h {
		for px := range x.w {
			var sum [3]int
			for j := range by {
				for i := range by {
					o := full.PixOffset(px*by+i, py*by+j)
					for k := range sum {
						sum[k] += int(full.Pix[o+k])
					}
				}
			}
			for k := range sum {
				sum[k] /= by * by
			}
			x.p = append(x.p, sum)
		}
	}
	return x
}

func apart(a, b [3]int) int {
	d := 0
	for k := range a {
		d = max(d, a[k]-b[k], b[k]-a[k])
	}
	return d
}

// missing says where a shows something that b does not, nor within a few
// pixels: the most of it in any field about as large as a label, and where.
// A pixel inside an even area needs its very colour near by; one at an edge or
// in text only something about as dark, for the two write in different fonts, or
// the two colours it is mixed of.
func missing(a, b pixels) (most int, at image.Point) {
	white := [3]int{255, 255, 255}
	sums := make([]int, (a.w+1)*(a.h+1))
	for y := range a.h {
		row := 0
		for x := range a.w {
			c := a.at(x, y)
			lost := 0
			if apart(c, white) > 20 {
				even := x > 0 && y > 0 && x < a.w-1 && y < a.h-1
				for j := -1; j <= 1 && even; j++ {
					for i := -1; i <= 1 && even; i++ {
						even = apart(c, a.at(x+i, y+j)) <= 6
					}
				}
				reach, near := 5, 80
				if even {
					reach, near = 3, 14
				}
				lost = 1
				lo, hi := white, [3]int{}
				for j := max(0, y-reach); j <= min(b.h-1, y+reach) && lost > 0; j++ {
					for i := max(0, x-reach); i <= min(b.w-1, x+reach); i++ {
						o := b.at(i, j)
						if apart(c, o) <= near {
							lost = 0
							break
						}
						for k := range o {
							lo[k], hi[k] = min(lo[k], o[k]), max(hi[k], o[k])
						}
					}
				}
				if !even && apart(lo, hi) > near { // the edge between two colours, mixed of both
					mixed := true
					for k := range c {
						mixed = mixed && c[k] >= lo[k] && c[k] <= hi[k]
					}
					if mixed {
						lost = 0
					}
				}
			}
			row += lost
			sums[(y+1)*(a.w+1)+x+1] = sums[y*(a.w+1)+x+1] + row
		}
	}
	const w, h = 30, 16
	for y := 0; y+h <= a.h; y += 4 {
		for x := 0; x+w <= a.w; x += 4 {
			n := sums[(y+h)*(a.w+1)+x+w] - sums[y*(a.w+1)+x+w] - sums[(y+h)*(a.w+1)+x] + sums[y*(a.w+1)+x]
			if n > most {
				most, at = n, image.Pt(x, y)
			}
		}
	}
	return most, at
}

// drawHouse draws a sheet's chart, changed by change if any.
func drawHouse(t *testing.T, name string, change func(d *drawing)) pixels {
	t.Helper()
	sh, err := load(houseBook, Options{Sheet: name})
	if err != nil {
		t.Fatal(err)
	}
	if len(sh.charts) != 1 {
		t.Fatalf("%s: %d charts", name, len(sh.charts))
	}
	pc := sh.charts[0]
	if change == nil {
		img := sh.chartImage(pc, 2)
		if len(sh.missing) > 0 {
			t.Errorf("%s: not drawn: %v", name, sh.missing)
		}
		return toPixels(img, 2)
	}
	book, err := readChartBook(sh.data)
	if err != nil {
		t.Fatal(err)
	}
	d, err := book.read(sh, pc.chart.Part)
	if err != nil {
		t.Fatal(err)
	}
	change(d)
	img := image.NewRGBA(image.Rect(0, 0, pc.w*2, pc.h*2))
	c := (&painter{img: img, scale: 2, ox: -pc.x, oy: -pc.y}).canvas(pc)
	c.d = d
	c.draw()
	return toPixels(img, 2)
}

// allowed is how many pixels of a field may lack: more than a line of Excel's
// font sets apart from ours, less than the smallest label has.
//
// Measured over the 24 pictures (2026-12-23): 15 differ by nothing, the others
// by 2 to 17, all from the font. Of the faults below, the least seen is
// the zero line gone, by 30, then the names of the series, by 87.
const allowed = 22

func TestChartsAsExcelDrawsThem(t *testing.T) {
	files, _ := filepath.Glob("testdata/charts/*.png")
	if len(files) != 24 {
		t.Fatalf("%d pictures", len(files))
	}
	for _, f := range files {
		name := strings.TrimSuffix(filepath.Base(f), ".png")
		t.Run(name, func(t *testing.T) {
			want, got := readPixels(t, f), drawHouse(t, name, nil)
			if want.w != got.w || want.h != got.h {
				t.Fatalf("%dx%d, Excel's %dx%d", got.w, got.h, want.w, want.h)
			}
			n, at := missing(want, got)
			m, over := missing(got, want)
			t.Logf("lacks %d at %v, adds %d at %v", n, at, m, over)
			if n > allowed {
				t.Errorf("Excel shows something at %v that is not drawn (%d pixels)", at, n)
			}
			if m > allowed {
				t.Errorf("something is drawn at %v that Excel does not show (%d pixels)", over, m)
			}
		})
	}
}

// The comparison sees one label, one series, one colour or one line gone.
func TestChartComparisonTells(t *testing.T) {
	last := func(g *plotGroup) *plotSeries { return g.series[len(g.series)-1] }
	for name, tt := range map[string]struct {
		sheet  string
		change func(d *drawing)
	}{
		"no highlight": {"ranking", func(d *drawing) { clear(d.groups[0].series[0].points) }},
		"no slice": {"whole", func(d *drawing) {
			s := d.groups[0].series[0]
			for i := range s.points {
				s.points[i] = s.points[len(s.points)-1]
			}
		}},
		"no plan":             {"plan", func(d *drawing) { d.groups = d.groups[1:] }},
		"no line":             {"rate", func(d *drawing) { d.groups = d.groups[:1] }},
		"a label gone":        {"trend", func(d *drawing) { d.groups[0].series[0].labels = nil }},
		"a figure gone":       {"rate", func(d *drawing) { delete(d.groups[1].series[0].labels, 6) }},
		"labels gone":         {"compare", func(d *drawing) { last(d.groups[0]).label = nil }},
		"no title":            {"one", func(d *drawing) { d.title = nil }},
		"no line under it":    {"trend", func(d *drawing) { d.title.lines = d.title.lines[:1] }},
		"no legend":           {"compare", func(d *drawing) { d.legend = nil }},
		"another grey":        {"stacked", func(d *drawing) { d.groups[0].series[1].shape.fill = d.groups[0].series[0].shape.fill }},
		"negatives as others": {"negative", func(d *drawing) { d.groups[0].series[0].invert = false }},
		"another scale":       {"rate", func(d *drawing) { d.groups[1].val.max *= 1.1 }},
		"no zero line": {"loss", func(d *drawing) {
			for _, g := range d.groups {
				g.cat.line.none = g.cat.line.none || g.second
			}
		}},
	} {
		want, got := readPixels(t, "testdata/charts/"+tt.sheet+".png"), drawHouse(t, tt.sheet, tt.change)
		n, _ := missing(want, got)
		m, _ := missing(got, want)
		t.Logf("%s: lacks %d, adds %d", name, n, m)
		if max(n, m) <= allowed {
			t.Errorf("%s: the comparison does not see it (lacks %d, adds %d)", name, n, m)
		}
	}
}

// bookOf saves a workbook of rows on Sheet1 with one chart.
func bookOf(t *testing.T, rows [][]any, chart *excelize.Chart) *sheet {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	for r, row := range rows {
		if err := f.SetSheetRow("Sheet1", grid.CellName(r+1, 1), &row); err != nil {
			t.Fatal(err)
		}
	}
	if err := f.AddChart("Sheet1", "E2", chart); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "chart.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	sh, err := load(path, Options{})
	if err != nil {
		t.Fatal(err)
	}
	return sh
}

// What is not drawn as Excel does is said, and a kind that is not drawn says so
// on the picture as well.
func TestChartsNotDrawnAreSaid(t *testing.T) {
	rows := [][]any{{"", "Units"}, {"a", 3}, {"b", 5}, {"c", 4}}
	one := []excelize.ChartSeries{{Name: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$B$2:$B$4"}}
	for kind, want := range map[excelize.ChartType]string{
		excelize.Radar:              "a radar chart",
		excelize.Col3D:              "third dimension",
		excelize.WireframeSurface3D: "a surface chart",
		excelize.Col:                "",
	} {
		sh := bookOf(t, rows, &excelize.Chart{Type: kind, Series: one})
		_, res := sh.draw(Options{Scale: 1})
		if want == "" && res.Missing != "" || !strings.Contains(res.Missing, want) {
			t.Errorf("kind %d: not drawn: %q, want %q", kind, res.Missing, want)
		}
	}
}

// A file without a word on an axis' being shown hides it, as Excel does, unless
// it says it is Excel 2007's.
func TestLeftOutInAChart(t *testing.T) {
	sh, err := load(rich, Options{Sheet: "Data"}) // openpyxl's
	if err != nil {
		t.Fatal(err)
	}
	book, err := readChartBook(sh.data)
	if err != nil {
		t.Fatal(err)
	}
	d, err := book.read(sh, sh.charts[0].chart.Part)
	if err != nil {
		t.Fatal(err)
	}
	if !d.axes[0].deleted || !d.groups[0].vary || !d.round {
		t.Errorf("axis hidden %v, a colour for each %v, round %v", d.axes[0].deleted, d.groups[0].vary, d.round)
	}
	book.strict = false
	if d, _ = book.read(sh, sh.charts[0].chart.Part); d.axes[0].deleted || d.groups[0].vary || d.round {
		t.Error("read as a file of Excel 2007's, it hides its axis or colours each bar")
	}
}

func TestThemeColors(t *testing.T) {
	b := &chartBook{theme: map[string]color.NRGBA{"dk1": {0, 0, 0, 255}, "accent1": {0x44, 0x72, 0xC4, 255}}}
	for _, tt := range []struct {
		xml  string
		want color.NRGBA
	}{
		{`<x:f xmlns:x="a"><x:schemeClr val="tx1"><x:lumMod val="25000"/><x:lumOff val="75000"/></x:schemeClr></x:f>`, color.NRGBA{0xBF, 0xBF, 0xBF, 255}},
		{`<f><schemeClr val="tx1"><alpha val="13000"/></schemeClr></f>`, color.NRGBA{0, 0, 0, 33}},
		{`<f><schemeClr val="accent1"><lumMod val="75000"/></schemeClr></f>`, color.NRGBA{0x2F, 0x54, 0x96, 255}},
		{`<f><srgbClr val="1F5FA8"/></f>`, color.NRGBA{0x1F, 0x5F, 0xA8, 255}},
	} {
		got, ok := b.color(parsePart([]byte(tt.xml)))
		if !ok || apart([3]int{int(got.R), int(got.G), int(got.B)}, [3]int{int(tt.want.R), int(tt.want.G), int(tt.want.B)}) > 1 || got.A != tt.want.A {
			t.Errorf("%s = %v, want %v", tt.xml, got, tt.want)
		}
	}
}

// On an axis of dates, points stand and are counted by their dates, whatever
// the order of the rows; the rows without one come last.
func TestDatesInOrder(t *testing.T) {
	no := math.NaN()
	s := &slots{horizontal: false, to: 100, cats: []datum{{num: 46113}, {num: no}, {num: 46054}, {num: 46082}}}
	p := &painter{scale: 1}
	c := &canvas{p: p, d: &drawing{}}
	c.dates(s, &plotAxis{major: no, code: "mmm yy", look: words{size: 10}}, 46054, 46113)
	if s.index(2) != 0 || s.index(3) != 1 || s.index(0) != 2 || s.index(1) != 3 {
		t.Errorf("counted %v", s.rank)
	}
	if s.count != 3 || s.place(2) != 0 || s.place(0) != 2 || !math.IsNaN(s.place(1)) {
		t.Errorf("%v months, places %v", s.count, s.places)
	}
	if s.texts[0].text != "Feb 26" {
		t.Errorf("texts %v", s.texts)
	}
}
