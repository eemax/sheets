package render

import (
	"archive/zip"
	"bytes"
	"fmt"
	"image"
	"image/color"
	"image/draw"
	"image/png"
	"io"
	"math"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"testing"
	"time"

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
	c.p.heard = drawnWords
	c.draw()
	return toPixels(img, 2)
}

// drawnWords is where drawHouse puts what is written, if anywhere.
var drawnWords *[]heard

// wordsOf draws a chart, changed by change, and gives its words as a line each,
// "x y text", down and across.
func wordsIn(t *testing.T, name string, change func(d *drawing)) (out []heard, px pixels) {
	t.Helper()
	drawnWords = &out
	defer func() { drawnWords = nil }()
	px = drawHouse(t, name, change)
	sh, _ := load(houseBook, Options{Sheet: name})
	for i := range out {
		out[i].x, out[i].y = out[i].x-float64(sh.charts[0].x), out[i].y-float64(sh.charts[0].y)
	}
	return out, px
}

// wordsApart says which words of one drawing another has not, there.
func wordsApart(want, got []heard) (out []string) {
	const near = 4
	left := slices.Clone(got)
	for _, w := range want {
		i := slices.IndexFunc(left, func(g heard) bool {
			return g.text == w.text && math.Abs(g.x-w.x) <= near && math.Abs(g.y-w.y) <= near
		})
		if i < 0 {
			out = append(out, fmt.Sprintf("%q is not at %.0f,%.0f", w.text, w.x, w.y))
			continue
		}
		left = slices.Delete(left, i, i+1)
	}
	for _, g := range left {
		out = append(out, fmt.Sprintf("%q is at %.0f,%.0f", g.text, g.x, g.y))
	}
	return out
}

// gridsIn finds the thin light lines of a picture, white on both sides, across
// (true) or down, by where they lie: the gridlines, and the line of an axis.
// They run over a part of it at least.
func gridsIn(x pixels, across bool, part float64) (out []int) {
	n, m := x.h, x.w
	if !across {
		n, m = m, n
	}
	at := func(i, j int) int {
		if across {
			i, j = j, i
		}
		c := x.at(i, j)
		if apart(c, [3]int{c[0], c[0], c[0]}) > 3 {
			return 0
		}
		return c[0]
	}
	last := -9
	for i := 3; i < n-3; i++ {
		long := 0
		for j := range m {
			if c := at(i, j); c >= 160 && c <= 249 && at(i-3, j) >= 252 && at(i+3, j) >= 252 {
				long++
			}
		}
		if float64(long) > part*float64(m) {
			if i-last > 2 {
				out = append(out, i)
			}
			last = i
		}
	}
	return out
}

// testdata/charts/words.txt has the words of each picture and where they stand.
// They were read off Excel's pictures by a program that reads text, and held to
// what is drawn here (2026-12-23): the pictures alone would let one name stand
// for another of its length.
func TestChartWords(t *testing.T) {
	const file = "testdata/charts/words.txt"
	want := map[string][]heard{}
	data, _ := os.ReadFile(file)
	for _, l := range strings.Split(string(data), "\n") {
		if f := strings.SplitN(l, "\t", 4); len(f) == 4 {
			x, _ := strconv.ParseFloat(f[1], 64)
			y, _ := strconv.ParseFloat(f[2], 64)
			want[f[0]] = append(want[f[0]], heard{f[3], x, y})
		}
	}
	files, _ := filepath.Glob("testdata/charts/*.png")
	var all strings.Builder
	// A line of one that the other has nothing of: bars and words hide some.
	without := func(a, b pixels) (out []string) {
		for _, across := range []bool{true, false} {
			some := gridsIn(b, across, 0.12)
			for _, at := range gridsIn(a, across, 0.35) {
				if !slices.ContainsFunc(some, func(o int) bool { return max(at-o, o-at) <= 2 }) {
					out = append(out, fmt.Sprintf("%s at %d", map[bool]string{true: "across", false: "down"}[across], at))
				}
			}
		}
		return out
	}
	for _, f := range files {
		name := strings.TrimSuffix(filepath.Base(f), ".png")
		none := func(*drawing) {}
		got, px := wordsIn(t, name, none)
		for _, g := range got {
			fmt.Fprintf(&all, "%s\t%.0f\t%.0f\t%s\n", name, g.x, g.y, g.text)
		}
		for _, d := range wordsApart(want[name], got) {
			t.Errorf("%s: %s", name, d)
		}
		excel := readPixels(t, f)
		if a, b := without(excel, px), without(px, excel); len(a)+len(b) > 0 {
			t.Errorf("%s: gridlines missing %v, and not Excel's %v", name, a, b)
		}

		// Names the other way round, and no gridlines, are seen in every chart
		// that has any.
		back, _ := wordsIn(t, name, func(d *drawing) {
			for _, g := range d.groups {
				for _, s := range g.series {
					slices.Reverse(s.cats)
				}
			}
		})
		if d := wordsApart(got, back); len(d) == 0 && hasNames(t, name) {
			t.Errorf("%s: names the other way round are not seen", name)
		}
		had := false
		_, bare := wordsIn(t, name, func(d *drawing) {
			for _, a := range d.axes {
				had = had || a.grid != nil && !a.deleted
				a.grid = nil
			}
		})
		if had && len(without(excel, bare)) == 0 {
			t.Errorf("%s: its gridlines gone are not seen", name)
		}
	}
	if os.Getenv("CHART_WORDS") != "" { // write them anew, to be held to Excel's pictures again
		os.WriteFile(file, []byte(all.String()), 0o644)
	}
}

// hasNames tells a chart with more than one name along its axis, of which the
// other way round is another.
func hasNames(t *testing.T, name string) bool {
	has := false
	wordsIn(t, name, func(d *drawing) {
		for _, g := range d.groups {
			for _, s := range g.series {
				if n := len(s.cats); n > 1 && s.cats[0].text != s.cats[n-1].text && g.kind != "scatter" && (g.cat == nil || g.cat.kind != "dateAx") {
					has = true
				}
			}
		}
	})
	return has
}

// Where a file does not say how to show cells without a number, as XlsxWriter's
// do not, Excel leaves a gap: testdata/blanks has its picture of such a chart.
func TestMissingValuesAsExcelDrawsThem(t *testing.T) {
	sh, err := load("testdata/blanks/gap.xlsx", Options{})
	if err != nil {
		t.Fatal(err)
	}
	want, got := readPixels(t, "testdata/blanks/gap.png"), toPixels(sh.chartImage(sh.charts[0], 2), 2)
	parts := func(x pixels) (n int) { // of the line
		last := -9
		for px := range x.w * 3 / 4 {
			for py := x.h / 5; py < x.h*4/5; py++ {
				if c := x.at(px, py); c[2]-c[0] > 60 {
					if px-last > 3 {
						n++
					}
					last = px
					break
				}
			}
		}
		return n
	}
	if a, b := parts(want), parts(got); a != 2 || b != a {
		t.Errorf("the line stands in %d parts, in Excel in %d", b, a)
	}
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

// changed draws a chart of excelize's with its part edited.
func changedChart(t *testing.T, kind excelize.ChartType, change func(part string) string) (img image.Image, missing string) {
	t.Helper()
	rows := [][]any{{"", "Units"}, {"a", 3}, {"b", 5}, {"c", 4}, {"d", 6}}
	sh := bookOf(t, rows, &excelize.Chart{Type: kind, Series: []excelize.ChartSeries{{Name: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$5", Values: "Sheet1!$B$2:$B$5"}}})
	r, err := zip.NewReader(bytes.NewReader(sh.data), int64(len(sh.data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	w := zip.NewWriter(&out)
	done := false
	for _, f := range r.File {
		in, _ := f.Open()
		b, _ := io.ReadAll(in)
		in.Close()
		if strings.HasPrefix(f.Name, "xl/charts/chart") {
			now := change(string(b))
			done = now != string(b)
			b = []byte(now)
		}
		to, _ := w.Create(f.Name)
		to.Write(b)
	}
	w.Close()
	if !done {
		t.Fatal("nothing changed in the chart")
	}
	path := filepath.Join(t.TempDir(), "changed.xlsx")
	os.WriteFile(path, out.Bytes(), 0o644)
	if sh, err = load(path, Options{}); err != nil {
		t.Fatal(err)
	}
	img, res := sh.draw(Options{Scale: 1})
	return img, res.Missing
}

// put writes something into a part, before the first of an element.
func put(part, before, what string) string {
	i := regexp.MustCompile(`<(?:c:)?` + before + `[ >/]`).FindStringIndex(part)
	if i == nil {
		return part
	}
	pre := ""
	if strings.HasPrefix(part[i[0]:], "<c:") {
		pre = "c:"
	}
	return part[:i[0]] + strings.ReplaceAll(what, "~", pre) + part[i[0]:]
}

const inkA = ` xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"`

// A file others draw is drawn, at once: a figure far off a fixed axis under a
// dashed line, a series with a number below nothing, a group without series.
func TestRenderHostileCharts(t *testing.T) {
	values := regexp.MustCompile(`<((?:c:)?)scaling>`)
	fixed := func(part string) string { // the axis ends at 10
		at := strings.Index(part, "valAx>")
		return part[:at] + values.ReplaceAllString(part[at:], `<${1}scaling><${1}max val="10"/><${1}min val="0"/>`)
	}
	literal := func(part string, v string) string {
		return regexp.MustCompile(`(?s)<((?:c:)?)val>.*?</(?:c:)?val>`).ReplaceAllString(part, `<${1}val><${1}numLit><${1}ptCount val="3"/><${1}pt idx="0"><${1}v>3</${1}v></${1}pt><${1}pt idx="1"><${1}v>`+v+`</${1}v></${1}pt><${1}pt idx="2"><${1}v>4</${1}v></${1}pt></${1}numLit></${1}val>`)
	}
	dashedLine := func(part string) string {
		part = regexp.MustCompile(`(?s)(<(?:c:)?ser>.*?)<((?:c:)?)spPr>.*?</(?:c:)?spPr>`).ReplaceAllString(part, "$1")
		return regexp.MustCompile(`(?s)(<(?:c:)?ser>.*?</((?:c:)?)tx>)`).ReplaceAllString(part, `$1<${2}spPr><a:ln`+inkA+` w="28575"><a:prstDash val="dash"/></a:ln></${2}spPr>`)
	}
	for _, tt := range []struct {
		name   string
		kind   excelize.ChartType
		change func(string) string
	}{
		{"a point 1e8 off its axis", excelize.Line, func(p string) string { return dashedLine(literal(fixed(p), "100000000")) }},
		{"a point 1e18 off its axis", excelize.Line, func(p string) string { return dashedLine(literal(fixed(p), "1e18")) }},
		{"a point 1e300 off its axis", excelize.Line, func(p string) string { return dashedLine(literal(fixed(p), "1e300")) }},
		{"a series numbered -1", excelize.Line, func(p string) string {
			p = regexp.MustCompile(`(<(?:c:)?ser>\s*<(?:c:)?idx val=")\d+`).ReplaceAllString(p, "${1}-1")
			return regexp.MustCompile(`(?s)<(?:c:)?marker>.*?</(?:c:)?marker>`).ReplaceAllString(p, "")
		}},
		{"a group of bars without series", excelize.Col, func(p string) string {
			return put(p, "barChart", `<~barChart><~barDir val="col"/><~varyColors val="1"/></~barChart>`)
		}},
		{"a pie without series", excelize.Pie, func(p string) string {
			return regexp.MustCompile(`(?s)<(?:c:)?ser>.*</(?:c:)?ser>`).ReplaceAllString(p, "")
		}},
		{"a title in letters of 4 million points", excelize.Col, func(p string) string {
			return regexp.MustCompile(` sz="\d+"`).ReplaceAllString(p, ` sz="400000000"`)
		}},
	} {
		start := time.Now()
		img, _ := changedChart(t, tt.kind, tt.change)
		if took := time.Since(start); took > 5*time.Second {
			t.Errorf("%s: %v", tt.name, took)
		}
		if img.Bounds().Empty() {
			t.Errorf("%s: not drawn", tt.name)
		}
	}
}

// What a chart has that is not drawn is said, each in its own words.
func TestRenderSaysWhatItLeavesOut(t *testing.T) {
	red := `<a:solidFill` + inkA + `><a:srgbClr val="FF0000"/></a:solidFill>`
	for _, tt := range []struct {
		want   string
		kind   excelize.ChartType
		change func(string) string
	}{
		{"the words its labels take from cells", excelize.Col, func(p string) string {
			p = regexp.MustCompile(`(?s)<(?:c:)?dLbls>.*?</(?:c:)?dLbls>`).ReplaceAllString(p, "")
			return put(p, "cat", `<~dLbls><~dLbl><~idx val="1"/><~tx><~rich><a:bodyPr`+inkA+`/><a:p`+inkA+`><a:fld id="{AAAAAAAA-0000-0000-0000-000000000001}" type="CELLRANGE"><a:rPr/><a:t>[CELLRANGE]</a:t></a:fld></a:p></~rich></~tx><~showVal val="0"/></~dLbl></~dLbls>`)
		}},
		{"the look of single markers", excelize.Line, func(p string) string {
			return put(p, "cat", `<~dPt><~idx val="1"/><~marker><~symbol val="circle"/><~size val="18"/><~spPr>`+red+`</~spPr></~marker></~dPt>`)
		}},
		{"the look of single stretches", excelize.Line, func(p string) string {
			return put(p, "cat", `<~dPt><~idx val="1"/><~spPr><a:ln`+inkA+` w="50800">`+red+`</a:ln></~spPr></~dPt>`)
		}},
		{"its gradients", excelize.Col, func(p string) string {
			return put(p, "cat", `<~dPt><~idx val="1"/><~spPr><a:gradFill`+inkA+`><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill></~spPr></~dPt>`)
		}},
		{"its drop lines", excelize.Area, func(p string) string {
			return put(p, "axId", `<~dropLines><~spPr><a:ln`+inkA+` w="9525">`+red+`</a:ln></~spPr></~dropLines>`)
		}},
	} {
		if _, got := changedChart(t, tt.kind, tt.change); !strings.Contains(got, tt.want) {
			t.Errorf("not said: %s (said: %q)", tt.want, got)
		}
	}
	// Labels of cells do not print the name of their field, and a title in two
	// looks is folded as one in one.
	var said []heard
	c := &canvas{p: &painter{img: image.NewRGBA(image.Rect(0, 0, 400, 200)), scale: 1, heard: &said}, d: &drawing{}, w: 400, h: 200}
	plain, bold := words{size: 14, ink: black}, words{size: 14, bold: true, ink: black}
	c.d.title = &caption{lines: [][]run{{{"A title with ", plain}, {"one bold part", bold}, {" that is long enough for Excel to fold it over", plain}}}}
	c.title()
	for _, h := range said {
		if w := c.p.wide(h.text, bold); h.x-w/2 < 0 || h.x+w/2 > 400 {
			t.Errorf("%q runs off the chart, at %.0f", h.text, h.x)
		}
	}
	if len(said) < 4 {
		t.Errorf("the title is written as %v", said)
	}
}
