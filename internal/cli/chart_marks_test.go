package cli

import (
	"html"
	"image/png"
	"math"
	"os"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// What the marks of a chart say, and where they stand, is what the cells say.

// chartParts writes a table, runs the commands (; between words) and gives the parts.
func chartParts(t *testing.T, csv string, cmds ...string) (string, map[string]string) {
	t.Helper()
	path := filepath.Join(t.TempDir(), "a.xlsx")
	sheetsRun(t, "never", csv, "write", path, "Data", "--from", "csv")
	for _, c := range cmds {
		args := strings.Split(strings.ReplaceAll(c, "FILE", path), ";")
		sheetsRun(t, "never", "", args...)
	}
	parts := map[string]string{}
	rezip(t, path, func(name, part string) string { parts[name] = part; return part })
	return path, parts
}

const chart1 = "xl/charts/chart1.xml"

// A row hidden above the bar that stands out does not move the colour to the next one.
func TestColourStaysThroughAFilter(t *testing.T) {
	path, _ := chartParts(t, "Site,Units\nAda,4\nBo,9\nCy,6\nDov,8\nEli,3\n",
		"chart;add;FILE;Data;--type;column;--focus;Dov", "filter;FILE;Data;Units < 9")
	out := filepath.Join(t.TempDir(), "a.png")
	sheetsRun(t, "never", "", "render", path, "-o", out)
	f, err := os.Open(out)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	img, err := png.Decode(f)
	if err != nil {
		t.Fatal(err)
	}
	blue, grey := 0, 0 // the tallest run of each in one column of the picture
	b := img.Bounds()
	for x := b.Min.X + b.Dx()/4; x < b.Max.X; x++ {
		nb, ng := 0, 0
		for y := b.Min.Y; y < b.Max.Y; y++ {
			r, g, bl, _ := img.At(x, y).RGBA()
			switch [3]uint32{r >> 8, g >> 8, bl >> 8} {
			case [3]uint32{0x1F, 0x5F, 0xA8}:
				nb++
			case [3]uint32{0xBF, 0xBF, 0xBF}:
				ng++
			}
		}
		blue, grey = max(blue, nb), max(grey, ng)
	}
	if blue < grey { // Dov, 8, is the highest of those shown
		t.Errorf("the coloured bar is %d pixels high and a grey one %d: the colour is not on Dov", blue, grey)
	}
}

// Dates four weeks apart: no two of them have one place on the axis.
func TestWeeksFourByFourStandApart(t *testing.T) {
	_, parts := chartParts(t, "Period,Sales\n2026-01-01,10\n2026-01-29,40\n2026-02-26,12\n2026-03-26,30\n", "chart;add;FILE;Data")
	if g := regexp.MustCompile(`<c:baseTimeUnit val="(\w+)"/>`).FindStringSubmatch(parts[chart1]); g == nil || g[1] != "days" {
		t.Errorf("1 and 29 January stand on one place: the axis counts in %v", g)
	}
}

// A year of 52 weeks: 2023-01-01 and 2023-12-31 begin two of them.
func TestYearsOf52WeeksStandApart(t *testing.T) {
	_, parts := chartParts(t, "Begins,Sales\n2022-01-02,10\n2023-01-01,40\n2023-12-31,12\n2024-12-29,30\n", "chart;add;FILE;Data")
	if strings.Contains(parts[chart1], `<c:baseTimeUnit val="years"/>`) {
		t.Error("two points stand on 2023")
	}
}

// The figure on a bar is that of its cell, to the figures it writes.
func TestSmallFiguresAreWrittenWhole(t *testing.T) {
	for _, c := range []struct{ name, csv string }{
		{"percent", "Site,Defect rate\nA,0.04%\nB,0.15%\nC,0.24%\nD,0.03%\n"},
		{"price", "Plan,Price\nA,0.0004\nB,0.0015\nC,0.0024\nD,0.0003\n"},
	} {
		_, parts := chartParts(t, c.csv, "chart;add;FILE;Data;--type;column")
		code := html.UnescapeString(regexp.MustCompile(`<c:dLbls><c:numFmt formatCode="([^"]*)"`).FindStringSubmatch(parts[chart1])[1])
		pos, _, _ := strings.Cut(code, ";")
		_, dec, _ := strings.Cut(strings.TrimSuffix(pos, "%"), ".")
		scale := 1.0
		if strings.HasSuffix(pos, "%") {
			scale = 100
		}
		for _, v := range []float64{0.0004, 0.0015, 0.0024, 0.0003} {
			shown := strconv.FormatFloat(v*scale, 'f', len(dec), 64)
			if s, _ := strconv.ParseFloat(shown, 64); math.Abs(s/scale-v) > 0.1*v {
				t.Errorf("%s: %v is written %s (format %s)", c.name, v*scale, shown, code)
			}
		}
	}
}

func hiddenName(t *testing.T, parts map[string]string) string {
	t.Helper()
	g := regexp.MustCompile(`chart1\.focus"[^>]*>([^<]*)<`).FindStringSubmatch(parts["xl/workbook.xml"])
	if g == nil {
		t.Fatal("no hidden name")
	}
	return html.UnescapeString(g[1])
}

// A category that is TRUE: the hidden name compares it with TRUE.
func TestColourOnALogicalCategory(t *testing.T) {
	_, parts := chartParts(t, "Member,Units\nTRUE,4\nFALSE,9\n", "set;FILE;Data!A2;=1=1;Data!A3;=1=2",
		"chart;add;FILE;Data!A1:B3;--x;Member;--y;Units;--type;column;--focus;TRUE")
	if f := hiddenName(t, parts); !strings.Contains(f, ",1)=TRUE,") {
		t.Errorf("the cover asks for %s, so it lies over the bar that stands out", f)
	}
}

// Excel takes no text of over 255 characters in a formula.
func TestLongCategoryFitsAFormula(t *testing.T) {
	long := strings.TrimSpace(strings.Repeat("nobody answered the phone ", 12)) // 311
	_, parts := chartParts(t, "Answer,Votes\n"+long+",4\nFine,9\nBad,2\n", "chart;add;FILE;Data;--type;bar;--focus;"+long)
	for _, g := range regexp.MustCompile(`"([^"]*)"`).FindAllStringSubmatch(hiddenName(t, parts), -1) {
		if n := len([]rune(g[1])); n > 255 {
			t.Errorf("the hidden name has a text of %d characters", n)
		}
	}
}

// Nor a formula of over 8,192: a name too long to follow its row in one is only covered,
// or stays at its place. The chart is read back with the same bar in colour, and
// comes through a filter and an insert with it.
func TestLongCategoryFitsAWholeFormula(t *testing.T) {
	for _, kind := range []string{"bar", "column", "pie"} {
		for _, c := range []struct {
			length         int
			covers, follow bool
		}{{1000, true, true}, {2500, true, false}, {7600, true, false}, {8150, false, false}} {
			long := strings.Repeat("nobody answered the phone ", 400)[:c.length-1] + "z"
			path, parts := chartParts(t, "Answer,Votes\nBad,2\n"+long+",4\nFine,9\n", "chart;add;FILE;Data;--type;"+kind+";--focus;"+long)
			for round, edit := range [][]string{nil, {"rows", "insert", path, "Data!2"}, {"filter", path, "Data!A1:B5", "Votes > 3"}} {
				if edit != nil {
					sheetsRun(t, "never", "", edit...)
					rezip(t, path, func(name, part string) string { parts[name] = part; return part })
				}
				names := regexp.MustCompile(`chart1\.(focus|follow)"[^>]*>([^<]*)<`).FindAllStringSubmatch(parts["xl/workbook.xml"], -1)
				if len(names) != 2 {
					t.Fatalf("%s, %d: %d hidden names", kind, c.length, len(names))
				}
				for _, g := range names {
					f := html.UnescapeString(g[2])
					if len(f) >= 8192 {
						t.Errorf("%s, %d, edit %d: %s is a formula of %d characters", kind, c.length, round, g[1], len(f))
					}
					if says := strings.Contains(f, "nobody"); says != map[string]bool{"focus": c.covers, "follow": c.follow}[g[1]] {
						t.Errorf("%s, %d, edit %d: %s names the row: %v", kind, c.length, round, g[1], says)
					}
				}
				if at := regexp.MustCompile(`<c:dPt><c:idx val="(\d+)"/>`).FindAllStringSubmatch(parts[chart1], -1); len(at) == 0 {
					t.Errorf("%s, %d, edit %d: no mark stands out", kind, c.length, round)
				}
			}
		}
	}
}

// A chart whose series are named by hand keeps the names in the house style, and
// every reference written is one.
func TestHouseKeepsTypedNames(t *testing.T) {
	path := filepath.Join(t.TempDir(), "a.xlsx")
	f := excelize.NewFile()
	for i, r := range [][]any{{"A", 1, 2}, {"B", 3, 4}, {"C", 5, 6}} {
		f.SetSheetRow("Sheet1", "A"+strconv.Itoa(i+1), &r)
	}
	if err := f.AddChart("Sheet1", "G2", &excelize.Chart{Type: excelize.Col, Series: []excelize.ChartSeries{
		{Name: "Revenue", Categories: "Sheet1!$A$1:$A$3", Values: "Sheet1!$B$1:$B$3"},
		{Name: "Cost", Categories: "Sheet1!$A$1:$A$3", Values: "Sheet1!$C$1:$C$3"},
	}}); err != nil {
		t.Fatal(err)
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	rezip(t, path, func(name, part string) string { // as Excel and XlsxWriter write a typed name
		if name == chart1 {
			return regexp.MustCompile(`<tx><strRef><f>(\w+)</f></strRef></tx>`).ReplaceAllString(part, "<tx><v>$1</v></tx>")
		}
		return part
	})
	sheetsRun(t, "never", "", "chart", "set", path, "Sheet1!G2", "--house")
	rezip(t, path, func(name, part string) string {
		if name == chart1 {
			if strings.Contains(part, "<c:f></c:f>") {
				t.Error("a reference is empty: <c:tx><c:strRef><c:f></c:f>")
			}
			if !strings.Contains(part, "Revenue") {
				t.Error("the name Revenue is gone")
			}
		}
		return part
	})
}

// Dates of a few regions, not in order: two days of January are two bars.
func TestUnsortedDatesStandApart(t *testing.T) {
	_, parts := chartParts(t, "Date,Sales\n2026-03-20,5\n2026-01-10,9\n2026-04-05,3\n2026-01-25,7\n", "chart;add;FILE;Data;--type;column")
	if strings.Contains(parts[chart1], `<c:baseTimeUnit val="months"/>`) {
		t.Error("the bars of 10 and 25 January stand on each other")
	}
}

// A pie of one slice is drawn again after an edit like any other.
func TestPieOfOneSliceIsDrawnAgain(t *testing.T) {
	_, parts := chartParts(t, "City,Units\nOslo,4\n", "chart;add;FILE;Data!A1:B2;--type;pie", "set;FILE;Data!B2;77")
	if !strings.Contains(parts[chart1], "<c:v>77</c:v>") {
		t.Error("a pie of one slice is not drawn again: it has no values left")
	}
}

// What stands out is counted among the rows shown, in both editors, and is there
// again after its row was out of sight.
func TestMarksAreCountedAmongTheRowsShown(t *testing.T) {
	marks := map[string]string{"column": `<c:dPt><c:idx val="(\d+)"/>`, "bar": `<c:dPt><c:idx val="(\d+)"/>`, "line": `<c:idx val="(\d+)"/>(?:[^d]|d[^L]|dL[^b]|dLb[^l]|dLblP|dLbls)*?<c:dLblPos val="t"/>`}
	for _, editor := range []string{"never", "always"} {
		for kind, mark := range marks {
			path := filepath.Join(t.TempDir(), "a.xlsx")
			sheetsRun(t, editor, "Site,Units\nAda,4\nBo,9\nCy,6\nDov,8\nEli,3\n", "write", path, "Data", "--from", "csv")
			sheetsRun(t, editor, "", "chart", "add", path, "Data", "--type", kind, "--focus", "Dov")
			for _, step := range []struct {
				does string
				at   int // the point, 8 where none is shown
			}{
				{"rows group FILE Data!3 --fold", 2},
				{"rows unfold FILE Data!3", 3},
				{"filter FILE Data Units<9", 2},
				{"filter FILE Data Units<7", 8},
				{"set FILE Data!B4 5", 8},
				{"filter FILE Data --clear", 3},
				{"rows insert FILE Data!3", 4},
				{"set FILE Data!A3 Abe Data!B3 7", 4},
				{"filter FILE Data Site=Dov", 0},
				{"filter FILE Data --clear", 4},
			} {
				var args []string
				for _, w := range strings.Fields(step.does) {
					args = append(args, strings.Replace(w, "FILE", path, 1))
				}
				sheetsRun(t, editor, "", args...)
				rezip(t, path, func(name, part string) string {
					if name != chart1 {
						return part
					}
					g := regexp.MustCompile(mark).FindStringSubmatch(part)
					at := 8
					if g != nil {
						if at, _ = strconv.Atoi(g[1]); at > 1000 {
							at = 8
						}
					}
					if at != step.at && !(kind == "line" && step.does == "filter FILE Data Site=Dov") { // its last point has the figure at its side
						t.Errorf("%s, %s: after %s what stands out is point %d, want %d", editor, kind, step.does, at, step.at)
					}
					return part
				})
			}
		}
	}
}

// A chart whose names are typed keeps them through later edits, and what is asked of
// it by those names finds them.
func TestTypedNamesStayTyped(t *testing.T) {
	path := filepath.Join(t.TempDir(), "a.xlsx")
	f := excelize.NewFile()
	for i, r := range [][]any{{"Site", "x", "y"}, {"A", 1, 2}, {"B", 3, 4}, {"C", 5, 6}} {
		f.SetSheetRow("Sheet1", "A"+strconv.Itoa(i+1), &r)
	}
	if err := f.AddChart("Sheet1", "G2", &excelize.Chart{Type: excelize.Scatter, Series: []excelize.ChartSeries{
		{Name: "Sheet1!$B$1", Categories: "Sheet1!$C$2:$C$4", Values: "Sheet1!$B$2:$B$4"}}}); err != nil {
		t.Fatal(err)
	}
	if err := f.AddChart("Sheet1", "G30", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{
		{Name: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$B$2:$B$4"},
		{Name: "Sheet1!$C$1", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$C$2:$C$4"}}}); err != nil {
		t.Fatal(err)
	}
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	typed := map[string]string{"B": "Revenue & more", "C": "Cost"}
	rezip(t, path, func(name, part string) string {
		if !strings.HasPrefix(name, "xl/charts/") {
			return part
		}
		return regexp.MustCompile(`<tx><strRef><f>Sheet1!\$(\w)\$1</f></strRef></tx>`).ReplaceAllStringFunc(part, func(m string) string {
			return "<tx><v>" + html.EscapeString(typed[m[len("<tx><strRef><f>Sheet1!$"):][:1]]) + "</v></tx>"
		})
	})
	sheetsRun(t, "never", "", "chart", "set", path, "Sheet1!G2", "--house")
	sheetsRun(t, "never", "", "chart", "set", path, "Sheet1!G30", "--house")
	sheetsRun(t, "never", "", "chart", "set", path, "Sheet1!G30", "--focus", "Cost")
	sheetsRun(t, "never", "", "set", path, "Sheet1!B4", "50")
	sheetsRun(t, "always", "", "rows", "insert", path, "Sheet1!2")
	seen := 0
	rezip(t, path, func(name, part string) string {
		if strings.HasPrefix(name, "xl/charts/chart") {
			seen++
			if strings.Contains(part, "<c:f></c:f>") || !strings.Contains(part, "<c:tx><c:v>Revenue &amp; more</c:v></c:tx>") {
				t.Errorf("%s: a typed name is gone, or a reference empty", name)
			}
		}
		return part
	})
	if seen != 2 {
		t.Errorf("%d charts, want 2", seen)
	}
	if out := sheetsRun(t, "never", "", "check", path); !strings.Contains(out, "no problems found") {
		t.Error(out)
	}
}
