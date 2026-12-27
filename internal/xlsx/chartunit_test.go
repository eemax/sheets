package xlsx

import (
	"fmt"
	"math"
	"regexp"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// chartTable is a workbook with one table on S, its number columns in formats.
func chartTable(t *testing.T, rows [][]any, formats ...string) *grid.Workbook {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	f.SetSheetName("Sheet1", "S")
	for r, row := range rows {
		f.SetSheetRow("S", grid.CellName(r+1, 1), &row)
	}
	for c, code := range formats {
		if code == "" {
			continue
		}
		id, err := f.NewStyle(&excelize.Style{CustomNumFmt: &code})
		if err != nil {
			t.Fatal(err)
		}
		f.SetCellStyle("S", grid.CellName(2, c+1), grid.CellName(len(rows), c+1), id)
	}
	b, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	wb, err := ReadBytes(b.Bytes())
	if err != nil {
		t.Fatal(err)
	}
	return wb
}

// chartOver is a chart of that table, its first column by the others.
func chartOver(t *testing.T, wb *grid.Workbook, s ChartSpec) ChartSpec {
	t.Helper()
	used := wb.Sheet("S").Used()
	col := func(c, r1, r2 int) string { return ChartRef("S", grid.Range{R1: r1, C1: c, R2: r2, C2: c}) }
	s.Categories, s.CategoryName = col(1, 2, used.R2), col(1, 1, 1)
	for c := 2; c <= used.C2; c++ {
		s.Series = append(s.Series, SeriesSpec{Name: col(c, 1, 1), Values: col(c, 2, used.R2)})
	}
	if s.Type == "" {
		s.Type = "column"
	}
	if s.Width == 0 {
		s.Width, s.Height = 640, 360
	}
	s.Font = "Calibri"
	if err := s.fill(wb); err != nil {
		t.Fatal(err)
	}
	return s
}

// What a reader takes a bar for (the figure on it, by the unit said of it) is
// what the cells hold: whoever states the scale, and wherever.
func TestScaleSaid(t *testing.T) {
	const kr = `#,##0 "kr"`
	for _, tt := range []struct {
		name, header, format, title, sub string
		stored                           float64
		shows, under                     string
		doubt                            bool
	}{
		{name: "header in tkr in a title not given, subtitle in Mkr", header: "Omsättning (tkr)", title: "-", sub: "Omsättning, Mkr", stored: 2500, shows: "2,500 tkr", under: "Omsättning, Mkr", doubt: true},
		{name: "header in tkr in the title, subtitle in Mkr", header: "Omsättning (tkr)", title: "Omsättning (tkr) växer", sub: "Helår, Mkr", stored: 2500, shows: "2,500 tkr", under: "Helår, Mkr", doubt: true},
		{name: "header in tkr not shown, subtitle in Mkr", header: "Omsättning (tkr)", title: "Den växer", sub: "Omsättning, Mkr", stored: 2500, shows: "2.50", under: "Omsättning, Mkr"},
		{name: "header in tkr in a title not given, subtitle too", header: "Omsättning (tkr)", title: "-", sub: "Omsättning, tkr", stored: 2500, shows: "2,500", under: "Omsättning, tkr"},
		{name: "kr, nothing said", header: "Omsättning", format: kr, stored: 5200000, shows: "5.2", under: "Omsättning, Mkr"},
		{name: "subtitle in tkr", header: "Omsättning", format: kr, sub: "Omsättning, tkr", stored: 5200000, shows: "5,200", under: "Omsättning, tkr"},
		{name: "subtitle in Mkr", header: "Omsättning", format: kr, sub: "Mkr per år", stored: 5200000, shows: "5.2", under: "Mkr per år"},
		{name: "subtitle in thousands of dollars", header: "Revenue", format: `"$"#,##0`, sub: "Revenue, $ thousands", stored: 5200000, shows: "5,200", under: "Revenue, $ thousands"},
		{name: "subtitle in tkr, cells say nothing", header: "Omsättning", sub: "Omsättning, tkr", stored: 5200, shows: "5,200", under: "Omsättning, tkr", doubt: true},
		{name: "subtitle in Mkr over a few thousand", header: "Omsättning", format: kr, sub: "Omsättning, Mkr", stored: 5200, shows: "5,200 kr", under: "Omsättning, Mkr", doubt: true},
		{name: "subtitle that counts customers", header: "Omsättning", format: kr, sub: "Enkät till 1 000 kunder", stored: 5200000, shows: "5.2", under: "Enkät till 1 000 kunder, Mkr"},
		{name: "subtitle with an amount", header: "Omsättning", format: kr, sub: "Efter 2 miljoner besök", stored: 5200000, shows: "5.2", under: "Efter 2 miljoner besök, Mkr"},
		{name: "format in tkr", header: "Omsättning", format: `#,##0 "tkr"`, stored: 250000, shows: "250", under: "Omsättning, Mkr"},
		{name: "format in tkr, small", header: "Omsättning", format: `#,##0 "tkr"`, stored: 2500, shows: "2,500", under: "Omsättning, tkr"},
		{name: "format that shows ones in tkr", header: "Omsättning", format: `#,##0, "tkr"`, stored: 5200000, shows: "5.2", under: "Omsättning, Mkr"},
		{name: "format in tkr, subtitle in Mkr", header: "Omsättning", format: `#,##0 "tkr"`, sub: "Omsättning, Mkr", stored: 250000, shows: "250", under: "Omsättning, Mkr"},
		{name: "format in Mkr, subtitle in tkr", header: "Omsättning", format: `#,##0 "Mkr"`, sub: "Omsättning, tkr", stored: 250, shows: "250 Mkr", under: "Omsättning, tkr", doubt: true},
		{name: "header in tkr", header: "Omsättning (tkr)", stored: 5200000, shows: "5,200,000", under: "Omsättning (tkr)"},
		{name: "header in tkr, cells in kr", header: "Omsättning (tkr)", format: kr, stored: 5200, shows: "5,200", under: "Omsättning (tkr)"},
		{name: "header and a format of thousands", header: "Omsättning, tkr", format: `#,##0,`, stored: 5200000, shows: "5,200", under: "Omsättning, tkr"},
		{name: "header in tkr, not shown", header: "Omsättning (tkr)", title: "Norge växer", sub: "Helår 2026", stored: 5200, shows: "5,200", under: "Helår 2026, tkr"},
		{name: "header in tkr, format in Mkr", header: "Omsättning (tkr)", format: `#,##0 "Mkr"`, stored: 52, shows: "52 Mkr", under: "Omsättning (tkr)", doubt: true},
		{name: "header in Mio. €", header: "Umsatz (Mio. €)", stored: 5.2, shows: "5.2", under: "Umsatz (Mio. €)"},
		{name: "header in $K", header: "Revenue ($K)", format: `"$"#,##0`, stored: 5200, shows: "5,200", under: "Revenue ($K)"},
		{name: "title with an amount", header: "Omsättning", format: kr, title: "Omsättningen växte med 0,4 miljoner", stored: 850000, shows: "850", under: "Belopp i tkr"},
		{name: "title that names the column", header: "Omsättning", format: kr, title: "Omsättning växte med 0,4 miljoner", stored: 850000, shows: "850", under: "Belopp i tkr"},
	} {
		wb := chartTable(t, [][]any{{"Månad", tt.header}, {"A", tt.stored}, {"B", tt.stored / 2}}, "", tt.format)
		title := map[string]string{"": "Den växer", "-": ""}[tt.title] // "-" for none given
		if len(tt.title) > 1 {
			title = tt.title
		}
		s := chartOver(t, wb, ChartSpec{Title: title, Subtitle: tt.sub})
		d := &draw{spec: s}
		if got := FormatNumber(tt.stored, d.valueFormat(tt.stored)); got != tt.shows {
			t.Errorf("%s: the bar says %q, want %q", tt.name, got, tt.shows)
		}
		if s.sub != tt.under {
			t.Errorf("%s: under the title %q, want %q", tt.name, s.sub, tt.under)
		}
		if s.Doubt() != "" != tt.doubt {
			t.Errorf("%s: doubt %q", tt.name, s.Doubt())
		}
	}
}

func TestScaleIn(t *testing.T) {
	for text, want := range map[string]string{
		"tkr": "1000 kr", "Omsättning, Mkr": "1e+06 kr", "mdkr": "1e+09 kr", "TSEK": "1000 SEK", "MEUR": "1e+06 EUR", "EUR m": "1e+06 EUR", "$K": "1000 $", "k€": "1000 €",
		"Mio. €": "1e+06 €", "Tsd. €": "1000 €", "thousands": "1000 ", "Kosten in Tausend": "0 ", "millions of $": "1e+06 ", "('000)": "1000 ", "1 000 kr": "1000 kr", "in 1,000": "1000 ",
		"mill. kr": "1e+06 kr", "": "0 ", "Omsättning, kr": "0 ", "2 miljoner kunder": "0 ", "Survey of 1,000 customers": "0 ", "5,000 kr": "0 ", "tkr och Mkr": "-1 kr",
		"Markt": "0 ", "TV": "0 ", "Millau": "0 ", "Mike": "0 ",
	} {
		v, s := scaleIn(text)
		if got := fmt.Sprintf("%g %s", v, s); got != want {
			t.Errorf("%q states %q, want %q", text, got, want)
		}
	}
}

// Different units do not share an axis, whichever way a chart comes to it.
func TestUnitsApart(t *testing.T) {
	const usd, pct = `"$"#,##0`, `0%`
	for _, tt := range []struct {
		name    string
		headers []any
		formats []string
		typ     string
		refused bool
	}{
		{"dollars and dollars", []any{"Q", "Revenue", "Cost"}, []string{"", usd, usd}, "line", false},
		{"dollars and percent", []any{"Q", "Revenue", "Margin"}, []string{"", usd, pct}, "line", true},
		{"dollars and pieces", []any{"Q", "Revenue", "Units"}, []string{"", usd, ""}, "column", true},
		{"dollars and euros", []any{"Q", "US", "DE"}, []string{"", usd, `#,##0 "€"`}, "column", true},
		{"tkr and Mkr by header", []any{"Q", "Utfall (tkr)", "Budget (Mkr)"}, nil, "column", true},
		{"tkr and tkr", []any{"Q", "Utfall (tkr)", "Budget (tkr)"}, nil, "column", false},
		{"tkr and Mkr by format", []any{"Q", "Utfall", "Budget"}, []string{"", `#,##0 "tkr"`, `#,##0 "Mkr"`}, "column", true},
	} {
		s := chartOver(t, chartTable(t, [][]any{tt.headers, {"A", 5, 4}, {"B", 6, 3}}, tt.formats...), ChartSpec{Type: tt.typ})
		if err := s.refused(); err != nil != tt.refused {
			t.Errorf("%s: %v", tt.name, err)
		}
	}
}

func TestTitlesKeepToOneLanguage(t *testing.T) {
	for _, tt := range []struct {
		headers      []any
		format       string
		title, under string
	}{
		{[]any{"Land", "Einnahmen"}, `#,##0 "€"`, "Einnahmen nach Land", "Beträge in Mio. €"},
		{[]any{"Månad", "Norge", "Sverige"}, "", "Norge och Sverige per månad", "I miljoner"},
		{[]any{"Månad", "Omsättning", "Kostnad"}, "", "Omsättning och kostnad per månad", "I miljoner"},
		{[]any{"Land", "Dings"}, "", "Dings · Land", ""},
		{[]any{"Land", "Budget"}, "", "Budget · Land", ""},
		{[]any{"Kunde", "Umsatz", "Kosten"}, `#,##0 "€"`, "Umsatz und Kosten nach Kunde", "Beträge in Mio. €"},
		{[]any{"Month", "Revenue", "Cost"}, `"$"#,##0`, "Revenue and Cost by Month", ""},
		{[]any{"Måned", "Omsætning"}, "", "Omsætning pr. måned", "I mio."},
	} {
		rows := [][]any{tt.headers}
		for _, n := range []string{"X", "Y"} {
			row := []any{n}
			for range tt.headers[1:] {
				row = append(row, 5200000)
			}
			rows = append(rows, row)
		}
		s := chartOver(t, chartTable(t, rows, "", tt.format, tt.format), ChartSpec{})
		if s.head != tt.title || s.sub != tt.under {
			t.Errorf("%v: %q over %q, want %q over %q", tt.headers, s.head, s.sub, tt.title, tt.under)
		}
	}
}

func TestPieSaysShareOnce(t *testing.T) {
	for header, want := range map[string]string{
		"Andel": "Andel av totalen", "Andel av försäljningen": "Andel av försäljningen", "Kostnad": "Kostnad, andel av totalen",
	} {
		s := chartOver(t, chartTable(t, [][]any{{"Månad", header}, {"Löner", .6}, {"Övrigt", .4}}, "", "0%"), ChartSpec{Type: "pie", Title: "Lönerna är störst"})
		if s.sub != want {
			t.Errorf("%s: %q, want %q", header, s.sub, want)
		}
	}
}

// written gives the values an axis writes, by the step and format it is given.
func written(t *testing.T, part, axis string) (out []string, step float64) {
	t.Helper()
	at := strings.Index(part, `<c:axPos val="`+axis+`"/>`)
	at = strings.LastIndex(part[:at], "<c:valAx>")
	el := part[at : at+strings.Index(part[at:], "</c:valAx>")]
	step, _ = strconv.ParseFloat(regexp.MustCompile(`majorUnit val="([^"]*)"`).FindStringSubmatch(el + `majorUnit val="0"`)[1], 64)
	code := strings.NewReplacer("&#34;", `"`, "&quot;", `"`).Replace(regexp.MustCompile(`formatCode="([^"]*)"`).FindStringSubmatch(el)[1])
	return []string{code}, step
}

// A line that does not move has an axis of its size: 120 beside 0, 50, 100, 150,
// not 120.000 and 120.25.
func TestFlatAxis(t *testing.T) {
	for _, tt := range []struct {
		values []any
		step   float64
	}{
		{[]any{120000, 120000, 120000}, 50000},
		{[]any{120}, 50},
		{[]any{0, 0}, 0.25},
		{[]any{-40, -40}, 10},
		{[]any{120000, 120001, 120000}, 200},
	} {
		rows := [][]any{{"Month", "Rent"}}
		for i, v := range tt.values {
			rows = append(rows, []any{fmt.Sprint("M", i), v})
		}
		s := chartOver(t, chartTable(t, rows), ChartSpec{Type: "line"})
		part, _ := chartXML(s, 1)
		code, step := written(t, part, "l")
		if step != tt.step {
			t.Errorf("%v: a step of %v, want %v", tt.values, step, tt.step)
		}
		if a, b := FormatNumber(step*10, code[0]), FormatNumber(step*11, code[0]); a == b {
			t.Errorf("%v: the axis says %s twice", tt.values, a)
		}
	}
}

// Under a scatter plot every number is another, and a year is no figure.
func TestScatterTicks(t *testing.T) {
	for _, tt := range []struct {
		name   string
		format string
		values []float64
		want   string // of the largest
	}{
		{"a small reach", "", []float64{10, 10.2, 10.5, 11, 10.7}, "11.00"},
		{"years", "", []float64{2010, 2012, 2024}, "2024"},
		{"thousands", "", []float64{1500, 4000, 12000}, "12,000"},
		{"thousandths", "", []float64{0.001, 0.004, 0.003}, "0.004"},
		{"percent", "0%", []float64{0.1, 0.25}, "25%"},
	} {
		rows := [][]any{{"Size", "Price"}}
		for i, v := range tt.values {
			rows = append(rows, []any{v, 100 + 10*i})
		}
		s := chartOver(t, chartTable(t, rows, tt.format), ChartSpec{Type: "scatter"})
		part, _ := chartXML(s, 1)
		code, step := written(t, part, "b")
		f := code[0]
		top := tt.values[len(tt.values)-1]
		for _, v := range tt.values {
			top = max(top, v)
		}
		if f != "0" {
			if a, b := FormatNumber(top, f), FormatNumber(top+step, f); a == b || step == 0 {
				t.Errorf("%s: %s twice, in steps of %v (%s)", tt.name, a, step, f)
			}
			if got := FormatNumber(top, f); got != tt.want {
				t.Errorf("%s: %s, want %s", tt.name, got, tt.want)
			}
		} else if tt.name != "years" || step != math.Trunc(step) {
			t.Errorf("%s: written as years, in steps of %v", tt.name, step)
		}
	}
}

// A tick between two years would be written as one of them.
func TestScatterOfYears(t *testing.T) {
	next := 1.0
	if raceSlow > 1 {
		next = 13 // arithmetic on one goroutine: the plain run has every year
	}
	for from := 1995.0; from <= 2020; from += next {
		for span := 0.0; span <= 80; span++ {
			s := chartOver(t, chartTable(t, [][]any{{"Year", "Count"}, {from, 9}, {from + math.Floor(span/2), 14}, {from + span, 19}}), ChartSpec{Type: "scatter"})
			part, _ := chartXML(s, 1)
			code, step := written(t, part, "b")
			if span == 0 { // Excel starts the axis at zero: a step of 1 would write 2,000 years
				if code[0] != "0" || step != 0 {
					t.Fatalf("%v alone: written %s, in steps of %v", from, code[0], step)
				}
				continue
			}
			if code[0] != "0" || step < 1 || step != math.Trunc(step) || span/step > 6 || span >= 10 && span/step < 2 {
				t.Fatalf("%v to %v: written %s, in steps of %v", from, from+span, code[0], step)
			}
		}
	}
}

// Times within a day each have their place; days, months and years an axis of
// dates.
func TestHoursAreCategories(t *testing.T) {
	const day = 46083.0 // 2026-03-02
	for _, tt := range []struct {
		name   string
		code   string
		times  []float64
		date   bool
		format string
	}{
		{"hours", "yyyy-mm-dd hh:mm", []float64{day, day + 1./24, day + 2./24, day + 3./24}, false, "hh:mm"},
		{"hours over two days", "yyyy-mm-dd hh:mm", []float64{day, day + 0.5, day + 1, day + 1.5}, false, "d mmm hh:mm"},
		{"clock", "hh:mm", []float64{8. / 24, 10. / 24, 12. / 24}, false, "hh:mm"},
		{"days", "yyyy-mm-dd", []float64{day, day + 1, day + 2}, true, "d mmm"},
		{"a reading a day", "yyyy-mm-dd hh:mm", []float64{day + .3, day + 1.4, day + 2.3}, true, "d mmm"},
		{"months", "yyyy-mm-dd", []float64{day, day + 31, day + 61}, true, "mmm yy"},
	} {
		rows := [][]any{{"Time", "Load"}}
		for i, v := range tt.times {
			rows = append(rows, []any{v, 40 + i})
		}
		s := chartOver(t, chartTable(t, rows, tt.code), ChartSpec{Type: "line"})
		part, _ := chartXML(s, 1)
		if strings.Contains(part, "<c:dateAx>") != tt.date || !strings.Contains(part, `formatCode="`+tt.format+`"`) {
			t.Errorf("%s: an axis of dates %v, want %v, as %s (%s)", tt.name, !tt.date, tt.date, tt.format, s.CategoryFormat)
		}
	}
}

// Whatever its size and its names, a chart that is not refused has a plot, and
// no part of it a negative place or size.
func TestNoPlotIsNegative(t *testing.T) {
	t.Parallel()
	long := "A header as long as nobody should write one, but somebody did with all its conditions in it as well"
	place := regexp.MustCompile(`<c:([xywh]) val="([^"]*)"/>`)
	drawn, refused := 0, 0
	for _, kind := range []string{"column", "bar", "line", "area", "pie", "scatter", "stacked column", "stacked bar", "stacked area", "plan", "rate"} {
		for _, name := range []string{"Utfall", long} {
			head := []any{"Kund", name, "Budget"}
			row := func(k string, a, b any) []any { return []any{k, a, b} }
			if kind == "pie" || kind == "area" {
				head = head[:2]
				row = func(k string, a, _ any) []any { return []any{k, a} }
			}
			formats := []string{"", "", map[bool]string{true: "0%"}[kind == "rate"]}
			cat := func(k string) string {
				if name == long {
					return k + long
				}
				return k
			}
			rows := [][]any{head, row(cat("A"), 4100000, 0.3), row(cat("B"), 2300000, 0.4), row(cat("C"), 900000, 0.2)}
			if kind == "scatter" {
				for i := range rows[1:] {
					rows[i+1][0] = i
				}
			}
			// Size and title change only the chart. Read the same source table once.
			wb := chartTable(t, rows, formats...)
			for _, size := range [][2]uint{{640, 360}, {300, 600}, {400, 250}, {200, 150}, {200, 900}, {1200, 200}} {
				for _, title := range []string{"", "It grows", long} {
					s := ChartSpec{Type: strings.TrimPrefix(kind, "stacked "), Stacked: strings.HasPrefix(kind, "stacked"), Title: title, Width: size[0], Height: size[1]}
					switch kind {
					case "plan":
						s.Type, s.Against = "column", 2
					case "rate":
						s.Type, s.Rate = "column", 2
					}
					s = chartOver(t, wb, s)
					part, _ := chartXML(s, 1)
					if s.refused() != nil {
						refused++
					} else {
						drawn++
					}
					layouts := strings.Split(part, "<c:manualLayout>")
					for _, l := range layouts[1:] {
						l, _, _ = strings.Cut(l, "</c:manualLayout>")
						if !strings.Contains(l, "xMode") {
							continue // how far a label is moved
						}
						for _, g := range place.FindAllStringSubmatch(l, -1) {
							if v, _ := strconv.ParseFloat(g[2], 64); v < 0 || v > 1 || (g[1] == "w" || g[1] == "h") && v < 0.02 {
								t.Fatalf("%s %v, %.10s…, titled %.10s…: %s", kind, size, name, title, l)
							}
						}
					}
				}
			}
		}
	}
	if drawn < 200 || refused == 0 {
		t.Errorf("%d drawn, %d refused: the test tries nothing", drawn, refused)
	}
}

// A title of several lines in one size is one title, and goes whole; a smaller
// line under it has the unit, and stays.
func TestTitleOfSeveralLines(t *testing.T) {
	line := func(text, size string, bold bool) string {
		b := map[bool]string{true: "1", false: "0"}[bold]
		return `<a:p><a:pPr><a:defRPr sz="` + size + `" b="` + b + `"/></a:pPr><a:r><a:rPr sz="` + size + `" b="` + b + `"/><a:t>` + text + `</a:t></a:r></a:p>`
	}
	for _, tt := range []struct {
		name, second string
		stays        bool
	}{
		{"the same size, not bold", line("first half of 2026", "1400", false), false},
		{"no size", `<a:p><a:r><a:rPr b="0"/><a:t>first half</a:t></a:r></a:p>`, false},
		{"smaller", line("Revenue, $", "1050", false), true},
	} {
		el := []byte(`<c:title><c:tx><c:rich><a:bodyPr/>` + line("Sales", "1400", true) + tt.second + `</c:rich></c:tx></c:title>`)
		if at := lineUnder(el); at < len(el) != tt.stays {
			t.Errorf("%s: it ends at %d of %d", tt.name, at, len(el))
		}
	}
}
