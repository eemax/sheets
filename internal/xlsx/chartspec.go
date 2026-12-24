package xlsx

import (
	"cmp"
	"fmt"
	"math"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// ChartSpec describes a chart: which cells it draws, and what it is about.
// References are sheet-qualified absolute ranges ('Sales'!$B$2:$B$9).
// Everything else a chart shows is worked out from the cells (fill).
type ChartSpec struct {
	Sheet         string // sheet the chart is placed on
	Anchor        string // its top-left cell
	Type          string // column, bar, line, area, pie, scatter
	Stacked       bool
	Title         string // as asked for; "" for the columns' names
	Subtitle      string // "" for what is measured
	Width, Height uint   // pixels
	Categories    string
	CategoryName  string // the cell with the categories' name
	Series        []SeriesSpec

	// Focus is what the chart is about, which stands out; the rest is quiet.
	Focus       int // FocusNone, FocusSeries, FocusCategory
	FocusSeries int
	FocusText   string // the category, as its cell shows it
	// FocusGiven tells that --focus chose it (or that nothing stands out), and
	// not the title: another title leaves it.
	FocusGiven bool
	// Against is the series the other is held against (a plan), and Rate a
	// percentage on a scale of its own: by their number from 1, 0 for none.
	// Rate is always the second of two.
	Against, Rate int

	Font      string // the chart's font, as the file names it; "" for the theme's
	Face      string // the font that is
	Accent    string // a colour of the theme, for a workbook with its own; "" for the house's
	AccentHex string // that colour now
	Legend    bool   // set while drawing

	// Worked out by fill.
	Points         int
	CategoryText   []string
	CategoryData   []float64 // of dates and numbers; nil for text
	CategoryFormat string    // number format of the category axis (dates, scatter x)
	TimeUnit       string    // days, months or years: the categories are dates, that far apart
	FocusAt        int       // the category's place, now
	placed         bool      // FocusAt is known: not to be looked for by its name
	twins          bool      // it was lost among others of its name
	figure1        string    // of a category whose name others have: its figure, as the hidden name has it
	point          int       // the point with the colour, as read from a chart; -1 for none
	lost           string    // what stood out, where the cells have it no more; untold where nothing tells
	unnamed        bool      // it reads a hidden name that is not there
	byDate         bool      // the axis is one of dates (see inOrder)
	FocusValue     string    // the category, as a formula has it
	head, sub      string    // the title and the line under it
	symbol         string    // the values' unit, as their cells write it
	percent        bool
	decimals       int     // how many the cells hold (of a percentage, as a fraction)
	rateDecimals   int     // the same, of the percentage of a pair
	div            float64 // the figures are in ones, thousands, millions: 1, 1e3, 1e6, 1e9
	pre, post      string  // written before and after each figure
	lang           *chartWords
	unitless       bool   // nothing says what the figures count
	units          []Unit // of each series
	xStep          bool   // the axis along the bottom of a scatter plot has a step of ours
	doubt          string // why the figures are not scaled as words say
}

// What a chart is about.
const (
	FocusNone = iota
	FocusSeries
	FocusCategory
)

// SeriesSpec is one series: its name (a header cell) and values.
type SeriesSpec struct {
	Name, Values string
	Text         string    // the name
	Data         []float64 // the values; NaN where a cell holds no number
}

// cellsOf gives the cells of a chart's reference, in order.
func cellsOf(wb *grid.Workbook, ref string) (cells []*grid.Cell, ok bool) {
	sheet, r, ok := chartArea(ref)
	s := wb.Sheet(sheet)
	if !ok || s == nil || r.Rows() > 1 && r.Cols() > 1 {
		return nil, false
	}
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			cells = append(cells, wb.Value(s, row, col))
		}
	}
	return cells, true
}

func shownText(wb *grid.Workbook, c *grid.Cell) string {
	if c == nil {
		return ""
	}
	return strings.TrimSpace(grid.Display(c, wb.FormatOf(c), wb.Date1904))
}

// numbersOf reads numbers, and the format most of the first of them has.
func numbersOf(wb *grid.Workbook, cells []*grid.Cell) (data []float64, format grid.Format) {
	seen := false
	for _, c := range cells {
		if c == nil || c.Kind != grid.Number {
			data = append(data, math.NaN())
			continue
		}
		if f := wb.FormatOf(c); !seen || format.Kind == grid.General && f.Kind != grid.General {
			format, seen = f, true
		}
		data = append(data, c.Num)
	}
	return data, format
}

// fill reads what the chart draws, and works out its words, its unit and
// where what it is about stands. A focus no row has any more is dropped.
func (s *ChartSpec) fill(wb *grid.Workbook) error {
	x := ""
	if c, ok := cellsOf(wb, s.CategoryName); ok && len(c) == 1 {
		x = shownText(wb, c[0])
	}
	cats, ok := cellsOf(wb, s.Categories)
	if !ok && s.Categories != "" {
		return fmt.Errorf("%s is not one row or column of cells", s.Categories)
	}
	s.CategoryText, s.CategoryData, s.CategoryFormat, s.TimeUnit = nil, nil, "", ""
	numbers := 0
	for _, c := range cats {
		s.CategoryText = append(s.CategoryText, shownText(wb, c))
		if c != nil && c.Kind == grid.Number {
			numbers++
		}
	}
	data, cf := numbersOf(wb, cats)
	if cf.Kind.IsTemporal() && numbers > 0 && numbers*2 >= len(cats) {
		s.CategoryData = data
		if s.TimeUnit, s.CategoryFormat = dateSpan(data); s.Type != "scatter" && s.TimeUnit != "" {
			// Excel's axis of dates knows no time of day: below one, each
			// point has its place.
			if f := clockSpan(data); f != "" {
				s.TimeUnit, s.CategoryFormat = "", f
			}
		}
	} else if s.Type == "scatter" {
		s.CategoryData = data
	}

	texts := []string{s.Title, s.Subtitle, x}
	s.Points = len(cats)
	var formats []grid.Format
	for i := range s.Series {
		sr := &s.Series[i]
		cells, ok := cellsOf(wb, sr.Values)
		if !ok {
			return fmt.Errorf("%s is not one row or column of cells", sr.Values)
		}
		var f grid.Format
		sr.Data, f = numbersOf(wb, cells)
		formats = append(formats, amountFormat(wb, sr.Values, f))
		if c, ok := cellsOf(wb, sr.Name); ok && len(c) == 1 {
			sr.Text = shownText(wb, c[0])
		}
		texts = append(texts, sr.Text)
		s.Points = max(s.Points, len(sr.Data))
	}
	for len(s.CategoryText) < s.Points {
		s.CategoryText = append(s.CategoryText, "")
	}
	for i := range s.Series {
		for len(s.Series[i].Data) < s.Points {
			s.Series[i].Data = append(s.Series[i].Data, math.NaN())
		}
	}
	if len(s.Series) == 0 {
		return nil
	}

	if s.Focus == FocusCategory {
		if s.placed && s.FocusAt < len(cats) && s.CategoryText[s.FocusAt] != "" {
			s.FocusText = s.CategoryText[s.FocusAt]
		} else {
			s.placed, s.FocusAt = false, s.named(s.FocusText)
		}
		if s.FocusAt < 0 {
			s.Focus, s.FocusText, s.lost = FocusNone, "", s.FocusText
			s.twins = s.FocusAt == -2
		} else if c := cats[s.FocusAt]; c.Kind == grid.Number {
			s.FocusValue = strconv.FormatFloat(c.Num, 'g', -1, 64)
		} else {
			s.FocusValue = `"` + strings.ReplaceAll(c.Text, `"`, `""`) + `"`
		}
	}
	if s.Focus != FocusCategory {
		s.FocusAt, s.FocusValue, s.placed = 0, "", false
	}

	// The unit, and how the figures are counted: said once, where the words
	// for it are known; on the figures where they are not.
	s.lang = chartLanguage(s.CategoryText, texts...)
	s.units = nil
	for i, f := range formats {
		s.units = append(s.units, unitOf(f, s.Series[i].Text))
	}
	measured := s.Series
	if s.Rate > 0 {
		s.rateDecimals = decimalsOf(s.Series[1:])
		measured = s.Series[:1]
	}
	s.decimals = decimalsOf(measured)
	peak := 0.0
	headers := s.Title
	for _, sr := range measured {
		headers += " | " + sr.Text
		for _, v := range sr.Data {
			if isNum(v) {
				peak = max(peak, math.Abs(v))
			}
		}
	}
	if s.Stacked {
		for k := range s.Points {
			sum := 0.0
			for _, sr := range measured {
				if isNum(sr.Data[k]) {
					sum += max(sr.Data[k], 0)
				}
			}
			peak = max(peak, sum)
		}
	}
	counted := s.measure(s.units[:len(measured)], peak)
	lead := s.units[0]
	s.unitless = !lead.Percent && !lead.Money && lead.Scale == 0 && !unitSaid.MatchString(headers) && s.Subtitle == ""

	if s.Type == "pie" { // its figures are shares, whatever the cells are counted in
		counted, s.unitless, s.doubt = "%", false, ""
		if s.lang != nil {
			counted = s.lang.share
		}
	}

	// The title says the point; the line under it, what is measured.
	names := make([]string, len(s.Series))
	for i, sr := range s.Series {
		names[i] = sr.Text
	}
	if s.head = s.Title; s.head == "" {
		switch {
		case s.Against > 0 && len(names) == 2:
			s.head = s.lang.held(names[0], names[1])
		case s.Type == "scatter":
			s.head = s.lang.held(s.lang.joined(names), x)
		default:
			s.head = s.lang.joined(names)
		}
		if s.Type != "pie" && s.Type != "scatter" && x != "" {
			s.head = s.lang.per(s.head, x)
		}
	}
	s.sub = s.Subtitle
	said := func(t string) bool { return t != "" && strings.Contains(strings.ToLower(s.head), strings.ToLower(t)) }
	switch {
	case s.sub != "" && s.Type == "pie":
	case s.sub != "":
		if counted != "" && !strings.Contains(s.sub, counted) {
			s.sub += ", " + counted
		}
	case s.Rate > 0:
		s.sub = names[0]
		if counted != "" {
			s.sub += ", " + counted
		}
		s.sub += " · " + names[1] + ", %"
	case s.Type == "pie" && len(names) == 1 && s.lang != nil && s.lang.isShare(names[0]) != "":
		s.sub = s.lang.isShare(names[0])
	case len(names) == 1 && s.Type != "scatter" && !said(names[0]):
		s.sub = names[0]
		if counted != "" {
			s.sub += ", " + counted
		}
	case s.Type == "pie":
		r := []rune(counted)
		s.sub = strings.ToUpper(string(r[:1])) + string(r[1:])
	case counted != "" && (s.Title != "" || !strings.Contains(s.head, counted)): // a title someone wrote does not state it
		s.sub = s.lang.alone(counted, s.symbol)
	}
	if s.Type == "scatter" {
		s.xStep = !cf.Kind.IsTemporal()
		if s.xStep {
			s.CategoryFormat = axisFormat(data, cf)
		}
	}
	return nil
}

// named is the place of the one category of a name: -1 for none, -2 for
// several, of which none is the one.
func (s *ChartSpec) named(name string) int {
	at := -1
	for i, t := range s.CategoryText {
		if t != "" && strings.EqualFold(t, name) {
			if at >= 0 {
				return -2
			}
			at = i
		}
	}
	return at
}

// yearFormat writes years: 2024, not 2,024.
const yearFormat = "0"

// axisFormat is how the numbers along the bottom of a scatter plot are
// written: their name stands beside them, and they are not counted in anything.
func axisFormat(data []float64, f grid.Format) string {
	lo, hi := math.Inf(1), math.Inf(-1)
	years := f.Kind != grid.Percent && !strings.Contains(f.Code, ",")
	for _, v := range data {
		if isNum(v) {
			lo, hi = min(lo, v), max(hi, v)
			years = years && v == math.Trunc(v) && v >= 1900 && v <= 2100
		}
	}
	if years || lo > hi {
		return yearFormat
	}
	d := &draw{}
	d.spec.div, d.spec.percent = 1, f.Kind == grid.Percent
	d.scale(lo, hi, false)
	return strings.Split(d.axisFormat, ";")[0]
}

// clockSpan is how the points of a chart in time are written where several
// fall on one day, "" where none do.
func clockSpan(days []float64) string {
	seen, several, one := map[float64]bool{}, false, true
	first := math.NaN()
	for _, v := range days {
		if !isNum(v) {
			continue
		}
		if v != math.Trunc(v) {
			several = true
		}
		if day := math.Floor(v); math.IsNaN(first) {
			first = day
		} else {
			one = one && day == first
		}
		seen[math.Floor(v)] = true
	}
	n := 0
	for _, v := range days {
		if isNum(v) {
			n++
		}
	}
	switch {
	case !several || len(seen) == n && first >= 1:
		return ""
	case one:
		return "hh:mm"
	}
	return "d mmm hh:mm"
}

func decimalsOf(ss []SeriesSpec) int {
	n := 0
	for _, sr := range ss {
		for _, v := range sr.Data {
			for isNum(v) && n < 4 {
				if k := v * math.Pow(10, float64(n)); math.Abs(k-math.Round(k)) < 1e-6 {
					break
				}
				n++
			}
		}
	}
	return n
}

// dateSpan is how far apart dates are, and how an axis writes them. Excel
// writes the months in its own language.
func dateSpan(days []float64) (unit, format string) {
	least, last := math.Inf(1), math.NaN()
	from, to := math.Inf(1), math.Inf(-1)
	for _, v := range days {
		if math.IsNaN(v) {
			continue
		}
		from, to = min(from, v), max(to, v)
		if gap := math.Abs(v - last); gap > 0 {
			least = min(least, gap)
		}
		last = v
	}
	switch {
	case least >= 360 && !math.IsInf(least, 1):
		return "years", "yyyy"
	case least >= 28:
		return "months", "mmm yy"
	case to-from > 300: // the same day comes round again
		return "days", "mmm yy"
	}
	return "days", "d mmm"
}

// officeAccents are the first accent colours of the themes Excel comes with.
var officeAccents = []string{"4472C4", "5B9BD5", "4F81BD", "156082", "0F9ED5"}

// dress gives a chart its font, by the theme's name for it where that is what
// it is, and the colour of a workbook's own theme.
func (s *ChartSpec) dress(face, minor, accent string) {
	s.Face, s.Font = face, face
	if face == "" || strings.EqualFold(face, minor) {
		s.Face, s.Font = minor, "+mn-lt"
	}
	accent = strings.ToUpper(accent)
	if accent != "" && !slices.Contains(officeAccents, accent) && darker(accent) == accent {
		s.Accent, s.AccentHex = `<a:schemeClr val="accent1"/>`, accent
	}
}

// Unitless tells that no cell, header or subtitle says what the figures count.
func (s *ChartSpec) Unitless() bool { return s.unitless }

// Heading is the title drawn, and the line under it.
func (s *ChartSpec) Heading() (title, under string) { return s.head, s.sub }

// Filled works out from the cells what the chart will show.
func (s *ChartSpec) Filled(wb *grid.Workbook) error {
	if err := s.fill(wb); err != nil {
		return err
	}
	return s.refused()
}

// inOrder is a filled spec with its points as Excel counts them where the
// axis is one of dates: by date, whichever order the rows are in, and those
// without a date last, where no line reaches them. The label of point 11 is
// the twelfth by date. Lines and areas have such an axis, and columns where
// the rows are not in order (the newest first): time runs to the right.
func (s ChartSpec) inOrder() ChartSpec {
	line := s.Type == "line" || s.Type == "area"
	s.byDate = s.TimeUnit != "" && line
	order := s.order()
	if order == nil {
		return s
	}
	s.byDate = true
	series := slices.Clone(s.Series)
	for k := range series {
		data := make([]float64, len(order))
		for to, from := range order {
			data[to] = math.NaN()
			if from < len(series[k].Data) && !math.IsInf(s.date(from), 1) {
				data[to] = series[k].Data[from]
			}
		}
		series[k].Data = data
	}
	text, days := make([]string, len(order)), make([]float64, len(order))
	for to, from := range order {
		days[to] = math.NaN()
		if from < len(s.CategoryText) {
			text[to] = s.CategoryText[from]
		}
		if from < len(s.CategoryData) {
			days[to] = s.CategoryData[from]
		}
	}
	if s.Focus == FocusCategory {
		s.FocusAt = max(slices.Index(order, s.FocusAt), 0)
	}
	s.Series, s.CategoryText, s.CategoryData = series, text, days
	return s
}

// date is when a row of a chart is, past all where it has none.
func (s *ChartSpec) date(row int) float64 {
	if row < len(s.CategoryData) && isNum(s.CategoryData[row]) {
		return s.CategoryData[row]
	}
	return math.Inf(1)
}

// order is the row of each point of a filled spec, nil where they are the same.
func (s *ChartSpec) order() []int {
	line := s.Type == "line" || s.Type == "area"
	if s.TimeUnit == "" || !line && (s.Type != "column" || s.TimeUnit != "months" && s.TimeUnit != "years") {
		return nil
	}
	order := make([]int, s.Points)
	for i := range order {
		order[i] = i
	}
	slices.SortStableFunc(order, func(a, b int) int { return cmp.Compare(s.date(a), s.date(b)) })
	if slices.IsSorted(order) && (s.Points == 0 || !math.IsInf(s.date(s.Points-1), 1)) {
		return nil
	}
	return order
}
