package xlsx

import (
	"bytes"
	"errors"
	"fmt"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// Changing a chart in the house style, and bringing another into it. What is
// asked for changes the chart's spec, and the chart is drawn from that. A
// chart someone has given a look of their own since is changed as anyone's
// is (editChart), unless it is asked back into the style.

var drawingName = regexp.MustCompile(`(<(?:\w+:)?cNvPr\b[^>]*?\bname=")[^"]*(")`)

// setHouse changes a chart through its spec: done is false where it is to be
// changed as it stands.
func (p *pkg) setHouse(path string, data []byte, c houseChart, ed ChartEdit, dryRun bool) (done bool, res *ChartChange, err error) {
	ours := false
	if id := p.houseID(c.anchor, c.part); id > 0 {
		c.id, ours = id, true
	} else {
		ours = p.houseDrawn(c.part)
	}
	if !ours && !ed.House {
		if ed.ofHouse() {
			return false, nil, errors.New("--type, --subtitle, --focus and --against are for charts in the house style, which this one is not: add --house to draw it anew in it (its own look goes)")
		}
		return false, nil, nil
	}
	o, err := openCharts(data)
	if err != nil {
		return false, nil, err
	}
	if o.wb, err = ReadBytes(data); err != nil { // whole: it may draw any sheet
		return false, nil, err
	}
	wb := o.wb
	if ours && c.id == 0 { // it lost its number: it gets one again
		c.id = 1
		for _, h := range o.charts {
			c.id = max(c.id, h.id+1)
		}
	}
	res = &ChartChange{Before: data, Was: p.chart(c.part)}
	var s ChartSpec
	if ours {
		c.w, c.h = anchorSize(c.anchor)
		var raw []byte
		ok := false
		if s, raw, ok = o.spec(c); ok && !ed.House {
			drawn, _ := chartXML(s, c.id)
			ok = ChartLook([]byte(drawn)) == ChartLook(raw)
		}
		if !ok && !ed.House {
			if ed.ofHouse() {
				return false, nil, errors.New("this chart was given another look since it was drawn: add --house to draw it anew in the house style (that look goes)")
			}
			return false, nil, nil
		}
		ours = ok
	}
	if !ours {
		if s, err = p.specOf(c, data, wb); err != nil {
			return false, nil, err
		}
		s.dress(o.faceOf(s.Series[0].Values), o.minor, o.accent)
		for _, h := range o.charts {
			c.id = max(c.id, h.id+1)
		}
		c.id = max(c.id, 1)
	}
	if err := s.edit(wb, ed, res); err != nil {
		return false, nil, err
	}
	if err := s.Filled(wb); err != nil {
		// Cells that got another format since are not what a new title is about.
		if units, room := unitsApart(""), noRoom(""); !errors.As(err, &units) && !errors.As(err, &room) || ed.House || ed.Type != "" || ed.Against != "" || len(ed.Values)+len(ed.Add) > 0 {
			return false, nil, err
		}
	}
	part, focus := chartXML(s, c.id)
	parts := map[string][]byte{strings.ToLower(c.part): []byte(part)}
	if name := []byte(`"` + houseName(c.id, s.FocusGiven) + `"`); !bytes.Contains(c.anchor, name) {
		b, err := p.raw(c.drawing)
		if err != nil {
			return false, nil, err
		}
		at := bytes.LastIndex(b, c.anchor)
		first := true
		named := drawingName.ReplaceAllFunc(c.anchor, func(m []byte) []byte {
			if !first {
				return m
			}
			first = false
			return drawingName.ReplaceAll(m, []byte("${1}"+houseName(c.id, s.FocusGiven)+"${2}"))
		})
		parts[strings.ToLower(c.drawing)] = slices.Concat(b[:at], named, b[at+len(c.anchor):])
	}
	set := map[string]string{}
	focus.into(set, c.id)
	if res.After, err = p.repack(data, parts); err != nil {
		return false, nil, err
	}
	if res.After, err = nameCharts(res.After, set); err != nil {
		return false, nil, err
	}
	q, _, err := openPkg(res.After)
	if err != nil {
		return false, nil, err
	}
	res.Now = q.chart(c.part)
	res.Spec = &s
	return true, res, saveWhole(path, res.After, dryRun)
}

// faceOf is the font of a chart's first number, "" for the theme's.
func (o *openedCharts) faceOf(ref string) string {
	if o.minor == "" {
		o.minor, o.accent = o.p.themeLook()
	}
	f, err := excelize.OpenReader(bytes.NewReader(o.data))
	if err != nil {
		return ""
	}
	defer f.Close()
	sheet, r, _ := chartArea(ref)
	if id, err := f.GetCellStyle(sheet, grid.CellName(r.R1, r.C1)); err == nil {
		if st, err := CellStyle(f, id); err == nil && st.Font != nil {
			return st.Font.Family
		}
	}
	return ""
}

// specOf reads what a chart anyone made draws, to draw it in the house style.
func (p *pkg) specOf(c houseChart, data []byte, wb *grid.Workbook) (s ChartSpec, err error) {
	g := p.chart(c.part)
	kind := g.Type
	s = ChartSpec{Sheet: c.sheet, Anchor: c.cell, Title: g.Title}
	s.Width, s.Height = anchorSize(c.anchor)
	if s.Width == 0 {
		s.Width, s.Height = betweenCells(data, c)
	}
	switch kind {
	case "column", "bar", "line", "area", "pie", "scatter":
		s.Type = kind
	case "stacked column", "stacked bar", "stacked area":
		s.Type, s.Stacked = strings.TrimPrefix(kind, "stacked "), true
	case "doughnut":
		s.Type = "pie"
	case "column+line", "line+column":
		s.Type = "column"
	default:
		return s, fmt.Errorf("the house style has no %s chart: make one of its table with sheets chart add, and delete this one", kind)
	}
	for _, d := range g.Series {
		if d.Outline || isHelper(d.Values) {
			continue
		}
		sheet, r, ok := chartArea(d.Values)
		if !ok {
			return s, fmt.Errorf("the chart reads %s, not a plain range: make one of its table with sheets chart add", d.Values)
		}
		sr := SeriesSpec{Values: ChartRef(sheet, r)}
		head := headOver(sr.Values)
		sr.Text = typedName(d)
		if ns, nr, ok := chartArea(d.Name); ok {
			sr.Name, sr.Text = ChartRef(ns, nr), ""
		} else if c, ok := cellsOf(wb, head); ok && len(c) == 1 && (sr.Text == "" || strings.EqualFold(shownText(wb, c[0]), strings.TrimSpace(sr.Text))) {
			sr.Name, sr.Text = head, "" // the cell over it says the same, or it has no name
		}
		if s.Categories == "" && d.Categories != "" {
			if cs, cr, ok := chartArea(d.Categories); ok {
				s.Categories = ChartRef(cs, cr)
			}
		}
		s.Series = append(s.Series, sr)
	}
	if len(s.Series) == 0 {
		return s, errors.New("the chart draws no cells")
	}
	if s.Categories == "" {
		return s, errors.New("the chart has no cells for its categories: give them with --x")
	}
	s.CategoryName = beside(s.Categories, s.headed())
	defer func() { // two scales made one would flatten what stood on the other
		if b, e := p.raw(c.part); err == nil && e == nil && s.Rate == 0 {
			err = s.oneScale(wb, b)
		}
	}()
	if len(s.Series) == 2 && s.Type == "column" && !s.Stacked {
		a, b := isPercent(wb, s.Series[0].Values), isPercent(wb, s.Series[1].Values)
		if a != b {
			s.Rate = 2
			if a {
				slices.Reverse(s.Series)
			}
		}
	}
	return s, nil
}

// typedName is the name of a series that is typed into the chart, "" for none: as
// Excel has it, or as a text where a reference belongs, as excelize writes it.
func typedName(d grid.ChartSeries) string {
	if d.Fixed.Name != "" {
		return d.Fixed.Name
	}
	n := strings.TrimPrefix(strings.TrimSpace(d.Name), "=")
	if len(n) > 1 && n[0] == '"' && n[len(n)-1] == '"' {
		return spoken(n)
	}
	if strings.ContainsAny(n, "!#[") {
		return ""
	}
	return n
}

// oneScale refuses a chart with two value axes whose figures are too far apart
// for the one axis of the house.
func (s *ChartSpec) oneScale(wb *grid.Workbook, part []byte) error {
	var peaks []float64
	var names []string
	axes := map[string]int{}
	for _, g := range plotGroups(parseNode(part)) {
		k, ok := axes[g.scale]
		if !ok {
			k = len(peaks)
			axes[g.scale] = k
			peaks, names = append(peaks, 0), append(names, "")
		}
		for _, d := range g.ser {
			if isHelper(d.vals) {
				continue
			}
			cells, _ := cellsOf(wb, d.vals)
			data, _ := numbersOf(wb, cells)
			lo, hi := reachOf(data)
			if v := max(math.Abs(lo), math.Abs(hi)); !math.IsInf(v, 0) {
				peaks[k] = max(peaks[k], v)
			}
			if names[k] == "" {
				if c, ok := cellsOf(wb, d.name); ok && len(c) == 1 {
					names[k] = shownText(wb, c[0])
				}
			}
		}
	}
	if len(peaks) < 2 || max(peaks[0], peaks[1]) < 10*min(peaks[0], peaks[1]) {
		return nil
	}
	return fmt.Errorf("the chart has two value axes, and the house style one: beside %s, %s would not show. Is one a percentage of the other? Give its cells a percent format, and it gets a band of its own; else make a chart of each with sheets chart add", names[0], names[1])
}

// betweenCells is the size of a chart that says only which cells it spans.
func betweenCells(data []byte, c houseChart) (w, h uint) {
	nums := regexp.MustCompile(`(?s)<(?:\w+:)?(from|to)>.*?<(?:\w+:)?col>\s*(\d+).*?<(?:\w+:)?colOff>\s*(-?\d+).*?<(?:\w+:)?row>\s*(\d+).*?<(?:\w+:)?rowOff>\s*(-?\d+)`).FindAllSubmatch(c.anchor, -1)
	f, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil || len(nums) != 2 {
		return 640, 360
	}
	defer f.Close()
	n := func(i, k int) int { v, _ := strconv.Atoi(string(nums[i][k])); return v }
	wide, high := float64(n(1, 3)-n(0, 3))/9525, float64(n(1, 5)-n(0, 5))/9525
	for col := n(0, 2); col < n(1, 2); col++ {
		cw, _ := f.GetColWidth(c.sheet, grid.ColName(col+1))
		wide += cw*7 + 5
	}
	for row := n(0, 4); row < n(1, 4); row++ {
		rh, _ := f.GetRowHeight(c.sheet, row+1)
		high += rh * 96 / 72
	}
	return uint(max(wide, 200)), uint(max(high, 150))
}

// edit changes a spec as asked.
func (s *ChartSpec) edit(wb *grid.Workbook, ed ChartEdit, res *ChartChange) error {
	name := func(i int) string {
		return s.Series[i].called(wb)
	}
	seriesAt := func(want string) int {
		return slices.IndexFunc(s.Series, func(sr SeriesSpec) bool {
			return sr.Values == want || strings.EqualFold(name(slices.IndexFunc(s.Series, func(o SeriesSpec) bool { return o.Values == sr.Values })), strings.TrimSpace(want))
		})
	}
	names := func() string {
		var out []string
		for i := range s.Series {
			out = append(out, name(i))
		}
		return strings.Join(out, ", ")
	}
	// A series over other cells has its name where the others have theirs.
	of := func(ref string) SeriesSpec {
		sr := SeriesSpec{Values: ref}
		sheet, r, _ := chartArea(ref)
		if _, n, ok := chartArea(s.headed()); ok {
			if r.C1 == r.C2 {
				n = grid.Range{R1: n.R1, C1: r.C1, R2: n.R1, C2: r.C1}
			} else {
				n = grid.Range{R1: r.R1, C1: n.C1, R2: r.R1, C2: n.C1}
			}
			sr.Name = ChartRef(sheet, n)
		}
		return sr
	}
	onCell, _ := cellAt(s.Categories, s.FocusAt)
	if ed.First > 0 || ed.Last > 0 {
		if err := s.stretch(ed); err != nil {
			return err
		}
	}
	if ed.Categories != "" {
		s.Categories = ed.Categories
		s.CategoryName = beside(s.Categories, s.headed())
	}
	focus, against := "", ""
	switch {
	case s.Focus == FocusSeries:
		focus = s.Series[s.FocusSeries].Values
	case s.Focus == FocusCategory:
		focus = s.FocusText
	}
	if s.Against > 0 {
		against = s.Series[s.Against-1].Values
	}
	onCategory := s.Focus == FocusCategory
	// Who chose it: --focus, as the drawing's name tells, or as it is not what
	// the title speaks of.
	chosen := s.FocusGiven
	if named := s.titleFocus(s.Title); !chosen && focus != "" {
		was := s.FocusText
		if s.Focus == FocusSeries {
			was = s.Series[s.FocusSeries].Text
		}
		chosen = !strings.EqualFold(named, was)
	}
	if len(ed.Values) > 0 {
		var now []SeriesSpec
		for _, v := range ed.Values {
			now = append(now, of(v))
			// The same column, to another row, is what it was to the others.
			for _, was := range []*string{&focus, &against} {
				if sameStart(*was, v) {
					*was = v
				}
			}
		}
		s.Series = now
	}
	for _, d := range ed.Drop {
		i := seriesAt(d)
		if i < 0 {
			return fmt.Errorf("--drop %s: the chart draws no such series (it draws %s)", d, names())
		}
		if len(s.Series) == 1 {
			return errors.New("a chart draws at least one series: delete it with sheets chart delete")
		}
		s.Series = slices.Delete(slices.Clone(s.Series), i, i+1)
	}
	for _, v := range ed.Add {
		if seriesAt(v) >= 0 {
			return fmt.Errorf("--add %s: the chart draws it already", v)
		}
		s.Series = append(slices.Clone(s.Series), of(v))
	}
	changed := len(ed.Values)+len(ed.Drop)+len(ed.Add) > 0
	if ed.Type != "" {
		s.Stacked = strings.HasPrefix(ed.Type, "stacked ")
		s.Type = strings.TrimPrefix(ed.Type, "stacked ")
	}
	if ed.Title != "" {
		s.Title = ed.Title
	}
	if ed.Subtitle != "" {
		s.Subtitle = ed.Subtitle
	}
	if ed.Against != "" {
		against = ed.Against
		if strings.EqualFold(against, "none") {
			against = ""
		} else if seriesAt(against) < 0 {
			sr, err := s.columnNamed(wb, against)
			if err != nil {
				return fmt.Errorf("--against %s: %w", ed.Against, err)
			}
			s.Series = append(slices.Clone(s.Series), sr)
			against = sr.Values
		}
	}
	s.Against, s.Rate = 0, 0
	if i := seriesAt(against); against != "" && i >= 0 {
		if len(s.Series) != 2 {
			return fmt.Errorf("--against holds one series against another: this chart draws %s; leave the others out with --drop", names())
		}
		if s.Stacked || !slices.Contains([]string{"column", "bar", "line"}, s.Type) {
			return errors.New("--against is for columns, bars and lines")
		}
		if i == 0 {
			slices.Reverse(s.Series)
		}
		s.Against = 2
	} else if against != "" && changed {
		res.Notes = append(res.Notes, "what the values were held against is no longer drawn")
	}
	if len(s.Series) == 2 && s.Against == 0 && s.Type == "column" && !s.Stacked {
		if a, b := isPercent(wb, s.Series[0].Values), isPercent(wb, s.Series[1].Values); a != b {
			s.Rate = 2
			if a {
				slices.Reverse(s.Series)
			}
		}
	}
	was := s.FocusText
	if s.FocusGiven = chosen; ed.Focus != "" {
		focus, onCategory, s.FocusGiven = ed.Focus, false, true
		if strings.EqualFold(focus, "none") {
			focus = ""
		}
	} else if ed.Title != "" && !chosen {
		s.Focus = FocusNone
		if err := s.fill(wb); err != nil {
			return err
		}
		if focus, onCategory = s.titleFocus(ed.Title), false; focus != "" && !strings.EqualFold(focus, was) && s.Type != "line" {
			res.Notes = append(res.Notes, focus+" stands out now, as the title names it (--focus chooses another, or none)")
		}
	}
	s.Focus, s.FocusSeries, s.FocusText, s.FocusValue, s.placed = FocusNone, 0, "", "", false
	if onCategory && focus != "" { // by its cell: others may have its name
		if at := placeOf(s.Categories, onCell); at >= 0 && (len(s.Series) == 1 || s.Against > 0) && s.Type != "scatter" && s.Type != "area" {
			s.place(at)
			return nil
		}
	}
	if focus != "" {
		if err := s.FocusOn(wb, focus, onCategory); err != nil && ed.Focus != "" {
			return err
		} // else nothing stands out any more, which ChartsSaid says
	}
	return nil
}

// sameStart tells whether two references begin at the same cell and run the
// same way.
func sameStart(a, b string) bool {
	as, ar, ok1 := chartArea(a)
	bs, br, ok2 := chartArea(b)
	return ok1 && ok2 && strings.EqualFold(as, bs) && ar.R1 == br.R1 && ar.C1 == br.C1 && (ar.C2 == br.C2 || ar.R2 == br.R2)
}

// titleFocus is what a title has stand out: what it names among the columns
// drawn, where they are several, else among the categories.
func (s *ChartSpec) titleFocus(title string) string {
	var names []string
	for _, sr := range s.Series {
		names = append(names, sr.Text)
	}
	return TitleFocus(title, s.Type, s.Stacked, s.Against > 0, s.Rate > 0, names, s.CategoryText)
}

// TitleFocus is the same from its parts.
func TitleFocus(title, kind string, stacked, against, rate bool, names, cats []string) string {
	switch {
	case title == "" || kind == "scatter" || kind == "area" && !stacked:
		return ""
	case len(names) > 1 && !against:
		n := TitleNames(title, names)
		if rate && n == names[0] && TitleNames(title, names[1:]) != "" {
			return names[1] // "sales grow, but the margin falls"
		}
		return n
	}
	return TitleNames(title, cats)
}

// FocusOn makes a series, or a category, what the chart is about.
func (s *ChartSpec) FocusOn(wb *grid.Workbook, want string, category bool) error {
	want = strings.TrimSpace(want)
	var names []string
	for i, sr := range s.Series {
		text := sr.called(wb)
		names = append(names, text)
		if category || !strings.EqualFold(text, want) && sr.Values != want {
			continue
		}
		switch {
		case s.Against == i+1:
			return fmt.Errorf("--focus %s: it is what the values are held against, which stays quiet", want)
		case len(s.Series) > 1 && s.Against == 0:
			s.Focus, s.FocusSeries = FocusSeries, i
			return nil
		}
	}
	cells, _ := cellsOf(wb, s.Categories)
	var cats []string
	n := 0
	for _, c := range cells {
		t := shownText(wb, c)
		cats = append(cats, t)
		if t != "" && strings.EqualFold(t, want) {
			n++
		}
	}
	// Several at once: only one can, and it is said so.
	var several []string
	for _, w := range regexp.MustCompile(`\s*[,;]\s*|\s+(?:and|och|og|und|&|\+)\s+`).Split(want, -1) {
		if slices.ContainsFunc(slices.Concat(names, cats), func(o string) bool { return w != "" && strings.EqualFold(o, w) }) {
			several = append(several, w)
		}
	}
	if n == 0 && len(several) > 1 {
		return fmt.Errorf("--focus %s: only one can stand out in a chart; choose one of them (%s), and let the title name the others", want, strings.Join(several, ", "))
	}
	list := strings.Join(cats[:min(len(cats), 8)], ", ")
	if len(cats) > 8 {
		list += ", …"
	}
	switch {
	case n == 0 && len(s.Series) == 1 && strings.EqualFold(names[0], want):
		return fmt.Errorf("--focus %s: it is the only column drawn; name one of the categories (%s), or draw more columns with --y", want, list)
	case n == 0:
		return fmt.Errorf("--focus %s: neither a column drawn (%s) nor a category (%s)", want, strings.Join(names, ", "), list)
	case n > 1:
		return fmt.Errorf("--focus %s: several rows are named so; sum them first (sheets query)", want)
	case len(s.Series) > 1 && s.Against == 0:
		return fmt.Errorf("--focus %s is one of the categories, which stands out where one column is drawn: pick it with --y", want)
	case s.Type == "scatter" || s.Type == "area":
		return fmt.Errorf("--focus %s: a point does not stand out in %s chart; use columns, bars or a line", want, map[string]string{"scatter": "a scatter", "area": "an area"}[s.Type])
	}
	s.Focus, s.FocusText, s.placed = FocusCategory, want, false
	return nil
}

// columnNamed finds a column of the chart's table by its header.
func (s *ChartSpec) columnNamed(wb *grid.Workbook, want string) (SeriesSpec, error) {
	sheet, n, ok := chartArea(s.headed())
	_, v, ok2 := chartArea(s.Series[0].Values)
	sh := wb.Sheet(sheet)
	if ok && ok2 && sh != nil && v.C1 == v.C2 {
		for c := 1; c <= sh.Used().C2; c++ {
			if strings.EqualFold(shownText(wb, wb.Value(sh, n.R1, c)), strings.TrimSpace(want)) {
				return SeriesSpec{Name: ChartRef(sheet, grid.Range{R1: n.R1, C1: c, R2: n.R1, C2: c}), Values: ChartRef(sheet, grid.Range{R1: v.R1, C1: c, R2: v.R2, C2: c})}, nil
			}
		}
	}
	return SeriesSpec{}, errors.New("no column beside the chart's is called that")
}

// stretch gives the ranges another first or last line.
func (s *ChartSpec) stretch(ed ChartEdit) error {
	_, r, _ := chartArea(s.Series[0].Values)
	first, last := r.R1, r.R2
	if ed.Cols {
		first, last = r.C1, r.C2
	}
	from, to := first, last
	if ed.First > 0 {
		from = ed.First
	}
	if ed.Last > 0 {
		to = ed.Last
	}
	if ed.Cols != (r.R1 == r.R2 && r.C2 > r.C1) && first != last {
		return fmt.Errorf("the chart's ranges do not lie along %s", map[bool]string{true: "columns", false: "rows"}[ed.Cols])
	}
	if from > to {
		return fmt.Errorf("the chart's data runs from %d to %d: it cannot end before it begins", first, last)
	}
	move := func(ref string) string {
		sheet, r, ok := chartArea(ref)
		if !ok {
			return ref
		}
		if ed.Cols {
			r.C1, r.C2 = from, to
		} else {
			r.R1, r.R2 = from, to
		}
		return ChartRef(sheet, r)
	}
	s.Series = slices.Clone(s.Series)
	for i := range s.Series {
		s.Series[i].Values = move(s.Series[i].Values)
	}
	s.Categories = move(s.Categories)
	return nil
}
