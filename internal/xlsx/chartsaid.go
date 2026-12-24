package xlsx

import (
	"cmp"
	"fmt"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"unicode"

	"github.com/eemax/sheets/internal/grid"
)

// What a title says is the one thing of a chart that cannot follow its data:
// it is somebody's words. After an edit, what they no longer agree with is
// said: a name the title has that is another now, or gone; the one that stood
// out for being the largest and is no more; and always that the figures under
// it are others.

// TitleNames finds the one of names a title speaks of: "E-handeln gick om
// butik" is about E-handeln, which it names first. Of two in a row ("Norge och
// Finland") it is about neither alone.
func TitleNames(title string, names []string) string {
	split := func(s string) []string {
		return strings.FieldsFunc(strings.ToLower(s), func(r rune) bool { return !unicode.IsLetter(r) && !unicode.IsDigit(r) && r != '-' })
	}
	type named struct {
		name     string
		from, to int
	}
	words := split(title)
	var found []named
	for _, n := range names {
		want := split(n)
		if len([]rune(n)) < 3 || len(want) == 0 || slices.ContainsFunc(found, func(f named) bool { return f.name == n }) {
			continue
		}
		for i := 0; i+len(want) <= len(words); i++ {
			if !slices.Equal(words[i:i+len(want)-1], want[:len(want)-1]) {
				continue
			}
			// The last may have an ending: Sverige, Sveriges; butik, butiken.
			w, last := words[i+len(want)-1], want[len(want)-1]
			if rest, ok := strings.CutPrefix(w, last); ok && len([]rune(rest)) <= 3 && (rest == "" || len([]rune(last)) >= 4) {
				found = append(found, named{n, i, i + len(want)})
				break
			}
		}
	}
	if len(found) == 0 {
		return ""
	}
	slices.SortStableFunc(found, func(a, b named) int { return cmp.Or(a.from-b.from, b.to-a.to) })
	first := found[0]
	for _, f := range found[1:] {
		if f.from < first.to { // Norge in Norge Syd
			continue
		}
		if !slices.ContainsFunc(words[first.to:f.from], func(w string) bool { return !slices.Contains(ands, w) }) {
			return ""
		}
		break
	}
	return first.name
}

// ands join two things a title is about: English, Swedish, Danish, Norwegian,
// German, French, Dutch, Spanish, Finnish.
var ands = []string{"and", "or", "vs", "versus", "och", "samt", "eller", "mot", "og", "und", "oder", "gegen", "et", "ou", "en", "y", "ja"}

// namesAll lists the names a title speaks of, one or several.
func namesAll(title string, names []string) (out []string) {
	for _, n := range names {
		if n != "" && !slices.Contains(out, n) && TitleNames(title, []string{n}) != "" {
			out = append(out, n)
		}
	}
	return out
}

var (
	titleNumber = regexp.MustCompile(`\d[\d.,\x{a0} ]*`)
	titleTime   = regexp.MustCompile(`(?i)\b(?:[qkvw]\s?\d{1,2}|(?:19|20)\d\d(?:[-/]\d{1,2})?)\b`)
)

// TitleNumber tells whether a title states a figure: a number that is no year,
// quarter or week.
func TitleNumber(title string) bool {
	return titleNumber.MatchString(titleTime.ReplaceAllString(title, ""))
}

// ChartsSaid compares the charts in the house style of two files, and says in
// one line for each what its title or its look may say no more. went says where
// the edit put the rows.
func (f *Findings) ChartsSaid(before, after []byte, went []Went) error {
	trail := trailOf(went)
	if before == nil || after == nil {
		return nil
	}
	now, err := openCharts(after)
	if err != nil || len(now.charts) == 0 {
		return err
	}
	was, err := openCharts(before)
	if err != nil {
		return err
	}
	f.unfit(now)
	for _, c := range now.charts {
		i := slices.IndexFunc(was.charts, func(o houseChart) bool { return o.id == c.id && (c.id > 0 || strings.EqualFold(o.part, c.part)) })
		b, _, ok := now.spec(c)
		if !ok {
			continue
		}
		var a *ChartSpec
		if i >= 0 {
			if o, _, ok := was.spec(was.charts[i]); ok {
				a = &o
			}
		} else {
			a = b.copiedFrom(was)
		}
		if a == nil || a.lost == "" && sameChart(*a, b) {
			continue
		}
		l, ch := b.saidOf(a, c.at(), i < 0, trail)
		f.Left, f.Check = append(f.Left, l...), append(f.Check, ch...)
	}
	return nil
}

// copiedFrom is the chart one put in by this edit was copied from, nil for none.
func (s *ChartSpec) copiedFrom(was *openedCharts) *ChartSpec {
	for _, c := range was.charts {
		o, _, ok := was.spec(c)
		if !ok || o.head != s.head || o.Type != s.Type || len(o.Series) != len(s.Series) {
			continue
		}
		if slices.EqualFunc(o.Series, s.Series, func(a, b SeriesSpec) bool { return a.Text == b.Text }) && slices.Equal(slices.Sorted(slices.Values(o.CategoryText)), slices.Sorted(slices.Values(s.CategoryText))) {
			return &o
		}
	}
	return nil
}

// unfit moves out of what is left to finish the charts in the house style that
// would mislead with the cells they lack: a seventh slice, a loss in a pie.
func (f *Findings) unfit(now *openedCharts) {
	f.Left = slices.DeleteFunc(f.Left, func(u Unfinished) bool {
		cmd := u.Commands[0]
		if len(u.Commands) != 1 || len(cmd) < 6 || cmd[0] != "chart" {
			return false
		}
		i := slices.IndexFunc(now.charts, func(c houseChart) bool { return c.at() == cmd[3] })
		if i < 0 {
			return false
		}
		var ed ChartEdit
		for k := 4; k+1 < len(cmd); k += 2 {
			switch cmd[k] {
			case "--through", "--from":
				line, err := strconv.Atoi(cmd[k+1])
				if err != nil {
					line, _ = grid.ColIndex(cmd[k+1])
					ed.Cols = true
				}
				if cmd[k] == "--from" {
					ed.First = line
				} else {
					ed.Last = line
				}
			case "--y":
				ed.Values = append(ed.Values, strings.ReplaceAll(strings.Trim(cmd[k+1], `"`), `""`, `"`))
			default:
				return false
			}
		}
		s, _, ok := now.spec(now.charts[i])
		wb, err := ReadBytes(now.data) // whole: the cells it lacks may be further down
		if !ok || err != nil {
			return false
		}
		if err = s.edit(wb, ed, &ChartChange{}); err == nil {
			err = s.Filled(wb)
		}
		if err != nil {
			f.Check = append(f.Check, u.What+", which would mislead with it: "+err.Error())
		}
		return err != nil
	})
}

// saidOf is what of a chart its title or its look says no more, after an edit
// that found it as old: one line, whatever there is of it. Whether a title
// somebody wrote still holds is not for sheets to tell: that the figures under
// it are others is, and what they were.
func (s *ChartSpec) saidOf(old *ChartSpec, at string, copied bool, trail Trail) (left []Unfinished, check []string) {
	texts := func(c *ChartSpec) (series, cats []string) {
		for _, sr := range c.Series {
			series = append(series, sr.Text)
		}
		return series, c.CategoryText
	}
	has := func(l []string, n string) bool {
		return slices.ContainsFunc(l, func(o string) bool { return strings.EqualFold(o, n) })
	}
	wasS, wasC := texts(old)
	nowS, nowC := texts(s)
	from, series := matchRows(old, s, trail), sameSeries(old, s, trail)
	var facts, ways []string
	say := func(way, format string, a ...any) {
		facts = append(facts, fmt.Sprintf(format, a...))
		if way != "" && !slices.Contains(ways, way) {
			ways = append(ways, way)
		}
	}
	const newTitle, newFocus = "--title gives it another", "--focus says what stands out"
	told := map[string]bool{}
	kept := s.Title != "" && s.Title == old.Title // the title is as it was given
	title := s.Title
	// A name corrected in the title's own form can be put in for the old one;
	// all of them at once, as one title.
	var gone, come []string
	// is gives what the i-th of a list is called now, "" for nothing.
	name := func(list []string, now func(i int) string) {
		for _, n := range namesAll(old.Title, list) {
			if has(nowS, n) || has(nowC, n) {
				continue
			}
			is := now(slices.Index(list, n))
			told[strings.ToLower(n)] = true
			if is == "" || TitleNames(s.Title, []string{is}) != "" {
				say(newTitle, "it draws %s no more", n)
				continue
			}
			if put, ok := putName(title, n, is); ok {
				title, gone, come = put, append(gone, n), append(come, is)
				continue
			}
			say(newTitle, "%s is now called %s", n, is)
		}
	}
	if kept {
		name(wasS, func(i int) string {
			if k := slices.Index(series, i); k >= 0 {
				return nowS[k]
			}
			return ""
		})
		name(wasC, func(i int) string {
			if k := slices.Index(from, i); k >= 0 {
				return nowC[k]
			}
			return ""
		})
	}
	// What stood out.
	lead := func(c *ChartSpec) string {
		switch {
		case c.Rate > 0 && c.Focus != FocusSeries:
			return c.Series[1].Text
		case c.Focus == FocusSeries:
			return c.Series[c.FocusSeries].Text
		case c.Focus == FocusCategory:
			return c.FocusText
		}
		return ""
	}
	was, is := lead(old), lead(s)
	switch {
	case old.lost == untold && s.Focus == FocusNone:
		say(newFocus, "what stood out in it could not be told any more when it was opened: nothing does now")
	case old.lost != "" && old.twins:
		say(newFocus, "several rows are named %s, and which stood out could not be told any more when it was opened: nothing does now", old.lost)
	case old.lost != "" && old.lost != untold: // typed over in Excel
		say(newFocus, "%s, which stood out, was not in it any more when it was opened: nothing does now", old.lost)
	case is == "" && old.Focus == FocusCategory && twins(old, s, from, old.FocusAt):
		say("", "several rows are named %s now, and nothing tells which of them stood out: nothing does now", was)
	case copied && was != "" && is == "":
		say(newFocus, "%s stood out in the chart it was copied from: nothing does now", was)
	case was != "" && s.Rate > 0 && old.Rate == 0 && s.Focus != FocusSeries && !strings.EqualFold(was, is):
		say(newTitle, "%s stood out: %s does now", was, is)
	case was != "" && (is == "" || s.Focus == FocusCategory && !has(nowC, is)):
		switch {
		case is == "" && told[strings.ToLower(was)]:
			say("", "nothing stands out now")
		case is == "" && (has(nowS, was) || has(nowC, was)):
			say(newFocus, "%s stood out: nothing does now", was)
		case !has(nowS, was) && !has(nowC, was) && !told[strings.ToLower(was)]:
			say(newFocus, "%s, which stood out, is not in it any more: nothing does now", was)
		}
	case was != "" && old.Focus == s.Focus && kept && (strings.EqualFold(was, is) || !has(nowS, was) && !has(nowC, was)):
		then, today := old.leads(), s.leads()
		for i, how := range []string{"the largest", "the lowest", "the highest at the end"} {
			if then[i] != "" && then[i] == was && today[i] != "" && today[i] != is {
				say("", "%s stands out and is no longer %s: %s is", is, how, today[i])
			}
		}
	}
	if kept {
		for _, t := range s.turned(old, from, series) {
			say("", "%s", t)
		}
		if d := s.differs(old, from, series); d != "" {
			facts = append([]string{d}, facts...)
		}
	}
	for i, sr := range s.Series {
		if series[i] < 0 || len(sr.words) <= len(old.Series[series[i]].words) {
			continue
		}
		if at, ok := cellAt(sr.Values, sr.words[len(sr.words)-1]); ok {
			more := ""
			if n := len(sr.words) - 1; n > 0 {
				more = fmt.Sprintf(" (and %d more)", n)
			}
			say("", "%s%s holds text now, which Excel draws as 0", grid.FormatRef(at.sheet, grid.Range{R1: at.row, C1: at.col, R2: at.row, C2: at.col}), more)
		}
	}
	if err := s.refused(); err != nil && old.refused() == nil {
		say("", "it would mislead now: %s", err)
	}
	chart := "the chart at " + at
	if len(gone) > 0 {
		return []Unfinished{{
			What:     strings.Join(append([]string{fmt.Sprintf("the title of %s still says %s, now called %s", chart, strings.Join(gone, " and "), strings.Join(come, " and "))}, facts...), "; "),
			Commands: [][]string{{"chart", "set", "", at, "--title", title}},
		}}, nil
	}
	if len(facts) == 0 {
		return nil, nil
	}
	if s.Title != "" {
		chart += fmt.Sprintf(", titled %q", s.Title)
	}
	line := chart + ": " + strings.Join(facts, "; ")
	// The bar its title still names is there: the command that has it stand
	// out again.
	if s.Focus == FocusNone && kept {
		n := s.titleFocus(s.Title)
		lost := old.Focus != FocusNone
		back := !s.FocusGiven && n != "" && !has(wasC, n) && !has(wasS, n)
		try := *s
		if n != "" && (lost || back) && s.named(n) != -2 && try.Focus == FocusNone && try.standsOut(n) {
			if !lost {
				line += "; nothing stands out in it"
			}
			return []Unfinished{{What: line, Commands: [][]string{{"chart", "set", "", at, "--focus", n}}}}, nil
		}
	}
	if len(ways) > 0 {
		line += " (sheets chart set: " + strings.Join(ways, ", ") + ")"
	}
	return nil, []string{line}
}

// standsOut tells whether a name can be what the chart is about.
func (s *ChartSpec) standsOut(name string) bool {
	if len(s.Series) > 1 && s.Against == 0 {
		return slices.ContainsFunc(s.Series, func(sr SeriesSpec) bool { return strings.EqualFold(sr.Text, name) })
	}
	return s.named(name) >= 0 && s.Type != "scatter" && s.Type != "area"
}

// differs says in a few words what a chart shows now against before: the one
// figure that is another, or how many are and which of them the most; what is
// new and what is gone. Rows in another order, and a name corrected, are none.
// from and series say which row, and which series, each was (matchRows).
func (s *ChartSpec) differs(old *ChartSpec, from, series []int) string {
	type figure struct{ series, row int }
	pairs := map[int]int{} // of the series: now, then
	for i, k := range series {
		if k >= 0 {
			pairs[i] = k
		}
	}
	total, changed := 0, []figure{}
	var most figure
	size := -1.0
	var fresh, gone []int // rows
	for row, o := range from {
		there := o >= 0
		new := false
		for i := range s.Series {
			w, ok := pairs[i]
			v := s.Series[i].Data[row]
			if !ok {
				continue
			}
			if isNum(v) {
				total++
			}
			b := math.NaN()
			if there {
				b = old.Series[w].Data[o]
			}
			switch {
			case !isNum(v) && !isNum(b), math.Abs(v-b) <= 1e-9*math.Max(math.Abs(v), math.Abs(b)):
				continue
			case !there:
				new = true
				continue
			}
			lo, hi := reachOf(old.Series[w].Data, s.Series[i].Data)
			by := math.Inf(1) // a figure come or gone
			if isNum(v) && isNum(b) {
				by = math.Abs(v-b) / math.Max(hi-lo, 1e-300)
			}
			changed = append(changed, figure{i, row})
			if by > size || by == size && (row > most.row || row == most.row && i < most.series) {
				most, size = figure{i, row}, by
			}
		}
		if new {
			fresh = append(fresh, row)
		}
	}
	for row := range old.CategoryText {
		if !slices.Contains(from, row) && slices.ContainsFunc(old.Series, func(sr SeriesSpec) bool { return isNum(sr.Data[row]) }) {
			gone = append(gone, row)
		}
	}
	label := func(c *ChartSpec, f figure) string {
		t := c.CategoryText[f.row]
		if t == "" {
			t = "row " + strconv.Itoa(f.row+1)
		}
		if len(c.Series) > 1 {
			t += " " + c.Series[f.series].Text
		}
		return t
	}
	// The one a line at a row speaks of: what stands out, or the first.
	first := func(c *ChartSpec) int {
		if c.Focus == FocusSeries {
			return c.FocusSeries
		}
		return 0
	}
	var out []string
	if len(changed) > 0 {
		row := from[most.row]
		a, b := old.figureAt(pairs[most.series], row, false), s.figureAt(most.series, most.row, false)
		if a == b {
			a, b = old.figureAt(pairs[most.series], row, true), s.figureAt(most.series, most.row, true)
		}
		one := fmt.Sprintf("%s %s → %s", label(s, most), a, b)
		if len(changed) > 1 {
			one = fmt.Sprintf("%d of %d figures differ, most %s", len(changed), total, one)
		}
		out = append(out, one)
	}
	rows := func(c *ChartSpec, rows []int, what string) {
		if len(rows) == 0 {
			return
		}
		f := figure{first(c), rows[len(rows)-1]}
		one := label(c, f) + " " + c.figure(f.series, c.Series[f.series].Data[f.row], false)
		if len(rows) > 1 {
			out = append(out, fmt.Sprintf("%d rows %s, the last %s", len(rows), what, one))
			return
		}
		out = append(out, one+" "+what)
	}
	rows(s, fresh, "new")
	rows(old, gone, "gone")
	return strings.Join(out, ", ")
}

func reachOf(all ...[]float64) (lo, hi float64) {
	lo, hi = math.Inf(1), math.Inf(-1)
	for _, d := range all {
		for _, v := range d {
			if isNum(v) {
				lo, hi = min(lo, v), max(hi, v)
			}
		}
	}
	return lo, hi
}

// figureAt is figure of a point; one whose cell holds text is that.
func (s *ChartSpec) figureAt(series, row int, whole bool) string {
	if slices.Contains(s.Series[series].words, row) {
		return "text"
	}
	return s.figure(series, s.Series[series].Data[row], whole)
}

// figure writes a value of a series as its cells do, or whole.
func (s *ChartSpec) figure(series int, v float64, whole bool) string {
	if !isNum(v) {
		return "nothing"
	}
	post, k := "", 1e4
	if s.percent && s.Rate == 0 || s.Rate == series+1 {
		v, post, k = v*100, "%", 100
	} else if math.Abs(v) >= 100 {
		k = 100
	}
	text := strconv.FormatFloat(v, 'f', -1, 64)
	if !whole {
		text = strconv.FormatFloat(math.Round(v*k)/k, 'f', -1, 64)
	}
	sign := ""
	if strings.HasPrefix(text, "-") {
		sign, text = "-", text[1:]
	}
	n, rest, _ := strings.Cut(text, ".")
	for i := len(n) - 3; i > 0; i -= 3 {
		n = n[:i] + "," + n[i:]
	}
	if rest != "" {
		n += "." + rest
	}
	return sign + n + post
}

// turned is what the title speaks of that has come out on the other side of
// what it is held against, or has gone below zero, since the title was given.
func (s *ChartSpec) turned(old *ChartSpec, from, series []int) (say []string) {
	if s.Against > 0 && old.Against > 0 && len(s.Series) == 2 && len(old.Series) == 2 {
		side := func(c *ChartSpec, i int) int {
			plan, value := c.Series[c.Against-1].Data, c.Series[2-c.Against].Data
			if i < 0 || i >= len(plan) || i >= len(value) || !isNum(plan[i]) || !isNum(value[i]) {
				return 0
			}
			return cmp.Compare(value[i], plan[i])
		}
		named := namesAll(s.Title, s.CategoryText)
		for i, n := range s.CategoryText {
			if !slices.Contains(named, n) {
				continue
			}
			if then, now := side(old, from[i]), side(s, i); then*now < 0 {
				say = append(say, fmt.Sprintf("%s is now %s %s", n, map[bool]string{true: "over", false: "under"}[now > 0], s.Series[s.Against-1].Text))
			}
		}
	}
	below := func(d []float64) bool {
		return slices.ContainsFunc(d, func(v float64) bool { return isNum(v) && v < 0 })
	}
	for k, sr := range s.Series {
		i := series[k]
		if i >= 0 && below(sr.Data) && !below(old.Series[i].Data) && TitleNames(s.Title, []string{sr.Text}) != "" {
			say = append(say, sr.Text+" now goes below zero")
		}
	}
	return say
}

// putName puts a name in a title for the one it had, where that stands in it
// as it is: not with an ending ("Materialet").
func putName(title, old, now string) (string, bool) {
	low, want := strings.ToLower(title), strings.ToLower(old)
	if len(low) != len(title) || len(want) != len(old) {
		return title, false
	}
	letter := func(r rune) bool { return unicode.IsLetter(r) || unicode.IsDigit(r) || r == '-' }
	for i := 0; ; {
		k := strings.Index(low[i:], want)
		if k < 0 {
			return title, false
		}
		k += i
		end := k + len(want)
		before, after := []rune(title[:k]), []rune(title[end:])
		if (len(before) == 0 || !letter(before[len(before)-1])) && (len(after) == 0 || !letter(after[0])) {
			return title[:k] + now + title[end:], true
		}
		i = end
	}
}

// leads is what a chart shows as the most, where one thing in it stands out:
// the largest and the lowest of its categories, or the series that ends
// highest; "" for what does not apply, or where two are alike.
func (s *ChartSpec) leads() (is [3]string) {
	best := func(v []float64, sign float64) int {
		at, alike := -1, false
		for i, x := range v {
			switch {
			case !isNum(x):
			case at < 0 || sign*x > sign*v[at]:
				at, alike = i, false
			case x == v[at]:
				alike = true
			}
		}
		if alike {
			return -1
		}
		return at
	}
	switch s.Focus {
	case FocusCategory:
		if len(s.Series[0].Data) > 1 {
			for i, sign := range []float64{1, -1} {
				if k := best(s.Series[0].Data, sign); k >= 0 && k < len(s.CategoryText) {
					is[i] = s.CategoryText[k]
				}
			}
		}
	case FocusSeries:
		if s.Rate > 0 {
			return is
		}
		ends := make([]float64, len(s.Series))
		for i, sr := range s.seen().inOrder().Series {
			ends[i] = math.NaN()
			if k := lastOf(sr.Data); k >= 0 {
				ends[i] = sr.Data[k]
			}
		}
		if k := best(ends, 1); k >= 0 {
			is[2] = s.Series[k].Text
		}
	}
	return is
}
