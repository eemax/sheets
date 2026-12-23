package xlsx

import (
	"cmp"
	"fmt"
	"math"
	"regexp"
	"slices"
	"strings"
	"unicode"
)

// What a title says is the one thing of a chart that cannot follow its data:
// it is somebody's words. After an edit, what they no longer agree with is
// said: a name the title has that is another now, or gone; the one that stood
// out for being the largest and is no more; a number written in it.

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

// ChartsSaid compares the charts in the house style of two files.
func ChartsSaid(before, after []byte) (left []Unfinished, check []string, err error) {
	if before == nil || after == nil {
		return nil, nil, nil
	}
	now, err := openCharts(after)
	if err != nil || len(now.charts) == 0 {
		return nil, nil, err
	}
	was, err := openCharts(before)
	if err != nil {
		return nil, nil, err
	}
	for _, c := range now.charts {
		i := slices.IndexFunc(was.charts, func(o houseChart) bool { return o.id == c.id })
		if i < 0 {
			continue
		}
		a, _, ok1 := was.spec(was.charts[i])
		b, _, ok2 := now.spec(c)
		if !ok1 || !ok2 || a.lost == "" && sameChart(a, b) {
			continue
		}
		l, ch := b.saidOf(&a, c.at())
		left, check = append(left, l...), append(check, ch...)
	}
	return left, check, nil
}

// saidOf is what of a chart its title or its look says no more, after an edit
// that found it as old.
func (s *ChartSpec) saidOf(old *ChartSpec, at string) (left []Unfinished, check []string) {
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
	chart := fmt.Sprintf("the chart at %s", at)
	told := map[string]bool{}
	kept := s.Title != "" && s.Title == old.Title // the title is as it was given
	title := s.Title
	// A name corrected in the title's own form can be put in for the old one;
	// all of them at once, as one title.
	var from, to []string
	name := func(list, now []string, byPlace bool) {
		for _, n := range namesAll(old.Title, list) {
			if has(nowS, n) || has(nowC, n) {
				continue
			}
			is := ""
			if byPlace && len(list) == len(now) {
				is = now[slices.Index(list, n)]
			} else if f, t, ok := renamed(list, now); ok && f == n {
				is = t
			}
			told[strings.ToLower(n)] = true
			if is == "" || TitleNames(s.Title, []string{is}) != "" {
				check = append(check, fmt.Sprintf("%s is titled %q and draws %s no more: --title gives it another (sheets chart set)", chart, s.Title, n))
				continue
			}
			if put, ok := putName(title, n, is); ok {
				title, from, to = put, append(from, n), append(to, is)
				continue
			}
			check = append(check, fmt.Sprintf("%s is titled %q, and %s is now called %s: --title gives it another (sheets chart set)", chart, s.Title, n, is))
		}
	}
	if kept {
		name(wasS, nowS, true)
		name(wasC, nowC, false)
	}
	if len(from) > 0 {
		left = append(left, Unfinished{
			What:     fmt.Sprintf("the title of %s still says %s, now called %s", chart, strings.Join(from, " and "), strings.Join(to, " and ")),
			Commands: [][]string{{"chart", "set", "", at, "--title", title}},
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
	case old.lost != "": // typed over in Excel
		check = append(check, fmt.Sprintf("%s, which stood out in %s, was not in it any more when it was opened: nothing does now; --focus says what does (sheets chart set)", old.lost, chart))
	case was != "" && (is == "" || s.Focus == FocusCategory && !has(nowC, is)):
		if !has(nowS, was) && !has(nowC, was) && !told[strings.ToLower(was)] {
			check = append(check, fmt.Sprintf("%s, which stood out in %s, is not in it any more: nothing does now; --focus says what does (sheets chart set)", was, chart))
		}
	case was != "" && old.Focus == s.Focus && kept && (strings.EqualFold(was, is) || !has(nowS, was) && !has(nowC, was)):
		then, today := old.leads(), s.leads()
		for i, how := range []string{"the largest", "the lowest", "the highest at the end"} {
			if then[i] != "" && then[i] == was && today[i] != "" && today[i] != is {
				check = append(check, fmt.Sprintf("%s stands out in %s, titled %q, and is no longer %s: %s is", is, chart, s.Title, how, today[i]))
			}
		}
	}
	if kept && TitleNumber(s.Title) && !sameData(old, s) {
		check = append(check, fmt.Sprintf("%s states a number in its title (%q), and its data changed", chart, s.Title))
	}
	if err := s.refused(); err != nil && old.refused() == nil {
		check = append(check, fmt.Sprintf("%s would mislead now: %s", chart, err))
	}
	return left, check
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
		for i, sr := range s.inOrder().Series {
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

func sameData(a, b *ChartSpec) bool {
	if len(a.Series) != len(b.Series) {
		return false
	}
	for i := range a.Series {
		if !slices.EqualFunc(a.Series[i].Data, b.Series[i].Data, func(x, y float64) bool { return x == y || !isNum(x) && !isNum(y) }) {
			return false
		}
	}
	return true
}
