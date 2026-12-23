package cli

import (
	"fmt"
	"regexp"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/xlsx"
)

// What a chart is about, and what is worth saying of it.

// unitPair finds the percentage in a measure and its percentage: its place
// from 1, 0 when the columns are something else.
func unitPair(ys []int, percent func(int) bool) int {
	if len(ys) != 2 {
		return 0
	}
	a, b := percent(ys[0]), percent(ys[1])
	switch {
	case a == b:
		return 0
	case a:
		return 1
	}
	return 2
}

// longLabels tells whether the categories read better beside bars than
// under columns.
func longLabels(cats []string) bool {
	total := 0
	for _, c := range cats {
		n := len([]rune(c))
		total += n
		if n > 24 {
			return true
		}
	}
	return total/max(len(cats), 1) > 12
}

var timeWord = regexp.MustCompile(`(?i)^((jan|feb|m\pL?r|apr|ma[jiy]|jun|jul|aug|sep|o[kc]t|nov|de[csz])\pL*\.?|[qkvw]\s?\d{1,2}|(19|20)\d\d([-/ ]?([qkvw]?\d{1,2}))?)([ -/]*\d{2,4})?$`)

// inTime tells whether text categories are months, quarters, weeks or years:
// a course of time.
func inTime(cats []string) bool {
	for _, c := range cats {
		if !timeWord.MatchString(c) {
			return false
		}
	}
	return len(cats) > 0
}

// atOdds says where a title is about one thing and another stands out.
func atOdds(s book.ChartSpec) string {
	var names []string
	for _, sr := range s.Series {
		names = append(names, sr.Text)
	}
	loud := ""
	switch s.Focus {
	case xlsx.FocusSeries:
		loud = names[s.FocusSeries]
	case xlsx.FocusCategory:
		names, loud = s.CategoryText, s.FocusText
	default:
		return ""
	}
	if n := xlsx.TitleNames(s.Title, names); n != "" && !strings.EqualFold(n, loud) && xlsx.TitleNames(s.Title, []string{loud}) == "" {
		return fmt.Sprintf("the title speaks of %s, and %s stands out: give it another --title, or --focus %s", n, loud, shellQuote(n))
	}
	return ""
}

// reconsider says what would make a chart read better, and what it could not
// tell from the cells.
func reconsider(s book.ChartSpec) []string {
	var out []string
	name := s.Series[0].Text
	if n := atOdds(s); n != "" {
		out = append(out, n)
	}
	if s.Unitless() {
		out = append(out, "nothing says what "+name+" is counted in (kr, €, pieces): say it with --subtitle, or give the cells a format")
	}
	if s.Type == "bar" && s.TimeUnit == "" && !inTime(s.CategoryText) && len(s.Series[0].Data) > 3 {
		down, up := true, true
		d := s.Series[0].Data
		for i := 1; i < len(d); i++ {
			down, up = down && !(d[i] > d[i-1]), up && !(d[i] < d[i-1])
		}
		if !down && !up {
			out = append(out, "the bars stand in the sheet's order; a ranking reads at once when the rows are sorted by "+name+", largest first (sheets sort)")
		}
	}
	for _, d := range []string{doubted(s), sameGreys(s)} {
		if d != "" {
			out = append(out, d)
		}
	}
	if xlsx.TitleNumber(s.Title) {
		out = append(out, "the title states a number, which stays as written when the data changes")
	}
	return out
}

// doubted says why figures are not scaled as the words beside them say.
func doubted(s book.ChartSpec) string {
	if s.Doubt() == "" {
		return ""
	}
	return s.Doubt() + ": the figures are drawn as they stand in the cells; give the cells a format with their unit, or take the scale out of the words"
}

// sameGreys says where more series are quiet than there are greys for.
func sameGreys(s book.ChartSpec) string {
	n := s.Alike()
	if n == 0 {
		return ""
	}
	return fmt.Sprintf("%d series are quiet, more than there are greys to tell apart: draw fewer, or --focus none, which gives each its own colour", n)
}
