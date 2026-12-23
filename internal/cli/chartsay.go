package cli

import (
	"fmt"
	"math"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/query"
	"github.com/eemax/sheets/internal/xlsx"
)

// What a chart is about, and what is worth saying of it.

func unitOf(c query.Column) string {
	switch c.Kind {
	case "currency":
		return "currency " + c.Symbol
	case "percent":
		return "percent"
	}
	return "number"
}

// unitPair finds the percentage in a measure and its percentage: its place
// from 1, 0 when the columns are something else.
func unitPair(t *query.Table, ys []int) int {
	if len(ys) != 2 {
		return 0
	}
	a, b := t.Columns[ys[0]].Kind == "percent", t.Columns[ys[1]].Kind == "percent"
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

// dateSpan is how far apart dates are, and how an axis writes them. Excel
// writes the months in its own language.
func dateSpan(days []float64) (unit, format string) {
	least := math.Inf(1)
	last := math.NaN()
	for _, v := range days {
		if math.IsNaN(v) {
			continue
		}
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
	}
	return "days", "d mmm"
}

// focusOn finds what --focus names: a column drawn, or a category.
func focusOn(spec *book.ChartSpec, focus string, t *query.Table, ys []int, cats []string, wb *grid.Workbook, s *grid.Sheet, xc query.Column, body grid.Range) ([]string, error) {
	if focus == "" {
		return nil, nil
	}
	want := strings.TrimSpace(focus)
	var names []string
	for i, y := range ys {
		names = append(names, t.Columns[y].Name)
		if strings.EqualFold(t.Columns[y].Name, want) {
			if len(ys) == 1 {
				return nil, fmt.Errorf("--focus %s: it is the only column drawn; name one of the categories (%s), or draw more columns with --y", focus, some(cats))
			}
			if spec.Against == i+1 {
				return nil, fmt.Errorf("--focus %s: it is what the values are held against, which stays quiet", focus)
			}
			spec.Focus, spec.FocusSeries = xlsx.FocusSeries, i
			return []string{t.Columns[y].Name + " stands out, the rest is quiet"}, nil
		}
	}
	at := -1
	for i, c := range cats {
		if strings.EqualFold(c, want) {
			if at >= 0 {
				return nil, fmt.Errorf("--focus %s: several rows are named so; sum them first (sheets query)", focus)
			}
			at = i
		}
	}
	if at < 0 {
		return nil, fmt.Errorf("--focus %s: neither a column drawn (%s) nor a category (%s)", focus, strings.Join(names, ", "), some(cats))
	}
	if len(ys) > 1 && spec.Against == 0 {
		return nil, fmt.Errorf("--focus %s is one of the categories, which stands out where one column is drawn: pick it with --y", focus)
	}
	v := wb.Value(s, body.R1+at, xc.Index())
	spec.Focus, spec.FocusAt = xlsx.FocusCategory, at
	if v.Kind == grid.Number {
		spec.FocusValue = strconv.FormatFloat(v.Num, 'g', -1, 64)
	} else {
		spec.FocusValue = `"` + strings.ReplaceAll(v.Text, `"`, `""`) + `"`
	}
	return []string{cats[at] + " stands out, and still does when the rows are sorted or change"}, nil
}

func some(cats []string) string {
	if len(cats) > 8 {
		return strings.Join(cats[:8], ", ") + ", …"
	}
	return strings.Join(cats, ", ")
}

// reconsider says what would make a chart read better, where the data shows
// it.
func reconsider(s book.ChartSpec) []string {
	var out []string
	if s.Type == "bar" && s.TimeUnit == "" && len(s.Series) > 0 && !inTime(s.CategoryText) && len(s.Series[0].Data) > 3 {
		down, up := true, true
		d := s.Series[0].Data
		for i := 1; i < len(d); i++ {
			down, up = down && !(d[i] > d[i-1]), up && !(d[i] < d[i-1])
		}
		if !down && !up {
			out = append(out, "the bars stand in the sheet's order; a ranking reads at once when the rows are sorted by "+s.Series[0].Text+", largest first (sheets sort)")
		}
	}
	if regexp.MustCompile(`\d`).MatchString(s.Title) && !strings.Contains(s.Title, s.Series[0].Text) {
		out = append(out, "the title states a number: it stays as written when the data changes")
	}
	return out
}
