package cli

import (
	"regexp"
	"slices"
	"strings"
	"unicode"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/query"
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

// namedIn finds the one of names a title speaks of: "E-handeln gick om
// butikerna" is about E-handel. Where it names several, or none, "".
func namedIn(title string, names []string) string {
	words := strings.FieldsFunc(strings.ToLower(title), func(r rune) bool { return !unicode.IsLetter(r) && !unicode.IsDigit(r) && r != '-' })
	found := ""
	for _, n := range names {
		want := strings.FieldsFunc(strings.ToLower(n), func(r rune) bool { return !unicode.IsLetter(r) && !unicode.IsDigit(r) && r != '-' })
		if len([]rune(n)) < 3 || len(want) == 0 {
			continue
		}
		for i := 0; i+len(want) <= len(words); i++ {
			if !slices.Equal(words[i:i+len(want)-1], want[:len(want)-1]) {
				continue
			}
			// The last may have an ending: Sverige, Sveriges; butik, butiken.
			w, last := words[i+len(want)-1], want[len(want)-1]
			if rest, ok := strings.CutPrefix(w, last); ok && len([]rune(rest)) <= 3 && (rest == "" || len([]rune(last)) >= 4) {
				if found != "" && found != n {
					return ""
				}
				found = n
				break
			}
		}
	}
	return found
}

// reconsider says what would make a chart read better, and what it could not
// tell from the cells.
func reconsider(s book.ChartSpec) []string {
	var out []string
	name := s.Series[0].Text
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
	if regexp.MustCompile(`\d`).MatchString(s.Title) && !inTime(strings.Fields(regexp.MustCompile(`[^\d ]`).ReplaceAllString(s.Title, ""))) {
		out = append(out, "the title states a number, which stays as written when the data changes")
	}
	return out
}
