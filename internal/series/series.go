// Package series continues values as Excel's fill handle does (1, 2 → 3, 4;
// Jan → Feb; Item 1 → Item 2), and by a step. Excel's answers are recorded in
// internal/cli/testdata/excel-edits (series-*).
package series

import (
	"fmt"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"time"
	"unicode"

	"github.com/eemax/sheets/internal/grid"
)

// Kind is what a cell a series starts from holds.
type Kind uint8

const (
	Other   Kind = iota // a boolean, an error, nothing, a formula: copied
	Number              // a plain number
	Date                // a number under a format that shows a date
	Clock               // a number under a format that shows a time of day alone
	Text                // a text
	Formula             // copied, its references shifting
)

// Seed is a cell a series starts from.
type Seed struct {
	Kind Kind
	Num  float64
	Text string
	// Months tells that a date's format is Excel's own mmm-yy: dragged alone it
	// goes on by months. Under any other that shows no day it goes by days all
	// the same.
	Months bool
}

// Value is what goes into a cell: Copy says that it is the seed at From as it
// is (a formula shifted).
type Value struct {
	From int
	Copy bool
	Kind Kind // Number or Text
	Num  float64
	Text string
}

// Step is what goes from one cell to the next: a number, or of dates a number
// of days, weekdays, months or years. The zero one leaves it to the seeds.
type Step struct {
	N    float64
	Unit string // "", day, weekday, month, year
}

var stepAt = regexp.MustCompile(`(?i)^([+-]?\d+)?\s*(day|weekday|workday|week|month|quarter|year)s?$`)

// ParseStep reads a step: 5, -0.5, 10%, month, 3 months, weekday, week.
func ParseStep(s string) (Step, error) {
	s = strings.TrimSpace(s)
	if g := stepAt.FindStringSubmatch(s); g != nil {
		n := 1.0
		if g[1] != "" {
			n, _ = strconv.ParseFloat(g[1], 64)
		}
		st := Step{n, strings.ToLower(g[2])}
		switch st.Unit {
		case "week":
			st = Step{7 * n, "day"}
		case "quarter":
			st = Step{3 * n, "month"}
		case "workday":
			st.Unit = "weekday"
		}
		if st.N == 0 {
			return st, fmt.Errorf("--step %s goes nowhere", s)
		}
		return st, nil
	}
	n, pct := s, 1.0
	if strings.HasSuffix(n, "%") {
		n, pct = strings.TrimSpace(n[:len(n)-1]), 100
	}
	v, err := strconv.ParseFloat(n, 64)
	if err != nil || math.IsNaN(v) || math.IsInf(v, 0) {
		return Step{}, fmt.Errorf("--step %s: want a number (5, -1, 0.5), or for dates day, weekday, week, month, quarter or year, with a number of them before it if more than one (3 months)", s)
	}
	if v == 0 {
		return Step{}, fmt.Errorf("--step %s goes nowhere", s)
	}
	return Step{N: v / pct}, nil
}

// Series is a run of values without an end.
type Series struct {
	seeds []Seed
	lines []line
	of    []int // which line each seed is in, -1 for a copy
	at    []int // and where in it
	// Copied tells that nothing goes on: every seed is only copied.
	Copied bool
	d904   bool
}

// line gives the values of seeds that go on together: its i-th, its seeds the
// first of them.
type line struct {
	n    int
	next func(i int) (Value, error)
}

// New finds how seeds go on. beside are the cells of the other lines filled at
// once: Excel only copies a cell with one like it among them (5 | 7, Jan | Mar),
// taking the two for a series the other way. d1904: the workbook counts days
// from 1904.
func New(seeds, beside []Seed, step Step, d1904 bool) (*Series, error) {
	s := &Series{seeds: seeds, d904: d1904}
	if step.N != 0 || step.Unit != "" {
		if len(seeds) != 1 {
			return nil, fmt.Errorf("a step goes on from one cell, and there are %d: start from one, or leave the step to them", len(seeds))
		}
		next, err := s.stepped(seeds[0], step)
		if err != nil {
			return nil, err
		}
		s.lines, s.of, s.at = []line{{1, next}}, []int{0}, []int{0}
		return s, nil
	}
	for i := 0; i < len(seeds); {
		j := i + 1
		for j < len(seeds) && together(seeds[i], seeds[j]) {
			j++
		}
		run := seeds[i:j]
		var next func(int) (Value, error)
		if len(run) > 1 || !slices.ContainsFunc(beside, func(b Seed) bool { return together(run[0], b) }) {
			next = s.goesOn(run, len(run) == len(seeds) && len(beside) == 0)
		}
		for k := range run {
			if next == nil {
				s.of, s.at = append(s.of, -1), append(s.at, 0)
			} else {
				s.of, s.at = append(s.of, len(s.lines)), append(s.at, k)
			}
		}
		if next != nil {
			s.lines = append(s.lines, line{len(run), next})
		}
		i = j
	}
	s.Copied = len(s.lines) == 0
	return s, nil
}

// At gives the value i cells after the first seed, the seeds being the first.
func (s *Series) At(i int) (Value, error) {
	k := i % len(s.seeds)
	if i < len(s.seeds) || s.of[k] < 0 {
		return Value{From: k, Copy: true}, nil
	}
	l := s.lines[s.of[k]]
	v, err := l.next(i/len(s.seeds)*l.n + s.at[k])
	v.From = k
	// The last date is 9999-12-31: Excel writes the first ones over again from there,
	// which nobody asked for.
	last := 2958466.0
	if s.d904 {
		last -= 1462
	}
	if err == nil && s.seeds[k].Kind == Date && (v.Num < 0 || v.Num >= last) {
		return Value{}, fmt.Errorf("the series leaves the dates Excel has, at its cell %d", i+1)
	}
	return v, err
}

// together tells whether two cells beside each other are one run.
func together(a, b Seed) bool {
	if a.Kind != b.Kind {
		return false
	}
	switch a.Kind {
	case Number, Date, Clock:
		return true
	case Text:
		if la, lb := listsOf(a.Text), listsOf(b.Text); la != nil || lb != nil {
			return slices.ContainsFunc(la, func(x int) bool { return slices.Contains(lb, x) })
		}
		x, y := numbered(a.Text), numbered(b.Text)
		return x != nil && y != nil && x.like(y)
	}
	return false
}

// goesOn finds how a run goes on, nil where Excel only copies it. alone: there
// is nothing beside it.
func (s *Series) goesOn(run []Seed, alone bool) func(int) (Value, error) {
	switch run[0].Kind {
	case Number:
		if len(run) == 1 && alone {
			return nil // one number is copied; among others it counts on
		}
		return trend(run, 1)
	case Clock:
		return trend(run, 1.0/24)
	case Date:
		return s.dates(run)
	case Text:
		if ls := listsOf(run[0].Text); ls != nil {
			for _, r := range run[1:] {
				ls = slices.DeleteFunc(slices.Clone(ls), func(l int) bool { return !slices.Contains(listsOf(r.Text), l) })
			}
			if len(ls) == 0 {
				return nil // May, June, Jul: no list has them all
			}
			return s.names(run, lists[ls[0]])
		}
		return s.counted(run)
	}
	return nil
}

// digits rounds to the 15 digits Excel keeps.
func digits(v float64) float64 {
	r, err := strconv.ParseFloat(strconv.FormatFloat(v, 'e', 14, 64), 64)
	if err != nil {
		return v
	}
	return r
}

// trend goes on along the straight line nearest the numbers; one by its step.
func trend(run []Seed, step float64) func(int) (Value, error) {
	first := run[0].Num
	switch n := len(run); {
	case n == 2:
		step = run[1].Num - first
	case n > 2:
		mx, my := float64(n-1)/2, 0.0
		for _, r := range run {
			my += r.Num / float64(n)
		}
		over, under := 0.0, 0.0
		for i, r := range run {
			over += (float64(i) - mx) * (r.Num - my)
			under += (float64(i) - mx) * (float64(i) - mx)
		}
		step = over / under
		first = my - step*mx
		// Evenly spaced numbers go on by their step, exactly.
		even := true
		for i, r := range run {
			even = even && digits(r.Num) == digits(run[0].Num+float64(i)*digits(step))
		}
		if even {
			first, step = run[0].Num, digits(step)
		}
	}
	timed := run[0].Kind != Number
	return func(i int) (Value, error) {
		v := first + float64(i)*step
		if timed {
			v = math.Round(v*ms) / ms // 9:00, 9:30 comes to 12:00, not just past it
		}
		return Value{Kind: Number, Num: digits(v)}, nil
	}
}

// ms is the milliseconds of a day.
const ms = 24 * 60 * 60 * 1000

func lastDay(t time.Time) int { return time.Date(t.Year(), t.Month()+1, 0, 0, 0, 0, 0, time.UTC).Day() }

// ShortEnd tells whether a date is the last day of a month that has fewer than 31,
// and gives the last day of the month n months on. By months such a date keeps its
// day, 30 April, 30 May, as Excel's Series dialog has it.
func ShortEnd(v float64, n int, date1904 bool) (next string, is bool) {
	t := grid.SerialToTime(v, date1904)
	if t.Day() == 31 || t.Day() != lastDay(t) {
		return "", false
	}
	return addMonths(t, n, 31).Format("2006-01-02"), true
}

// addMonths goes n months on, to that day or the month's last.
func addMonths(t time.Time, n, day int) time.Time {
	to := time.Date(t.Year(), t.Month()+time.Month(n), 1, t.Hour(), t.Minute(), t.Second(), t.Nanosecond(), time.UTC)
	return to.AddDate(0, 0, min(day, lastDay(to))-1)
}

func (s *Series) time(v float64) time.Time { return grid.SerialToTime(v, s.d904) }

// serial is a day's number, with the part of a day the first date has.
func (s *Series) serial(t time.Time, part float64) (Value, error) {
	v := math.Floor(grid.TimeToSerial(time.Date(t.Year(), t.Month(), t.Day(), 0, 0, 0, 0, time.UTC)))
	if s.d904 {
		v -= 1462
	}
	if v < 0 || t.Year() > 9999 {
		return Value{}, fmt.Errorf("the series leaves the dates Excel has, at %s", t.Format("2006-01-02"))
	}
	return Value{Kind: Number, Num: v + part}, nil
}

func (s *Series) byMonths(first float64, months, day int) func(int) (Value, error) {
	from, part := s.time(first), first-math.Floor(first)
	return func(i int) (Value, error) { return s.serial(addMonths(from, i*months, day), part) }
}

func (s *Series) dates(run []Seed) func(int) (Value, error) {
	first := s.time(run[0].Num)
	if len(run) == 1 {
		if run[0].Months {
			return s.byMonths(run[0].Num, 1, first.Day())
		}
		return trend(run, 1)
	}
	// Whole months apart, on one day of the month or each on its last.
	step, sameDay, ends := 0, true, first.Day() == lastDay(first)
	even := true
	for i, r := range run[1:] {
		was, t := s.time(run[i].Num), s.time(r.Num)
		d := (t.Year()-was.Year())*12 + int(t.Month()-was.Month())
		if i == 0 {
			step = d
		}
		even = even && d == step && r.Num-math.Floor(r.Num) == run[0].Num-math.Floor(run[0].Num)
		sameDay, ends = sameDay && t.Day() == first.Day(), ends && t.Day() == lastDay(t)
	}
	if even && step != 0 && (sameDay || ends) {
		day := first.Day()
		if ends {
			day = 31
		}
		return s.byMonths(run[0].Num, step, day)
	}
	for i := 2; i < len(run); i++ {
		if digits(run[i].Num-run[i-1].Num) != digits(run[1].Num-run[0].Num) {
			return nil // unlike numbers, dates unevenly apart are copied
		}
	}
	return trend(run, 1)
}

// lists are Excel's own, short and long: in English, whatever the workbook is in.
var lists = [][]string{
	{"January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"},
	{"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"},
	{"Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"},
	{"Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"},
}

func inList(list []string, s string) int {
	return slices.IndexFunc(list, func(x string) bool { return strings.EqualFold(x, strings.TrimSpace(s)) })
}

func listsOf(s string) []int {
	var out []int
	for i, l := range lists {
		if inList(l, s) >= 0 {
			out = append(out, i)
		}
	}
	return out
}

// even gives the step of positions in a round of n, false where they have none.
func even(at []int, n int) (int, bool) {
	if len(at) == 1 {
		return 1, true
	}
	step := at[1] - at[0]
	for i := 2; i < len(at); i++ {
		if d := at[i] - at[i-1] - step; d != 0 && (n == 0 || d%n != 0) {
			return 0, false
		}
	}
	return step, true
}

func round(i, n int) int { return ((i % n) + n) % n }

// names goes on in a list of names, round and round, written as the first is:
// jan, Jan or JAN.
func (s *Series) names(run []Seed, list []string) func(int) (Value, error) {
	var at []int
	for _, r := range run {
		at = append(at, inList(list, r.Text))
	}
	step, ok := even(at, len(list))
	if !ok {
		return nil
	}
	text := run[0].Text
	word := []rune(strings.TrimSpace(text))
	lead := text[:len(text)-len(strings.TrimLeft(text, " "))]
	return func(i int) (Value, error) {
		w := list[round(at[0]+i*step, len(list))]
		switch {
		case !unicode.IsUpper(word[0]):
			w = strings.ToLower(w)
		case len(word) > 1 && unicode.IsUpper(word[1]):
			w = strings.ToUpper(w)
		}
		return Value{Kind: Text, Text: lead + w}, nil
	}
}

// count is a text with the number that counts on in it.
type count struct {
	before, after string
	n             int
	width         int  // of the digits, zeros before them too
	ordinal       bool // 1st
	quarter       bool // goes round in four
	year, yearLen int  // of 1Q26, else -1, and its digits
}

var (
	quarterLast = regexp.MustCompile(`(?i)^(Q|Qtr|Quarter)( ?)([1-4])$`)
	quarterYear = regexp.MustCompile(`(?i)^([1-4])(Q)(\d\d|\d{4})$`)
	ordinalAt   = regexp.MustCompile(`(?i)^(\d+)(st|nd|rd|th)(| .*)$`)
	firstNumber = regexp.MustCompile(`^(\d+)( .*[^\d ].*)$`)
	lastNumber  = regexp.MustCompile(`^(.*?)(\d+)$`)
	quarterWord = regexp.MustCompile(`(?i)^ (Quarter|Qtr|Q)$`)
)

// numbered finds the number a text counts on by, nil in one Excel copies.
func numbered(s string) *count {
	s = strings.TrimRight(s, " ")
	num := func(d string) int {
		if len(d) > 15 {
			return -1
		}
		n, err := strconv.Atoi(d)
		if err != nil {
			return -1
		}
		return n
	}
	c := &count{year: -1}
	if g := quarterLast.FindStringSubmatch(s); g != nil {
		c.before, c.n, c.width, c.quarter = g[1]+g[2], num(g[3]), 1, true
		return c
	}
	if g := quarterYear.FindStringSubmatch(s); g != nil {
		c.after, c.n, c.width, c.quarter, c.year, c.yearLen = g[2], num(g[1]), 1, true, num(g[3]), len(g[3])
		return c
	}
	if g := ordinalAt.FindStringSubmatch(s); g != nil {
		c.n, c.after, c.ordinal = num(g[1]), g[3], true
		c.quarter = quarterWord.MatchString(g[3]) && c.n >= 1 && c.n <= 4
	} else if g := firstNumber.FindStringSubmatch(s); g != nil {
		c.n, c.width, c.after = num(g[1]), len(g[1]), g[2]
	} else if g := lastNumber.FindStringSubmatch(s); g != nil {
		c.before, c.n, c.width = g[1], num(g[2]), len(g[2])
	} else {
		return nil
	}
	if c.n < 0 {
		return nil
	}
	return c
}

func (c *count) like(d *count) bool {
	return strings.EqualFold(c.before, d.before) && strings.EqualFold(c.after, d.after) && c.ordinal == d.ordinal && c.yearLen == d.yearLen
}

func ending(n int) string {
	if n%100 >= 11 && n%100 <= 13 {
		return "th"
	}
	switch n % 10 {
	case 1:
		return "st"
	case 2:
		return "nd"
	case 3:
		return "rd"
	}
	return "th"
}

func (s *Series) counted(run []Seed) func(int) (Value, error) {
	first := numbered(run[0].Text)
	if first == nil {
		return nil
	}
	size := 4
	var at []int
	for _, r := range run {
		c := numbered(r.Text)
		if !c.quarter {
			size = 0 // Q3, Q4, Q5: no quarters
		}
		n := c.n
		if c.year >= 0 {
			n += 4 * c.year
		}
		at = append(at, n)
	}
	if first.year >= 0 {
		size = 0
	}
	step, ok := even(at, size)
	if !ok {
		return nil
	}
	return func(i int) (Value, error) {
		n, year := at[0]+i*step, ""
		switch {
		case first.year >= 0:
			year = fmt.Sprintf("%0*d", first.yearLen, round((n-1)/4, map[int]int{2: 100, 4: 10000}[first.yearLen]))
			n = round(n-1, 4) + 1
		case size == 4:
			n = round(n-1, 4) + 1
		case n < 0:
			n = -n // as Excel has it: Item 1, Item 0, Item 1
		}
		text := first.before + fmt.Sprintf("%0*d", first.width, n)
		if first.ordinal {
			text += ending(n)
		}
		return Value{Kind: Text, Text: text + first.after + year}, nil
	}
}

// stepped goes on from one seed by a step given.
func (s *Series) stepped(seed Seed, step Step) (func(int) (Value, error), error) {
	switch {
	case step.Unit != "" && seed.Kind != Date:
		return nil, fmt.Errorf("a step of %ss goes on from a date, and the first cell holds none", step.Unit)
	case step.Unit == "month" || step.Unit == "year":
		months := int(step.N)
		if step.Unit == "year" {
			months *= 12
		}
		if math.Abs(step.N) > 120000 {
			return nil, fmt.Errorf("the series leaves the dates Excel has")
		}
		return s.byMonths(seed.Num, months, s.time(seed.Num).Day()), nil
	case step.Unit == "weekday":
		return s.weekdays(seed.Num, int(step.N)), nil
	case seed.Kind == Number || seed.Kind == Date || seed.Kind == Clock:
		return trend([]Seed{seed}, step.N), nil
	case seed.Kind == Text:
		if step.N != math.Trunc(step.N) || math.Abs(step.N) > 1e6 {
			break
		}
		s1 := &Series{d904: s.d904}
		next := s1.goesOn([]Seed{seed}, true)
		if next == nil {
			break
		}
		by := int(step.N)
		return func(i int) (Value, error) { return next(i * by) }, nil
	}
	return nil, fmt.Errorf("the first cell holds nothing a step of %s goes on from", grid.FormatNumber(step.N))
}

func (s *Series) weekdays(first float64, by int) func(int) (Value, error) {
	from, part := s.time(first), first-math.Floor(first)
	at, t := 0, from
	return func(i int) (Value, error) {
		if i < at {
			at, t = 0, from
		}
		for ; at < i; at++ {
			for left := max(by, -by); left > 0; {
				t = t.AddDate(0, 0, by/max(by, -by))
				if d := t.Weekday(); d != time.Saturday && d != time.Sunday {
					left--
				}
			}
		}
		return s.serial(t, part)
	}
}
