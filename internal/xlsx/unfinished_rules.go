package xlsx

import (
	"bytes"
	"fmt"
	"html"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Rules with dates of one month, on the copy of that month's sheet, and
// values a cell's own validation refuses.

// lineRule is a validation as the file has it.
type lineRule struct {
	where, typ, op string
	formulas       []string
	prompt, msg    string
	strict         bool // it refuses, not warns or stays silent
	noBlank, x14   bool
}

func validationsIn(tail string) []lineRule {
	var out []lineRule
	read := func(attrs, body string, x14 bool) {
		a := attrsOf("<v " + attrs + ">")
		r := lineRule{where: a["sqref"], typ: a["type"], op: a["operator"], formulas: formulasOf(body), x14: x14,
			prompt: html.UnescapeString(a["prompt"]), msg: html.UnescapeString(a["error"])}
		if sq := x14Sqref.FindStringSubmatch(body); x14 && sq != nil {
			r.where = strings.TrimSpace(sq[1])
		}
		yes := func(k string) bool { return a[k] == "1" || a[k] == "true" }
		r.strict = yes("showErrorMessage") && (a["errorStyle"] == "" || a["errorStyle"] == "stop")
		r.noBlank = !yes("allowBlank")
		if r.op == "" {
			r.op = "between"
		}
		if len(r.formulas) > 0 && r.where != "" {
			out = append(out, r)
		}
	}
	for _, m := range validationEl.FindAllStringSubmatch(tail, -1) {
		read(m[1], m[2], false)
	}
	for _, m := range x14Validation.FindAllStringSubmatch(tail, -1) {
		read(m[1], m[2], true)
	}
	return out
}

var (
	dateLit  = regexp.MustCompile(`(?i)\bDATE\((\d{4}),\s*(\d{1,2}),\s*(\d{1,2})\)`)
	serialIt = regexp.MustCompile(`^\d{5}$`)
	anyISO   = regexp.MustCompile(`\b\d{4}-\d{2}-\d{2}\b`)
)

// epoch is how many days a workbook's day 0 is after that of the 1900 date
// system: 1462 in the 1904 one.
type epoch int

// aDay reads a rule's bound that is a date written out.
func (e epoch) aDay(s string, serials bool) (time.Time, bool) {
	s = strings.TrimSpace(s)
	if m := dateLit.FindStringSubmatch(s); m != nil && len(m[0]) == len(s) {
		y, _ := strconv.Atoi(m[1])
		mo, _ := strconv.Atoi(m[2])
		d, _ := strconv.Atoi(m[3])
		return time.Date(y, time.Month(mo), d, 0, 0, 0, 0, time.UTC), true
	}
	if serials && serialIt.MatchString(s) {
		n, _ := strconv.Atoi(s)
		if e.aDate(float64(n)) {
			return e.day(float64(n)), true
		}
	}
	return time.Time{}, false
}

// aDate tells whether a number is likely meant as a day: 1970 to 2099.
func (e epoch) aDate(n float64) bool { return n+float64(e) > 25569 && n+float64(e) < 73051 }

func (e epoch) day(n float64) time.Time {
	return dayZero.AddDate(0, 0, int(math.Floor(n))+int(e))
}

func (e epoch) serial(d time.Time) float64 {
	return float64(d.Unix()-dayZero.Unix())/86400 - float64(e)
}

var dayZero = time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)

// addMonths moves a day by whole months: the last of a month to the last.
func addMonths(d time.Time, n int) time.Time {
	first := time.Date(d.Year(), d.Month()+time.Month(n), 1, 0, 0, 0, 0, time.UTC)
	end := first.AddDate(0, 1, -1).Day()
	if d.AddDate(0, 0, 1).Day() == 1 || d.Day() > end {
		return first.AddDate(0, 0, end-1)
	}
	return first.AddDate(0, 0, d.Day()-1)
}

// spanMonths is how many whole months two days begin and end; 0 for none.
func spanMonths(a, b time.Time) int {
	if a.Day() != 1 || b.AddDate(0, 0, 1).Day() != 1 || b.Before(a) {
		return 0
	}
	return (b.Year()-a.Year())*12 + int(b.Month()) - int(a.Month()) + 1
}

const isoDay = "2006-01-02"

// fixedDates finds sheets copied in the session whose rules still name the
// original's month or quarter.
func (f *finisher) fixedDates() {
	for _, name := range f.now.names() {
		if !f.fresh[strings.ToLower(name)] {
			continue
		}
		s := f.now.sheet(name)
		if s == nil {
			continue
		}
		others := map[string]string{} // what the sheets that were there say, and which
		for _, n := range f.was.names() {
			if w := f.was.sheet(n); w != nil {
				for _, l := range w.dated() {
					others[l.key()] = n
				}
			}
		}
		// Those of one month (quarter), as Redate finds them: a floor or a
		// ceiling (from 2022 on), or a check for the whole year, is not. Which
		// that is, the days in the cells of the sheet copied tell.
		rules := slices.DeleteFunc(s.dated(), func(l datedRule) bool { return others[l.key()] == "" })
		says := func(p period) (datedRule, bool) {
			for _, l := range rules {
				if len(l.days) == 2 && l.days[0].Equal(p.a) && l.days[1].Equal(p.b) {
					return l, true
				}
			}
			return datedRule{}, false
		}
		all, of := spans(rules), period{}
		for _, p := range all {
			l, _ := says(p)
			in := f.daysIn(f.was.sheet(others[l.key()]), l.where)
			if len(in) > 0 && !slices.ContainsFunc(in, func(d time.Time) bool { return d.Before(p.a) || d.After(p.b) }) {
				of = p
				break
			}
		}
		if !of.ok {
			short := slices.DeleteFunc(slices.Clone(all), func(p period) bool { return spanMonths(p.a, p.b) >= 12 })
			switch {
			case len(short) == 1:
				of = short[0]
			case len(all) == 1:
				of = all[0]
			case len(all) > 1:
				f.Check = append(f.Check, fmt.Sprintf("%s has the dates of the sheet it was copied from in its rules, of more than one span (%s; %s): sheets sheet redate moves them", grid.QuoteSheet(name), periodName(all[0].a, all[0].b), periodName(all[1].a, all[1].b)))
			}
		}
		l, ok := says(of)
		if !ok {
			continue
		}
		a, b := of.a, of.b
		months := spanMonths(a, b)
		if months == 0 {
			months = 1
		}
		shift := months
		from := others[l.key()]
		if in := f.daysIn(s, l.where); len(in) > 0 && !slices.Equal(in, f.daysIn(f.was.sheet(from), l.where)) {
			k, ok := periodOf(a, b, months, in)
			if ok && k == 0 {
				continue // it is of the same time
			}
			if ok {
				shift = k * months
			}
		} else if months >= 12 && !strings.Contains(from, a.Format("2006")) && !strings.Contains(name, addMonths(a, shift).Format("2006")) {
			continue // a sheet with a check for the year, not the year's sheet
		}
		// As many as the command moves.
		of, n, more := periodMoved(s.dated(), shift), 0, ""
		for _, r := range s.dated() {
			if r.of(of) {
				n++
			}
		}
		if n > 1 {
			more = fmt.Sprintf(", and %d more such", n-1)
		}
		f.moved[strings.ToLower(name)], f.movedOf[strings.ToLower(name)] = shift, of
		f.Left = append(f.Left, Unfinished{
			What:     fmt.Sprintf("%s has the dates of the sheet it was copied from in its rules (%s: %s%s); for %s", grid.QuoteSheet(name), l.where, periodName(a, b), more, periodName(addMonths(a, shift), addMonths(b, shift))),
			Commands: [][]string{{"sheet", "redate", "", bareSheet(name), "--months", strconv.Itoa(shift)}},
		})
	}
}

func periodName(a, b time.Time) string { return a.Format(isoDay) + " to " + b.Format(isoDay) }

// periodOf is how many periods on from a rule's own all the days are.
func periodOf(a, b time.Time, months int, days []time.Time) (int, bool) {
	for _, k := range []int{0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, -1, -2, -3, -4, -5, -6} {
		lo, hi := addMonths(a, k*months), addMonths(b, k*months)
		if !slices.ContainsFunc(days, func(d time.Time) bool { return d.Before(lo) || d.After(hi) }) {
			return k, true
		}
	}
	return 0, false
}

type datedRule struct {
	where, body string
	days        []time.Time
	sides       []byte // of each day the rule takes, without it (see has)
}

// of tells whether every day a rule names is a period's.
func (d datedRule) of(p period) bool {
	for i, x := range d.days {
		if !p.has(x, d.sides[i]) {
			return false
		}
	}
	return true
}

func (d datedRule) key() string { return d.where + "\x00" + d.body }

// dated lists a sheet's rules that name days.
func (s *sheetLines) dated() []datedRule {
	var out []datedRule
	take := func(where, op string, fs []string, serials bool) {
		d := datedRule{where: where, body: strings.Join(fs, "|")}
		var days []time.Time
		for _, x := range fs {
			if t, ok := s.book.epoch.aDay(x, serials); ok {
				days, d.sides = append(days, t), append(d.sides, opSide(op))
				continue
			}
			for _, m := range dateLit.FindAllStringIndex(x, -1) {
				if t, ok := s.book.epoch.aDay(x[m[0]:m[1]], false); ok {
					days, d.sides = append(days, t), append(d.sides, sideOf(x, m[0], m[1], op))
				}
			}
		}
		if d.days = days; len(days) > 0 {
			out = append(out, d)
		}
	}
	for _, r := range validationsIn(string(s.tail)) {
		take(r.where, r.op, r.formulas, r.typ == "date")
	}
	for _, m := range condTag.FindAllStringSubmatch(string(s.tail), -1) {
		where := attrsOf("<c " + m[1] + ">")["sqref"]
		for _, rule := range cfRuleEl.FindAllStringSubmatch(m[2], -1) {
			a := attrsOf("<r " + rule[1] + ">")
			take(where, a["operator"], formulasOf(rule[2]), a["type"] == "cellIs" && s.dateCells(where))
		}
	}
	return out
}

// dateCells tells whether a range's cells show dates.
func (s *sheetLines) dateCells(where string) bool {
	rs := sqrefRanges(where)
	if len(rs) == 0 {
		return false
	}
	c := s.cell(rs[0].R1, rs[0].C1)
	k := grid.ClassifyFormat(s.book.x.code(c.style)).Kind
	return k == grid.Date || k == grid.DateTime
}

// daysIn are the days in the first range of a rule.
func (f *finisher) daysIn(s *sheetLines, where string) []time.Time {
	var out []time.Time
	for _, r := range sqrefRanges(where) {
		for row := r.R1; row <= min(r.R2, s.final); row++ {
			for col := r.C1; col <= min(r.C2, r.C1+20); col++ {
				if c := s.cell(row, col); c.kind == grid.Number && s.book.epoch.aDate(c.num) {
					out = append(out, s.book.epoch.day(c.num))
				}
			}
		}
	}
	return out
}

// refused finds cells written that their own validation refuses, which Excel
// does not look at when a program writes them.
func (f *finisher) refused() {
	type rule struct {
		lineRule
		on    []grid.Range
		takes func(row, col int, v lineCell) (ok, known bool)
		cells []AddedCell
		vals  []lineCell
	}
	by := map[string][]AddedCell{}
	var order []string
	for _, c := range f.add.Cells {
		if by[c.Sheet] == nil {
			order = append(order, c.Sheet)
		}
		by[c.Sheet] = append(by[c.Sheet], c)
	}
	slices.Sort(order)
	for _, name := range order {
		s := f.now.sheet(name)
		if s == nil || !bytes.Contains(s.tail, []byte("dataValidation")) {
			continue
		}
		var rules []*rule
		for _, r := range validationsIn(string(s.tail)) {
			if r.strict {
				rules = append(rules, &rule{lineRule: r, on: sqrefRanges(r.where)})
			}
		}
		// One dropdown per row need not mean testing each cell against
		// all of them. As before, take the first in file order on overlap.
		index := newDepIndex()
		for i, r := range rules {
			for _, area := range r.on {
				index.add(i, "", area)
			}
		}
		index.ready()
		for _, c := range by[name] {
			first := len(rules)
			index.readersOf(cellKey{"", c.Row, c.Col}, func(i int) { first = min(first, i) })
			if first == len(rules) {
				continue
			}
			r := rules[first]
			v := s.cell(c.Row, c.Col)
			if v.blank() || v.formula != "" {
				continue
			}
			if r.takes == nil {
				r.takes = f.taker(s, r.lineRule, r.on[0])
			}
			if ok, known := r.takes(c.Row, c.Col, v); known && !ok {
				r.cells, r.vals = append(r.cells, c), append(r.vals, v)
			}
		}
		for _, r := range rules {
			if len(r.cells) > 0 {
				f.sayRefused(s, r.lineRule, r.cells, r.vals)
			}
		}
	}
}

// listItems are the items of a dropdown; false when they are not known.
func (f *finisher) listItems(s *sheetLines, src string) ([]lineCell, bool) {
	var out []lineCell
	if strings.HasPrefix(src, `"`) {
		for _, x := range strings.Split(strings.Trim(src, `"`), ",") {
			out = append(out, lineCell{kind: grid.Text, text: strings.TrimSpace(x)})
		}
		return out, true
	}
	for _, fe := range f.fs {
		if fe.Kind == FeatureName && strings.EqualFold(fe.Where, src) && (fe.Sheet == "" || strings.EqualFold(fe.Sheet, s.name)) {
			src = fe.What
		}
	}
	if !strings.Contains(src, "!") {
		src = grid.QuoteSheet(s.name) + "!" + src
	}
	sheet, r, ok := chartArea(src)
	from := f.now.sheet(sheet)
	if !ok || from == nil || r.Rows() > 1 && r.Cols() > 1 {
		return nil, false
	}
	for row := r.R1; row <= min(r.R2, from.final+1); row++ { // one blank stands for all
		for col := r.C1; col <= r.C2; col++ {
			out = append(out, from.cell(row, col))
		}
	}
	return out, true
}

// taker tells of values whether a rule lets them in; known is false where
// that hangs on more than the value. first is where the rule begins, which
// its relative references are written for.
func (f *finisher) taker(s *sheetLines, r lineRule, first grid.Range) func(row, col int, v lineCell) (ok, known bool) {
	unknown := func(int, int, lineCell) (bool, bool) { return false, false }
	if r.typ == "list" {
		items, known := f.listItems(s, r.formulas[0])
		if !known {
			return unknown
		}
		typed := strings.HasPrefix(r.formulas[0], `"`)
		texts, folded, nums, any := map[string]bool{}, map[string]bool{}, map[float64]bool{}, false
		for _, x := range items {
			switch {
			case x.blank():
				any = any || !typed && !r.noBlank // a blank in the list lets anything in
			case x.kind == grid.Number:
				nums[x.num] = true
			case x.kind == grid.Text:
				texts[x.text], folded[strings.ToLower(x.text)] = true, true
			}
		}
		return func(_, _ int, v lineCell) (ok, known bool) {
			switch {
			case any:
				return true, true
			case v.kind == grid.Number:
				return nums[v.num] || typed && texts[num(v.num)], true
			case v.kind == grid.Text:
				return texts[v.text] || !typed && folded[strings.ToLower(v.text)], true
			}
			return false, false
		}
	}
	// A limit is written out, or is what one cell holds.
	limit := func(x string) func(row, col int) (float64, bool) {
		x = strings.TrimSpace(x)
		if d, ok := s.book.epoch.aDay(x, false); ok {
			return func(int, int) (float64, bool) { return s.book.epoch.serial(d), true }
		}
		if n, err := strconv.ParseFloat(x, 64); err == nil {
			return func(int, int) (float64, bool) { return n, true }
		}
		if refs := formula.Refs(x); len(refs) == 1 && refs[0].Range.Rows() == 1 && refs[0].Range.Cols() == 1 && !strings.ContainsAny(x, "(+*/^&<>=%{ ") && !strings.Contains(x[1:], "-") {
			return func(row, col int) (float64, bool) {
				at := formula.Refs(formula.Shift(x, row-first.R1, col-first.C1))
				if len(at) != 1 {
					return 0, false
				}
				from := s
				if at[0].Sheet != "" {
					from = f.now.sheet(at[0].Sheet)
				}
				if from == nil {
					return 0, false
				}
				c := from.cell(at[0].Range.R1, at[0].Range.C1)
				return c.num, c.kind == grid.Number
			}
		}
		return func(int, int) (float64, bool) { return 0, false }
	}
	var limits []func(row, col int) (float64, bool)
	for _, x := range r.formulas[:min(2, len(r.formulas))] {
		limits = append(limits, limit(x))
	}
	two := r.op == "between" || r.op == "notBetween"
	if two && len(limits) < 2 {
		return unknown
	}
	return func(row, col int, v lineCell) (ok, known bool) {
		n := v.num
		switch r.typ {
		case "whole", "decimal", "date", "time":
			if v.kind != grid.Number {
				return false, v.kind == grid.Text
			}
			if r.typ == "whole" && n != math.Trunc(n) {
				return false, true
			}
		case "textLength":
			if v.kind != grid.Text {
				return false, false
			}
			n = float64(len([]rune(v.text)))
		default:
			return false, false
		}
		a, known := limits[0](row, col)
		if !known {
			return false, false
		}
		if two {
			b, known := limits[1](row, col)
			return (n >= min(a, b) && n <= max(a, b)) == (r.op == "between"), known
		}
		switch r.op {
		case "equal":
			return n == a, true
		case "notEqual":
			return n != a, true
		case "lessThan":
			return n < a, true
		case "lessThanOrEqual":
			return n <= a, true
		case "greaterThan":
			return n > a, true
		case "greaterThanOrEqual":
			return n >= a, true
		}
		return false, false
	}
}

func (f *finisher) sayRefused(s *sheetLines, r lineRule, cells []AddedCell, vals []lineCell) {
	day := s.book.epoch
	// A limit in a cell is written for the first cell of the rule's.
	if on := sqrefRanges(r.where); len(on) > 0 && len(cells) > 0 {
		row, col := on[0].R1, on[0].C1
		for _, x := range on {
			row, col = min(row, x.R1), min(col, x.C1)
		}
		r.formulas = slices.Clone(r.formulas)
		for i, x := range r.formulas {
			r.formulas[i] = formula.Shift(x, cells[0].Row-row, cells[0].Col-col)
		}
	}
	// On a sheet copied just now, what its checks take once their dates are
	// moved, which is said with the sheet, is right.
	if n := f.moved[strings.ToLower(s.name)]; n != 0 && r.typ == "date" && r.op == "between" && len(r.formulas) > 1 {
		a, ok1 := day.aDay(r.formulas[0], true)
		b, ok2 := day.aDay(r.formulas[1], true)
		var cs []AddedCell
		var vs []lineCell
		for i, v := range vals {
			of := f.movedOf[strings.ToLower(s.name)]
			if d := day.day(v.num); ok1 && ok2 && of.has(a, 0) && of.has(b, 0) && v.kind == grid.Number && !d.Before(addMonths(a, n)) && !d.After(addMonths(b, n)) {
				continue
			}
			cs, vs = append(cs, cells[i]), append(vs, v)
		}
		if cells, vals = cs, vs; len(cells) == 0 {
			return
		}
	}
	first := grid.FormatRef(s.name, grid.Range{R1: cells[0].Row, C1: cells[0].Col, R2: cells[0].Row, C2: cells[0].Col})
	shows := vals[0].text
	if vals[0].kind == grid.Number {
		shows = num(vals[0].num)
		if r.typ == "date" && day.aDate(vals[0].num) {
			shows = day.day(vals[0].num).Format(isoDay)
		}
	}
	more := ""
	if len(cells) > 1 {
		more = fmt.Sprintf(" and %d more", len(cells)-1)
	}
	// A number written as text (--raw, or into a cell formatted as text).
	if r.typ != "list" && r.typ != "textLength" && !slices.ContainsFunc(vals, func(v lineCell) bool {
		_, err := strconv.ParseFloat(v.text, 64)
		return v.kind != grid.Text || err != nil
	}) {
		var cmds [][]string
		cmd := []string{"set", ""}
		for i, c := range cells[:min(len(cells), codesListed)] {
			at := grid.FormatRef(s.name, grid.Range{R1: c.Row, C1: c.Col, R2: c.Row, C2: c.Col})
			cmd = append(cmd, at, vals[i].text)
			if s.book.x.code(vals[i].style) == "@" { // what is typed there is text
				cmds = append(cmds, []string{"style", "", at, "format=General"})
			}
		}
		are := "is text, where its check takes a number"
		if len(cells) > 1 {
			are = "are text, where their check takes numbers"
		}
		if len(cells) > codesListed {
			are += fmt.Sprintf("; the first %d", codesListed)
		}
		f.give(Unfinished{What: fmt.Sprintf("%s%s (%s) %s", first, more, shows, are), Commands: append(cmds, cmd)})
		return
	}
	bound := func(i int) string {
		if t, ok := day.aDay(r.formulas[i], r.typ == "date"); ok {
			return t.Format(isoDay)
		}
		if n, err := strconv.ParseFloat(r.formulas[i], 64); err == nil && r.typ == "date" && n > 0 && n <= 2958465 {
			return day.day(n).Format(isoDay)
		}
		return r.formulas[i]
	}
	kinds := map[string]string{"whole": "whole", "decimal": "number", "date": "date", "time": "time", "textLength": "length"}
	ops := map[string]string{"lessThan": "<", "lessThanOrEqual": "<=", "greaterThan": ">", "greaterThanOrEqual": ">=", "equal": "=", "notEqual": "<>"}
	says := ""
	switch {
	case r.typ == "list":
		says = "a list it is not in"
		if !strings.HasPrefix(r.formulas[0], `"`) {
			// The line under the list says it, or the value is a slip.
			for _, o := range f.Left {
				if strings.Contains(o.What, "dropdown of "+grid.QuoteSheet(s.name)+"!") || strings.Contains(o.What, "outside the name "+r.formulas[0]+" ") {
					return
				}
			}
		}
		says += ", " + r.formulas[0]
	case (r.op == "between" || r.op == "notBetween") && len(r.formulas) > 1:
		says = kinds[r.typ] + " " + bound(0) + " to " + bound(1)
		if r.op == "notBetween" {
			says = kinds[r.typ] + " not " + bound(0) + " to " + bound(1)
		}
	default:
		says = kinds[r.typ] + " " + ops[r.op] + " " + bound(0)
	}
	are, give := "is not what its check takes", "give it a value the check takes, or ask before changing the check"
	if len(cells) > 1 {
		are, give = "are not what their check takes", "give them values the check takes, or ask before changing the check"
	}
	f.Check = append(f.Check, fmt.Sprintf("%s%s (%s) %s (%s): %s", first, more, shows, are, says, give))
}

func num(f float64) string { return strconv.FormatFloat(f, 'f', -1, 64) }
