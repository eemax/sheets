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

// flags are what sheets validate needs to keep of a rule.
func (r lineRule) flags() []string {
	var out []string
	if r.prompt != "" {
		out = append(out, "--prompt", r.prompt)
	}
	if r.msg != "" {
		out = append(out, "--error", r.msg)
	}
	return out
}

var (
	dateLit  = regexp.MustCompile(`(?i)\bDATE\((\d{4}),\s*(\d{1,2}),\s*(\d{1,2})\)`)
	serialIt = regexp.MustCompile(`^\d{5}$`)
	anyISO   = regexp.MustCompile(`\b\d{4}-\d{2}-\d{2}\b`)
)

// aDay reads a rule's bound that is a date written out.
func aDay(s string, serials bool) (time.Time, bool) {
	s = strings.TrimSpace(s)
	if m := dateLit.FindStringSubmatch(s); m != nil && len(m[0]) == len(s) {
		y, _ := strconv.Atoi(m[1])
		mo, _ := strconv.Atoi(m[2])
		d, _ := strconv.Atoi(m[3])
		return time.Date(y, time.Month(mo), d, 0, 0, 0, 0, time.UTC), true
	}
	if serials && serialIt.MatchString(s) {
		n, _ := strconv.Atoi(s)
		if aDate(float64(n)) {
			return dayOf(float64(n)), true
		}
	}
	return time.Time{}, false
}

// aDate tells whether a number is likely meant as a day: 1970 to 2099.
func aDate(n float64) bool { return n > 25569 && n < 73051 }

func dayOf(n float64) time.Time {
	return time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC).AddDate(0, 0, int(math.Floor(n)))
}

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
		type limit struct {
			where, body string
			a, b        time.Time
		}
		var found []limit
		others := map[string]string{} // what the sheets that were there say, and which
		for _, n := range f.was.names() {
			if w := f.was.sheet(n); w != nil {
				for _, l := range f.dated(w) {
					others[l.key()] = n
				}
			}
		}
		for _, l := range f.dated(s) {
			// A floor or a ceiling (from 2022 on) is not of one month.
			if span := l.b.Sub(l.a).Hours() / 24; others[l.key()] != "" && !l.b.IsZero() && span >= 0 && span <= 370 {
				found = append(found, limit{l.where, l.body, l.a, l.b})
			}
		}
		if len(found) == 0 {
			continue
		}
		l := found[0]
		months := spanMonths(l.a, l.b)
		if months == 0 {
			months = 1
		}
		shift := months
		from := others[datedRule{where: l.where, body: l.body}.key()]
		if in := f.daysIn(s, l.where); len(in) > 0 && !slices.Equal(in, f.daysIn(f.was.sheet(from), l.where)) {
			k, ok := periodOf(l.a, l.b, months, in)
			if ok && k == 0 {
				continue // it is of the same time
			}
			if ok {
				shift = k * months
			}
		}
		more := ""
		if len(found) > 1 {
			more = fmt.Sprintf(", and %d more such", len(found)-1)
		}
		says := l.a.Format(isoDay)
		if !l.b.IsZero() {
			says += " to " + l.b.Format(isoDay)
		}
		f.out = append(f.out, Unfinished{
			What:     fmt.Sprintf("%s has the dates of the sheet it was copied from in its rules (%s: %s%s); for %s", grid.QuoteSheet(name), l.where, says, more, periodName(addMonths(l.a, shift), addMonths(lastOf(l.a, l.b), shift))),
			Commands: [][]string{{"sheet", "redate", "", name, "--months", strconv.Itoa(shift)}},
		})
	}
}

func lastOf(a, b time.Time) time.Time {
	if b.IsZero() {
		return a
	}
	return b
}

func periodName(a, b time.Time) string { return a.Format(isoDay) + " to " + b.Format(isoDay) }

// periodOf is how many periods on from a rule's own all the days are.
func periodOf(a, b time.Time, months int, days []time.Time) (int, bool) {
	for _, k := range []int{0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, -1, -2, -3, -4, -5, -6} {
		lo, hi := addMonths(a, k*months), addMonths(lastOf(a, b), k*months)
		if !slices.ContainsFunc(days, func(d time.Time) bool { return d.Before(lo) || d.After(hi) }) {
			return k, true
		}
	}
	return 0, false
}

type datedRule struct {
	where, body string
	a, b        time.Time
}

func (d datedRule) key() string { return d.where + "\x00" + d.body }

// dated lists a sheet's rules that name days.
func (f *finisher) dated(s *sheetLines) []datedRule {
	var out []datedRule
	take := func(where string, fs []string, serials bool) {
		d := datedRule{where: where, body: strings.Join(fs, "|")}
		var days []time.Time
		for _, x := range fs {
			if t, ok := aDay(x, serials); ok {
				days = append(days, t)
				continue
			}
			for _, m := range dateLit.FindAllString(x, -1) {
				if t, ok := aDay(m, false); ok {
					days = append(days, t)
				}
			}
		}
		if len(days) == 0 {
			return
		}
		d.a = days[0]
		if len(days) > 1 {
			d.b = days[1]
		}
		out = append(out, d)
	}
	for _, r := range validationsIn(string(s.tail)) {
		take(r.where, r.formulas, r.typ == "date")
	}
	for _, m := range condTag.FindAllStringSubmatch(string(s.tail), -1) {
		where := attrsOf("<c " + m[1] + ">")["sqref"]
		for _, rule := range cfRuleEl.FindAllStringSubmatch(m[2], -1) {
			take(where, formulasOf(rule[2]), attrsOf("<r " + rule[1] + ">")["type"] == "cellIs" && s.dateCells(where))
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
		for row := r.R1; row <= min(r.R2, s.final, r.R1+linesAcross); row++ {
			for col := r.C1; col <= min(r.C2, r.C1+20); col++ {
				if c := s.cell(row, col); c.kind == grid.Number && aDate(c.num) {
					out = append(out, dayOf(c.num))
				}
			}
		}
	}
	return out
}

// refused finds cells written that their own validation refuses, which Excel
// does not look at when a program writes them.
func (f *finisher) refused() {
	type bad struct {
		rule  int
		cells []AddedCell
		vals  []lineCell
	}
	by := map[string][]AddedCell{}
	var order []string
	for i, c := range f.add.Cells {
		if i == maxNewCells {
			break
		}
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
		rules := validationsIn(string(s.tail))
		found := map[int]*bad{}
		for _, c := range by[name] {
			v := s.cell(c.Row, c.Col)
			if v.blank() || v.formula != "" {
				continue
			}
			for i, r := range rules {
				if !r.strict || !slices.ContainsFunc(sqrefRanges(r.where), func(x grid.Range) bool { return x.Contains(c.Row, c.Col) }) {
					continue
				}
				if ok, known := f.takes(s, r, v); known && !ok {
					if found[i] == nil {
						found[i] = &bad{rule: i}
					}
					found[i].cells, found[i].vals = append(found[i].cells, c), append(found[i].vals, v)
				}
				break
			}
		}
		for i := range rules {
			if b := found[i]; b != nil {
				f.sayRefused(s, rules[i], b.cells, b.vals)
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
	if !ok || from == nil || r.Rows()*r.Cols() > maxNewCells {
		return nil, false
	}
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			out = append(out, from.cell(row, col))
		}
	}
	return out, true
}

// takes tells whether a rule lets a value in; known is false where that
// hangs on more than the value.
func (f *finisher) takes(s *sheetLines, r lineRule, v lineCell) (ok, known bool) {
	if r.typ == "list" {
		items, known := f.listItems(s, r.formulas[0])
		if !known {
			return false, false
		}
		typed := strings.HasPrefix(r.formulas[0], `"`)
		for _, x := range items {
			if x.blank() && !typed && !r.noBlank {
				return true, true // a blank in the list lets anything in
			}
			if v.kind == grid.Number && (x.kind == grid.Number && x.num == v.num || typed && x.text == strconv.FormatFloat(v.num, 'f', -1, 64)) ||
				v.kind == grid.Text && x.kind == grid.Text && (x.text == v.text || !typed && strings.EqualFold(x.text, v.text)) {
				return true, true
			}
		}
		return false, v.kind == grid.Number || v.kind == grid.Text
	}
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
	var lim [2]float64
	for i, x := range r.formulas[:min(2, len(r.formulas))] {
		if d, ok := aDay(x, false); ok {
			lim[i] = d.Sub(time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)).Hours() / 24
			continue
		}
		l, err := strconv.ParseFloat(strings.TrimSpace(x), 64)
		if err != nil {
			return false, false
		}
		lim[i] = l
	}
	switch r.op {
	case "between", "notBetween":
		if len(r.formulas) < 2 {
			return false, false
		}
		return (n >= min(lim[0], lim[1]) && n <= max(lim[0], lim[1])) == (r.op == "between"), true
	case "equal":
		return n == lim[0], true
	case "notEqual":
		return n != lim[0], true
	case "lessThan":
		return n < lim[0], true
	case "lessThanOrEqual":
		return n <= lim[0], true
	case "greaterThan":
		return n > lim[0], true
	case "greaterThanOrEqual":
		return n >= lim[0], true
	}
	return false, false
}

func (f *finisher) sayRefused(s *sheetLines, r lineRule, cells []AddedCell, vals []lineCell) {
	cols := map[int][]int{}
	for _, c := range cells {
		cols[c.Col] = append(cols[c.Col], c.Row)
	}
	first := grid.FormatRef(s.name, grid.Range{R1: cells[0].Row, C1: cells[0].Col, R2: cells[0].Row, C2: cells[0].Col})
	shows := vals[0].text
	if vals[0].kind == grid.Number {
		shows = strconv.FormatFloat(vals[0].num, 'f', -1, 64)
		if r.typ == "date" && aDate(vals[0].num) {
			shows = dayOf(vals[0].num).Format(isoDay)
		}
	}
	more := ""
	if len(cells) > 1 {
		more = fmt.Sprintf(" and %d more", len(cells)-1)
	}
	u := Unfinished{}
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
		f.out = append(f.out, Unfinished{What: fmt.Sprintf("%s%s (%s) %s", first, more, shows, are), Commands: append(cmds, cmd)})
		return
	}
	bound := func(i int) string {
		if t, ok := aDay(r.formulas[i], r.typ == "date"); ok {
			return t.Format(isoDay)
		}
		if n, err := strconv.ParseFloat(r.formulas[i], 64); err == nil && r.typ == "date" && n > 0 && n <= 2958465 {
			return dayOf(n).Format(isoDay)
		}
		return r.formulas[i]
	}
	redo := func(rule ...string) {
		for _, on := range sqrefRanges(r.where) {
			u.Commands = append(u.Commands, append(append([]string{"validate", "", grid.FormatRef(s.name, on)}, rule...), r.flags()...))
		}
	}
	kinds := map[string]string{"whole": "whole", "decimal": "number", "date": "date", "time": "time", "textLength": "length"}
	ops := map[string]string{"lessThan": "<", "lessThanOrEqual": "<=", "greaterThan": ">", "greaterThanOrEqual": ">=", "equal": "=", "notEqual": "<>"}
	says := ""
	switch {
	case r.typ == "list":
		says = "a list it is not in"
		if strings.HasPrefix(r.formulas[0], `"`) {
			items := strings.Trim(r.formulas[0], `"`)
			for _, v := range vals {
				x := v.text
				if v.kind == grid.Number {
					x = strconv.FormatFloat(v.num, 'f', -1, 64)
				}
				if !slices.Contains(strings.Split(items, ","), x) && !strings.Contains(x, ",") {
					items += "," + x
				}
			}
			redo("list", items)
		} else {
			// The line under the list says it, or the value is a slip.
			for _, o := range f.out {
				if strings.Contains(o.What, "dropdown of "+grid.QuoteSheet(s.name)+"!") || strings.Contains(o.What, "outside the name "+r.formulas[0]+" ") {
					return
				}
			}
			u.Commands = [][]string{{"validate", "", grid.QuoteSheet(s.name), "--list"}}
			says += ", " + r.formulas[0]
		}
	case r.op == "between" && len(r.formulas) > 1:
		says = kinds[r.typ] + " " + bound(0) + " to " + bound(1)
		a, ok1 := aDay(r.formulas[0], true)
		b, ok2 := aDay(r.formulas[1], true)
		odd := slices.ContainsFunc(vals, func(v lineCell) bool { return v.kind != grid.Number || r.typ == "date" && !aDate(v.num) })
		if r.typ == "date" && ok1 && ok2 && !odd {
			var days []time.Time
			for _, v := range vals {
				days = append(days, dayOf(v.num))
			}
			if m := spanMonths(a, b); m > 0 {
				if k, ok := periodOf(a, b, m, days); ok && k != 0 {
					for _, o := range f.out {
						if len(o.Commands) > 0 && len(o.Commands[0]) > 3 && o.Commands[0][1] == "redate" && o.Commands[0][3] == s.name {
							return // said with the sheet's other dates
						}
					}
					u.Commands = [][]string{{"sheet", "redate", "", s.name, "--months", strconv.Itoa(k * m)}}
					break
				}
			}
			lo, hi := a, b
			for _, d := range days {
				if d.Before(lo) {
					lo = d
				}
				if d.After(hi) {
					hi = d
				}
			}
			redo("date", "between", lo.Format(isoDay), "and", hi.Format(isoDay))
			break
		}
		if !odd && r.typ != "time" && r.typ != "date" {
			lo, _ := strconv.ParseFloat(r.formulas[0], 64)
			hi, _ := strconv.ParseFloat(r.formulas[1], 64)
			for _, v := range vals {
				lo, hi = min(lo, v.num), max(hi, v.num)
			}
			if r.typ == "whole" && slices.ContainsFunc(vals, func(v lineCell) bool { return v.num != math.Trunc(v.num) }) {
				redo("number", "between", num(lo), "and", num(hi))
			} else {
				redo(kinds[r.typ], "between", num(lo), "and", num(hi))
			}
		}
	default:
		says = kinds[r.typ] + " " + ops[r.op] + " " + bound(0)
	}
	if len(u.Commands) == 0 {
		u.Commands = [][]string{{"validate", "", grid.QuoteSheet(s.name), "--list"}}
	}
	u.What = fmt.Sprintf("%s%s (%s) is not what its check takes (%s); if it is right, change the check", first, more, shows, says)
	if len(cells) > 1 {
		u.What = strings.Replace(u.What, "is not what its check takes", "are not what their check takes", 1)
		u.What = strings.Replace(u.What, "if it is right", "if they are right", 1)
	}
	f.out = append(f.out, u)
}

func num(f float64) string { return strconv.FormatFloat(f, 'f', -1, 64) }
