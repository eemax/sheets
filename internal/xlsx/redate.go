package xlsx

import (
	"bytes"
	"cmp"
	"fmt"
	"html"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/grid"
)

// Redated is a rule whose dates moved.
type Redated struct {
	Range string `json:"range"`
	Was   string `json:"was"`
	Now   string `json:"now,omitempty"`
}

// RedateResult is what Redate did: the file, and the rules.
type RedateResult struct {
	Before, After []byte
	Sheet         string
	Rules         []Redated
	// Messages of validations that named the month, and what they say now.
	Messages []Redated
	// Left are the rules with dates of another time, which stay.
	Left []Redated
	// Says are the messages that still name a date or month.
	Says []string
}

// Redate moves the days that a sheet's validations and conditional formats
// have written out by whole months, the last of a month to the last of
// another: April's sheet, copied from March's, then checks April's dates. Only
// rules of the month (quarter) move, not one that names other days.
// Rules that read a cell, and the cells, stay.
func Redate(path, sheet string, months int, dryRun bool) (*RedateResult, error) {
	data, book, err := readForParts(path)
	if err != nil {
		return nil, err
	}
	l, err := readLines(data)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", path, err)
	}
	defer l.close()
	s := l.sheet(sheet)
	if s == nil {
		if _, ok := l.parts[sheet]; ok {
			return nil, fmt.Errorf("%s has no rules", grid.QuoteSheet(sheet))
		}
		return nil, fmt.Errorf("sheet %q not found (sheets: %s)", sheet, strings.Join(l.names(), ", "))
	}
	res := &RedateResult{Before: data, Sheet: s.name}
	day := func(d time.Time) time.Time { return addMonths(d, months) }
	of := periodMoved(s.dated(), months)
	var days []time.Time // of the rule read last; nil when it stays
	// formulas moves the days in a rule's formulas and notes it once. A rule
	// that names a day outside the period (hired since 2020, any day of the
	// year) is not of it, and stays.
	formulas := func(el []byte, where string, op string, serials bool) []byte {
		var was, now, found []string
		days = nil
		stays := false
		move := func(d time.Time, side byte) time.Time {
			n := day(d)
			stays = stays || !of.has(d, side)
			found = append(found, d.Format(isoDay))
			was, now, days = append(was, d.Format(isoDay)), append(now, n.Format(isoDay)), append(days, d)
			return n
		}
		out := ruleFormulaEl.ReplaceAllFunc(bytes.Clone(el), func(m []byte) []byte {
			g := ruleFormulaEl.FindSubmatchIndex(m)
			text := html.UnescapeString(string(m[g[4]:g[5]]))
			to := text
			if d, ok := l.epoch.aDay(text, serials); ok && serialIt.MatchString(strings.TrimSpace(text)) {
				to = strconv.Itoa(int(l.epoch.serial(move(d, opSide(op)))))
			} else {
				to = l.epoch.redate(text, op, move)
			}
			if to == text {
				return m
			}
			return append(append(append([]byte{}, m[:g[4]]...), xmlEscape(to)...), m[g[5]:]...)
		})
		switch {
		case len(was) == 0:
			return el
		case stays:
			days = nil
			res.Left = append(res.Left, Redated{Range: where, Was: strings.Join(found, " to ")})
			return el
		}
		res.Rules = append(res.Rules, Redated{where, strings.Join(was, " to "), strings.Join(now, " to ")})
		return out
	}
	validation := func(el []byte, where string) []byte {
		a := attrsOf(string(el[:bytes.IndexByte(el, '>')+1]))
		out := formulas(el, where, a["operator"], a["type"] == "date")
		if days == nil {
			return out
		}
		tag := out[:bytes.IndexByte(out, '>')]
		rest := out[len(tag):]
		for _, k := range []string{"promptTitle", "prompt", "errorTitle", "error"} {
			t := html.UnescapeString(a[k])
			if t == "" {
				continue
			}
			old, to := []byte(" "+k+`="`+a[k]+`"`), redateText(t, days, day)
			if to != t && bytes.Contains(tag, old) {
				tag = bytes.Replace(tag, old, []byte(" "+k+`="`+string(xmlEscape(to))+`"`), 1)
				res.Messages = append(res.Messages, Redated{where, t, to})
			} else if namesTime(t) {
				res.Says = append(res.Says, t)
			}
		}
		return slices.Concat(tag, rest)
	}
	tail := validationEl.ReplaceAllFunc(s.tail, func(el []byte) []byte {
		return validation(el, attrsOf(string(el[:bytes.IndexByte(el, '>')+1]))["sqref"])
	})
	tail = condTag.ReplaceAllFunc(tail, func(blk []byte) []byte {
		where := attrsOf(string(blk[:bytes.IndexByte(blk, '>')+1]))["sqref"]
		return cfRuleEl.ReplaceAllFunc(blk, func(el []byte) []byte {
			a := attrsOf(string(el[:bytes.IndexByte(el, '>')+1]))
			return formulas(el, where, a["operator"], a["type"] == "cellIs" && s.dateCells(where))
		})
	})
	tail = x14Validation.ReplaceAllFunc(tail, func(el []byte) []byte {
		where := ""
		if sq := x14Sqref.FindSubmatch(el); sq != nil {
			where = strings.TrimSpace(string(sq[1]))
		}
		return validation(el, where)
	})
	if len(res.Rules) == 0 {
		return nil, fmt.Errorf("no rule of %s has a date written in it", grid.QuoteSheet(s.name))
	}
	for _, rule := range res.Rules {
		for _, r := range sqrefRanges(rule.Range) {
			if err := checkPivot(book.Sheet(s.name), nil, r); err != nil {
				return nil, err
			}
		}
	}
	parts := l.withTail(s, tail)
	// What sheets keeps of the rules cond made, for fmt to put back.
	wbPath, _, _, err := l.p.workbookParts()
	if err != nil {
		return nil, err
	}
	wb, err := l.p.raw(wbPath)
	if err != nil {
		return nil, err
	}
	recs, _, err := rawRecords(data)
	if err != nil {
		return nil, err
	}
	for _, r := range recs {
		if r.Kind != "cond" || !strings.EqualFold(r.Sheet, s.name) {
			continue
		}
		i := bytes.Index(wb, []byte(`name="`+r.name+`"`))
		if i < 0 {
			continue
		}
		end := i + bytes.IndexByte(wb[i:], '>')
		tag, stays := wb[i:end], false
		move := func(d time.Time, side byte) time.Time {
			stays = stays || !of.has(d, side)
			return day(d)
		}
		said := string(tag)
		tag = []byte(replaceAt(anyISO, said, func(i, j int) string {
			d, err := time.Parse(isoDay, said[i:j])
			if err != nil {
				return said[i:j]
			}
			return move(d, sideAt(said, i, j)).Format(isoDay)
		}))
		tag = []byte(l.epoch.redate(string(tag), "", move))
		if stays {
			continue
		}
		wb = append(append(append([]byte{}, wb[:i]...), tag...), wb[end:]...)
	}
	parts[strings.ToLower(wbPath)] = wb
	// A rule's dates change no result: what the stamp vouched for still holds.
	if st := l.p.stamped(); st != nil && !st.early {
		if err := l.p.restamp(parts, st.unsure); err != nil {
			return nil, err
		}
	}
	res.After, err = l.p.saveParts(path, data, parts, dryRun)
	return res, err
}

// redate moves the days a formula writes out as DATE(2026,3,1). op is the
// operator of the rule whose bound the formula is, "" for a formula of its own.
func (e epoch) redate(f, op string, move func(time.Time, byte) time.Time) string {
	return replaceAt(dateLit, f, func(i, j int) string {
		d, ok := e.aDay(f[i:j], false)
		if !ok {
			return f[i:j]
		}
		n := move(d, sideOf(f, i, j, op))
		return fmt.Sprintf("DATE(%d,%d,%d)", n.Year(), n.Month(), n.Day())
	})
}

// period is the time a sheet's rules are of: its month, or quarter, or year.
type period struct {
	a, b time.Time
	ok   bool
}

// has tells whether a day a rule names is the period's: one of its days, or
// the one right before it for days after that ('>': > 28 February is March), or
// right after it for days before that ('<': < 1 April).
func (p period) has(d time.Time, side byte) bool {
	a, b := p.a, p.b
	switch side {
	case '>':
		a = a.AddDate(0, 0, -1)
	case '<':
		b = b.AddDate(0, 0, 1)
	}
	return p.ok && !d.Before(a) && !d.After(b)
}

// opSide is the side of its bound a rule with an operator takes, without it.
func opSide(op string) byte {
	switch op {
	case "greaterThan":
		return '>'
	case "lessThan":
		return '<'
	}
	return 0
}

// sideOf is the side of the day at f[i:j] a rule's formula takes: by the rule's
// operator where the day is all of it, or the comparison it stands in.
func sideOf(f string, i, j int, op string) byte {
	if strings.TrimSpace(f) == f[i:j] {
		return opSide(op)
	}
	return sideAt(f, i, j)
}

var sideText = strings.NewReplacer("&gt;", ">", "&lt;", "<", "&quot;", "", "&#34;", "", `"`, "", "'", "", " ", "")

// sideAt reads the comparison beside the day at f[i:j]: A2>DATE(2026,2,28), or
// DATE(2026,2,28)<A2.
func sideAt(f string, i, j int) byte {
	before, after := sideText.Replace(f[:i]), sideText.Replace(f[j:])
	switch {
	case strings.HasSuffix(before, "<>") || strings.HasPrefix(after, "<>"):
	case strings.HasSuffix(before, ">"), strings.HasPrefix(after, "<") && !strings.HasPrefix(after, "<="):
		return '>'
	case strings.HasSuffix(before, "<"), strings.HasPrefix(after, ">") && !strings.HasPrefix(after, ">="):
		return '<'
	}
	return 0
}

// replaceAt puts what to gives for each match, by its place, in its stead.
func replaceAt(re *regexp.Regexp, s string, to func(i, j int) string) string {
	var out strings.Builder
	at := 0
	for _, m := range re.FindAllStringIndex(s, -1) {
		out.WriteString(s[at:m[0]] + to(m[0], m[1]))
		at = m[1]
	}
	return out.String() + s[at:]
}

// spans are the periods a sheet's rules name, from one day to another, the
// shortest first: whole months, or where no rule has those, any days.
func spans(ds []datedRule) (out []period) {
	whole := false
	for _, d := range ds {
		if len(d.days) != 2 {
			continue
		}
		p := period{d.days[0], d.days[1], true}
		if n := p.b.Sub(p.a).Hours() / 24; n < 0 || n > 370 || slices.Contains(out, p) {
			continue
		}
		whole = whole || spanMonths(p.a, p.b) > 0
		out = append(out, p)
	}
	if whole {
		out = slices.DeleteFunc(out, func(p period) bool { return spanMonths(p.a, p.b) == 0 })
	}
	slices.SortStableFunc(out, func(a, b period) int { return cmp.Compare(a.b.Sub(a.a), b.b.Sub(b.a)) })
	return out
}

// periodMoved is the period that moving by months is of: the longest that
// goes into them whole (a quarter by 3, not the month of it a rule marks),
// or the shortest there is; with no rule from one day to another, the month of
// the latest day named.
func periodMoved(ds []datedRule, months int) period {
	all := spans(ds)
	for _, p := range slices.Backward(all) {
		if n := spanMonths(p.a, p.b); n > 0 && months%n == 0 {
			return p
		}
	}
	if len(all) > 0 {
		return all[0]
	}
	last := time.Time{}
	for _, d := range ds {
		for _, x := range d.days {
			if x.After(last) {
				last = x
			}
		}
	}
	a := time.Date(last.Year(), last.Month(), 1, 0, 0, 0, 0, time.UTC)
	return period{a, a.AddDate(0, 1, -1), !last.IsZero()}
}

var (
	timeWord  = regexp.MustCompile(`\d{4}-\d{2}-\d{2}|Q[1-4]\b|\pL+|\d+`)
	monthsSv  = []string{"januari", "februari", "mars", "april", "maj", "juni", "juli", "augusti", "september", "oktober", "november", "december"}
	numbered  = regexp.MustCompile(`\d\s*[/.:]\s*\d`)
	betweenOK = regexp.MustCompile(`^(?:st|nd|rd|th)?\s*(?:to|till|and|och|-|–|—|,)?\s*$`)
)

// monthNames are the ways a month is written: in English, and in Swedish,
// which writes it small.
func monthNames(d time.Time) []string {
	out := []string{d.Month().String(), monthsSv[d.Month()-1], d.Format("Jan")}
	if d.Month() == time.May { // short, it is the whole name
		out = out[:2]
	}
	return out
}

// redateText puts the new dates in a message that names a rule's old ones: a
// day written out, a month by its name, the month's last day beside it, a
// quarter (Q2), a year. What it cannot place whole stays as it was: a message
// half moved says a time that is no one's.
func redateText(t string, days []time.Time, day func(time.Time) time.Time) string {
	if numbered.MatchString(t) { // 31/3
		return t
	}
	words, clash := map[string]string{}, false
	put := func(from, to string) {
		if o, ok := words[from]; ok && o != to {
			clash = true
		}
		words[from] = to
	}
	quarter := func(d time.Time) string { return "Q" + strconv.Itoa(int(d.Month()+2)/3) }
	month := map[string]bool{}   // the words that name one
	dayNo := map[string]string{} // and the days of it that change
	for _, d := range days {
		n := day(d)
		put(strconv.Itoa(d.Year()), strconv.Itoa(n.Year()))
		put(d.Format(isoDay), n.Format(isoDay))
		to := monthNames(n)
		for i, w := range monthNames(d) {
			if i == 2 && len(to) < 3 {
				to = append(to, "May")
			}
			put(w, to[i])
			month[w] = true
		}
		if len(days) == 2 && spanMonths(days[0], days[1]) == 3 && d.Month()%3 == 1 && n.Month()%3 == 1 {
			put(quarter(d), quarter(n))
		}
		if a, b := strconv.Itoa(d.Day()), strconv.Itoa(n.Day()); a != b {
			dayNo[a] = b
		}
	}
	at := timeWord.FindAllStringIndex(t, -1)
	word := func(i int) string { return t[at[i][0]:at[i][1]] }
	// beside tells whether a number is a day of a month named next to it, with
	// other days of it in between: 1 to 31 March, March 1-31.
	beside := func(i int) bool {
		for _, step := range []int{-1, 1} {
			for j := i + step; j >= 0 && j < len(at); j += step {
				gap := t[at[min(j, j-step)][1]:at[max(j, j-step)][0]]
				w := word(j)
				if month[w] && strings.TrimSpace(gap) == "" {
					return true
				}
				n, err := strconv.Atoi(w)
				if !(err == nil && n <= 31 || betweenOK.MatchString(w)) || !betweenOK.MatchString(gap) {
					break
				}
			}
		}
		return false
	}
	var out strings.Builder
	from := 0
	for i := range at {
		w := word(i)
		to, ok := words[w]
		if n, isDay := dayNo[w]; !ok && isDay {
			if !beside(i) {
				return t // a day, or a number of something
			}
			if at[i][1] < len(t) && strings.ContainsRune("snrt", rune(t[at[i][1]])) {
				return t // 31st
			}
			to, ok = n, true
		}
		if !ok {
			if namesTime(w) {
				return t // another time than the rule's
			}
			continue
		}
		out.WriteString(t[from:at[i][0]] + to)
		from = at[i][1]
	}
	if clash {
		return t
	}
	return out.String() + t[from:]
}

// namesTime tells whether a text names a year, a day or a month.
func namesTime(t string) bool {
	if anyISO.MatchString(t) {
		return true
	}
	for _, w := range strings.FieldsFunc(strings.ToLower(t), func(r rune) bool { return !(r >= 'a' && r <= 'z' || r >= '0' && r <= '9') }) {
		if len(w) == 4 && (strings.HasPrefix(w, "19") || strings.HasPrefix(w, "20")) || len(w) == 2 && w[0] == 'q' && w[1] >= '1' && w[1] <= '4' {
			return true
		}
		for m := time.January; m <= time.December; m++ {
			if n := strings.ToLower(m.String()); w == n || w == monthsSv[m-1] || w == n[:3] && w != "may" && w != "mar" {
				return true
			}
		}
	}
	return false
}
