package engine

import (
	"math"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf8"
)

// What the languages of Excel make of a text a criterion compares: "2.3" is a
// number in English, 2 March in German, and text in French. Which language
// Excel is set to the file does not say. But one language reads both sides,
// so whether they are equal can be known all the same: "1.10" and "2.3" are
// equal in none.
//
// A language is taken as its decimal mark (. or ,) and its order of dates.
// The readings err on the side of too many: any of them may be no reading in
// a language that has the mark and the order, and every text that is not
// certain may be read as text. Two texts are only told apart where no
// reading of one equals one of the other in the same language.

// textRead is what a text may be read as.
type textRead struct {
	text string // folded
	// certain: every language reads the text as the number num.
	certain bool
	num     float64
	// dependent: whether it is a number at all hangs on the language, as
	// readNumber sees it.
	dependent bool
	// any: a date or number not taken apart; it may equal any other.
	any   bool
	nums  [2][]float64 // by decimal mark: "." and ","
	dates [3][]dateRead

	// What equal readings share, to tell most pairs apart at once: a bit of
	// each number, and one of each day of a month, of numbers as serials too.
	numBits  [2]uint64
	numDays  [2]uint32
	dateDays [3]uint32
}

// The orders of dates.
const (
	dayMonth = iota
	monthDay
	yearMonth
)

// dateRead is a date: y is 0 where the text gives no year, and Excel takes
// the one its clock shows; m is 0 where a word is there that may be a month.
type dateRead struct {
	y, m, d int
	time    float64
}

// firstYear is the first year a clock may have shown to an Excel that reads
// xlsx files.
const firstYear = 2007

// noRead is a text that no language reads as a number or date.
var noRead = &textRead{}

// readText gives the readings of a text. They are kept: a criterion meets the
// same texts as the last one did.
func (e *Engine) readText(s string) *textRead {
	r, ok := e.reads[s]
	if !ok {
		if e.reads == nil || len(e.reads) >= 1<<17 {
			e.reads = map[string]*textRead{}
		}
		r = readingsOf(s, e.Date1904)
		e.reads[s] = r
	}
	return r
}

// readNumeric gives a number as a reading: certain in every language.
func readNumeric(n float64, d1904 bool) *textRead {
	r := &textRead{certain: true, num: n}
	r.nums[0], r.nums[1] = []float64{n}, []float64{n}
	r.sign(d1904)
	return r
}

func readingsOf(s string, d1904 bool) *textRead {
	t := strings.TrimSpace(s)
	if n, ok := universalNumberOf(t, false); ok {
		if d1904 && isISODateText(t) {
			n -= epoch1904
		}
		r := readNumeric(n, d1904)
		r.text = foldCase(s)
		return r
	}
	_, _, dependent := readNumberOf(s, false)
	if !dependent && (len(t) > 64 || !strings.ContainsFunc(t, unicode.IsDigit)) {
		return noRead
	}
	r := &textRead{text: foldCase(s), dependent: dependent}
	for i, mark := range []rune{'.', ','} {
		if n, ok := numberMarked(t, mark); ok {
			r.nums[i] = append(r.nums[i], n)
		}
	}
	r.readDates(t)
	if len(r.nums[0])+len(r.nums[1])+len(r.dates[0])+len(r.dates[1])+len(r.dates[2]) == 0 {
		// Digits of other scripts are numbers where that script is used.
		if !dependent && !strings.ContainsFunc(t, func(c rune) bool { return c >= utf8.RuneSelf && unicode.IsDigit(c) }) {
			return noRead
		}
		r.any = true
	}
	r.sign(d1904)
	return r
}

// currencies are written with letters: "5 kr", "CHF 5".
var currencies = []string{"kr.", "kr", "chf", "eur", "usd", "gbp", "sek", "nok", "dkk", "pln", "zł", "kč", "ft", "lei", "лв.", "лв", "р.", "руб.", "r$", "rp", "rm"}

// numberMarked reads text as a number with a decimal mark; the other mark, a
// space or an apostrophe parts thousands: at least three digits follow it.
func numberMarked(t string, mark rune) (float64, bool) {
	t = strings.ToLower(t)
	neg, pct := false, false
	for {
		u := strings.TrimSpace(t)
		if n := len(u); n > 1 && u[0] == '(' && u[n-1] == ')' {
			neg, u = !neg, u[1:n-1]
		}
		switch {
		case strings.HasPrefix(u, "-"), strings.HasSuffix(u, "-"):
			neg, u = !neg, strings.TrimSuffix(strings.TrimPrefix(u, "-"), "-")
		case strings.HasPrefix(u, "+"):
			u = u[1:]
		case strings.HasPrefix(u, "%"), strings.HasSuffix(u, "%"):
			pct, u = true, strings.TrimSuffix(strings.TrimPrefix(u, "%"), "%")
		}
		u = strings.TrimFunc(u, func(c rune) bool { return unicode.Is(unicode.Sc, c) })
		for _, c := range currencies {
			if v := strings.TrimSuffix(strings.TrimPrefix(u, c), c); v != u {
				u = v
				break
			}
		}
		if u == t {
			break
		}
		t = u
	}
	n, ok := mixedNumber(t)
	if !ok {
		mant, exp := t, ""
		if i := strings.IndexByte(t, 'e'); i > 0 {
			mant, exp = t[:i], t[i:]
		}
		whole, frac, point := strings.Cut(mant, string(mark))
		groups := strings.FieldsFunc(whole, func(c rune) bool {
			return c == '.' || c == ',' || c == '\'' || c == '’' || unicode.IsSpace(c)
		})
		for i, g := range groups {
			if i > 0 && len(g) < 3 {
				return 0, false
			}
		}
		mant = strings.Join(groups, "")
		if point {
			mant += "." + frac
		}
		if n, ok = plainNumber(mant + exp); !ok || strings.Contains(frac, ",") {
			return 0, false
		}
	}
	if neg {
		n = -n
	}
	if pct {
		n /= 100
	}
	return n, true
}

// eastern are the words for year, month and day that stand behind the number.
var eastern = strings.NewReplacer("年", "-", "년", "-", "月", "-", "월", "-", "日", " ", "일", " ")

// readDates finds what dates, with a time or not, and times a text may be.
func (r *textRead) readDates(t string) {
	east := eastern.Replace(t)
	fields := strings.Fields(east)
	clock := 0.0
	for i, f := range fields {
		if !strings.Contains(f, ":") {
			continue
		}
		var ok bool
		// A time comes last: "13:30", "1:30 PM", with either decimal mark.
		clock, ok = parseDateTimeOf(strings.ReplaceAll(strings.Join(fields[i:], " "), ",", "."))
		if !ok {
			return
		}
		if fields = fields[:i]; i == 0 {
			r.addTime(clock)
			return
		}
		break
	}
	if clock >= 1 {
		r.any = true // "1/2/2003 25:00", a day later
		return
	}
	var nums []int
	var size []int
	month, word, sep := 0, false, false
	all := strings.TrimSuffix(strings.Join(fields, " "), ".")
	for i, n := 0, 0; i < len(all); i += n {
		var c rune
		rest := all[i:]
		c, n = utf8.DecodeRuneInString(rest)
		switch {
		case isDigitRune(c):
			n = len(rest) - len(strings.TrimLeft(rest, "0123456789"))
			v, err := strconv.Atoi(rest[:n])
			if err != nil || len(nums) == 3 {
				return
			}
			nums, size = append(nums, v), append(size, n)
		case unicode.IsLetter(c):
			if n = strings.IndexFunc(rest, func(c rune) bool { return !unicode.IsLetter(c) && !unicode.IsMark(c) }); n < 0 {
				n = len(rest)
			}
			w := strings.ToLower(rest[:n])
			switch w {
			case "st", "nd", "rd", "th", "de", "of": // 2nd of Jan
				continue
			}
			if month = monthByName(w); month == 0 {
				// The name of a month in another language, if not a code (ABC12).
				joined := len(rest) > n && isDigitRune(rune(rest[n])) || i > 0 && isDigitRune(rune(all[i-1]))
				if utf8.RuneCountInString(w) < 3 || joined || !mayBeMonth(w) {
					return
				}
			}
			if word {
				return
			}
			word = true
		case c == '.' || c == '/' || c == '-':
			if len(nums) == 0 && !word {
				return
			}
			sep = true
		case c == ' ' || c == ',':
		default:
			return
		}
	}
	for order := range r.dates {
		add := func(y, size, m, d int) {
			switch {
			case size == 0, size == 4 && y >= 1900:
				r.addDate(order, dateRead{y, m, d, clock})
			case size <= 2:
				// The system says where the last century begins: at 30, or,
				// on newer ones, at 50.
				if y >= 30 {
					r.addDate(order, dateRead{1900 + y, m, d, clock})
				}
				if y < 50 {
					r.addDate(order, dateRead{2000 + y, m, d, clock})
				}
			}
		}
		switch {
		case word && len(nums) == 0:
			add(0, 0, month, 1)
		case word && len(nums) == 1:
			if size[0] <= 2 {
				add(0, 0, month, nums[0])
			}
			add(nums[0], size[0], month, 1)
		case word && len(nums) == 2:
			add(nums[1], size[1], month, nums[0])
			add(nums[0], size[0], month, nums[1])
		case word || !sep:
		case len(nums) == 2:
			a, b := nums[0], nums[1]
			m, d := a, b
			if order == dayMonth {
				m, d = b, a
			}
			if size[0] <= 2 && size[1] <= 2 {
				if add(0, 0, m, d); len(r.dates[order]) > 0 {
					break
				}
				add(0, 0, d, m)
			}
			// No day of a month: a month of a year (1.24).
			add(b, size[1], a, 1)
			add(a, size[0], b, 1)
		case len(nums) == 3:
			a, b, c := nums[0], nums[1], nums[2]
			switch {
			case size[0] == 4 || order == yearMonth && size[2] != 4:
				add(a, size[0], b, c)
			case order == dayMonth:
				add(c, size[2], b, a)
			default:
				add(c, size[2], a, b)
			}
			if len(r.dates[order]) == 0 {
				add(a, size[0], b, c)
				add(a, size[0], c, b)
				add(c, size[2], b, a)
				add(c, size[2], a, b)
			}
		}
	}
	// Points part hours and minutes in some languages: 13.30.
	if sep && !word && clock == 0 {
		if v, ok := parseTime(strings.ReplaceAll(strings.Join(fields, ""), ".", ":"), ""); ok {
			r.addTime(v)
		}
	}
}

func (r *textRead) addTime(t float64) {
	r.nums[0], r.nums[1] = append(r.nums[0], t), append(r.nums[1], t)
}

func (r *textRead) addDate(order int, d dateRead) {
	y := d.y
	if y == 0 {
		y = 2000 // a leap year: some year has the day
	}
	m := d.m
	if m == 0 {
		m = 1
	}
	if _, ok := civilSerial(y, m, d.d); ok {
		r.dates[order] = append(r.dates[order], d)
	}
}

// sign works out the bits of the readings. Numbers are the workbook's: a
// serial among them counts from its own epoch.
func (r *textRead) sign(d1904 bool) {
	for i, list := range r.nums {
		for _, n := range list {
			r.numBits[i] |= numberBit(n)
			if _, _, d, ok := serialDay(n, d1904); ok {
				r.numDays[i] |= 1 << d
			}
		}
	}
	for i, list := range r.dates {
		for _, d := range list {
			r.dateDays[i] |= 1 << d.d
		}
	}
}

// numberBit gives numbers that cmpFloat finds equal the same bit.
func numberBit(n float64) uint64 {
	if n == 0 {
		return 1
	}
	return 1 << (math.Float64bits(roundSig(n, 15)) * 0x9E3779B97F4A7C15 >> 58)
}

// serialDay is the date of a number as a serial, if it is one.
func serialDay(n float64, d1904 bool) (y, m, d int, ok bool) {
	if d1904 {
		n += epoch1904
	}
	if n < 1 || !validDateSerial(n) {
		return 0, 0, 0, false
	}
	y, m, d = civilDate(n)
	return y, m, d, true
}

// meets tells whether some language reads both as equal numbers or dates.
func (a *textRead) meets(b *textRead, d1904 bool) bool {
	if a == noRead || b == noRead {
		return false
	}
	if a.any || b.any {
		return true
	}
	for i := range a.nums {
		if a.numBits[i]&b.numBits[i] != 0 {
			for _, x := range a.nums[i] {
				for _, y := range b.nums[i] {
					if cmpFloat(x, y) == 0 {
						return true
					}
				}
			}
		}
		for o := range a.dates {
			if a.numDays[i]&b.dateDays[o] != 0 && numberIsDate(a.nums[i], b.dates[o], d1904) ||
				b.numDays[i]&a.dateDays[o] != 0 && numberIsDate(b.nums[i], a.dates[o], d1904) {
				return true
			}
		}
	}
	for o := range a.dates {
		if a.dateDays[o]&b.dateDays[o] == 0 {
			continue
		}
		for _, x := range a.dates[o] {
			for _, y := range b.dates[o] {
				if x.same(y) {
					return true
				}
			}
		}
	}
	return false
}

func (a dateRead) same(b dateRead) bool {
	year := a.y == b.y || a.y == 0 && b.y >= firstYear || b.y == 0 && a.y >= firstYear
	return year && a.d == b.d && (a.m == b.m || a.m == 0 || b.m == 0) && math.Abs(a.time-b.time) < 1e-9
}

func numberIsDate(nums []float64, dates []dateRead, d1904 bool) bool {
	for _, n := range nums {
		y, m, d, ok := serialDay(n, d1904)
		if !ok {
			continue
		}
		for _, x := range dates {
			if x.same(dateRead{y, m, d, n - math.Floor(n)}) {
				return true
			}
		}
	}
	return false
}

// meetsNumber is meets for a number, without its bits: a criterion meets each
// number of its range but once.
func (a *textRead) meetsNumber(n float64, d1904 bool) bool {
	if a.any {
		return true
	}
	one := [1]float64{n}
	for i := range a.nums {
		for _, x := range a.nums[i] {
			if x == n || math.Abs(x-n) < 1e-12*math.Abs(n) && cmpFloat(x, n) == 0 {
				return true
			}
		}
	}
	for o := range a.dates {
		if len(a.dates[o]) > 0 && numberIsDate(one[:], a.dates[o], d1904) {
			return true
		}
	}
	return false
}
