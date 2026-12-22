package engine

import (
	"math"
	"strings"
	"time"
)

// dateArg reads a date, as a serial of the 1900 system (see dateOut): a
// serial of the workbook's system, or text Excel reads as a date.
// Negative serials and ones past 9999 are #NUM!.
func dateArg(c *ctx, v Value) (float64, *Value) {
	if v.Kind == Text {
		n, ok, dependent := readNumberOf(v.Str, false)
		switch {
		case dependent:
			e := languageDependent(v.Str)
			return 0, &e
		case !ok || isISODateText(v.Str) && n < c.shift():
			// Not a date; or one before the 1904 system's first day.
			e := errv(ErrValue)
			return 0, &e
		case isISODateText(v.Str):
			return n, nil // a date: read in the 1900 system
		}
		v = num(n) // a number or a time: a serial of the workbook's system
	}
	n, err := toNumber(v)
	if err != nil {
		return 0, err
	}
	if n < 0 || n+c.shift() >= 2958466 {
		e := errv(ErrNum)
		return 0, &e
	}
	return n + c.shift(), nil
}

func dateFn(min, max int, f func(c *ctx, d []float64, a []Value) Value) *fnSpec {
	return &fnSpec{min: min, max: max, f: func(c *ctx, a []Value) Value {
		d := make([]float64, 0, len(a))
		for i, v := range a {
			if i >= min && isMissing(v) {
				break
			}
			n, err := dateArg(c, v)
			if err != nil {
				return *err
			}
			d = append(d, n)
		}
		return f(c, d, a)
	}}
}

func init() {
	reg("DATE", &fnSpec{min: 3, max: 3, f: func(c *ctx, a []Value) Value {
		var n [3]float64
		for i := range n {
			x, err := toNumber(a[i])
			if err != nil {
				return *err
			}
			n[i] = x
		}
		return c.dateOut(dateSerial(n[0], n[1], n[2]))
	}})
	reg("TIME", &fnSpec{min: 3, max: 3, f: func(c *ctx, a []Value) Value {
		var n [3]float64
		for i := range n {
			x, err := toNumber(a[i])
			if err != nil {
				return *err
			}
			n[i] = whole(x)
			// Each part is a 16-bit number: TIME(32768,0,0) is #NUM!.
			if n[i] > math.MaxInt16 {
				return errv(ErrNum)
			}
			if n[i] < math.MinInt16 {
				return unsupported("TIME takes no part below -32768")
			}
		}
		secs := n[0]*3600 + n[1]*60 + n[2]
		if secs < 0 {
			return errv(ErrNum)
		}
		t := secs / 86400
		return num(t - math.Floor(t)) // TIME(25,0,0) is 0.04166666666666674
	}})
	reg("DATEVALUE", &fnSpec{min: 1, max: 1, f: func(c *ctx, a []Value) Value {
		s, err := timeText(a[0])
		if err != nil {
			return *err
		}
		n, ok, dependent := readNumberOf(s, false)
		switch {
		case dependent:
			return languageDependent(s)
		case ok && !dateText(s):
			return errv(ErrValue) // DATEVALUE("45322")
		case ok && isISODateText(s):
			if r := c.dateOut(num(math.Floor(n))); r.Kind == Number {
				return r
			}
			return errv(ErrValue) // date text outside the system's range
		case ok:
			return num(math.Floor(n)) // a time alone: day 0
		}
		return notNumber(s)
	}})
	reg("TIMEVALUE", &fnSpec{min: 1, max: 1, f: func(c *ctx, a []Value) Value {
		s, err := timeText(a[0])
		if err != nil {
			return *err
		}
		n, ok, dependent := readNumberOf(s, false)
		switch {
		case dependent:
			return languageDependent(s)
		case ok && !dateText(s):
			return errv(ErrValue) // TIMEVALUE("45322")
		case ok:
			return num(n - math.Floor(n))
		}
		return notNumber(s)
	}})
	part := func(f func(day float64, h, m, s int) int) *fnSpec {
		return dateFn(1, 1, func(c *ctx, d []float64, a []Value) Value {
			day, h, m, s := instant(d[0])
			if day >= 2958466 {
				return errv(ErrNum) // HOUR(2958465.999999)
			}
			return num(float64(f(day, h, m, s)))
		})
	}
	reg("YEAR", part(func(day float64, _, _, _ int) int { y, _, _ := civil(day); return y }))
	reg("MONTH", part(func(day float64, _, _, _ int) int { _, m, _ := civil(day); return m }))
	reg("DAY", part(func(day float64, _, _, _ int) int { _, _, d := civil(day); return d }))
	reg("HOUR", part(func(_ float64, h, _, _ int) int { return h }))
	reg("MINUTE", part(func(_ float64, _, m, _ int) int { return m }))
	reg("SECOND", part(func(_ float64, _, _, s int) int { return s }))
	reg("TODAY", &fnSpec{min: 0, max: 0, f: func(c *ctx, a []Value) Value {
		t := c.e.Now()
		return c.dateOut(num(serialOf(t.Year(), int(t.Month()), t.Day())))
	}})
	reg("NOW", &fnSpec{min: 0, max: 0, f: func(c *ctx, a []Value) Value {
		t := c.e.Now()
		return c.dateOut(num(serialOf(t.Year(), int(t.Month()), t.Day()) + float64(t.Hour()*3600+t.Minute()*60+t.Second())/86400))
	}})
	reg("WEEKDAY", dateFn(1, 2, func(c *ctx, d []float64, a []Value) Value {
		typ, err := numArg(a, 1, 1)
		if err != nil {
			return *err
		}
		day, _, _, _ := instant(d[0])
		if day >= 2958466 {
			return errv(ErrNum)
		}
		w := weekday(day) // 0 Sunday
		typ = whole(typ)
		switch int(typ) {
		case 1, 17:
			return num(float64(w + 1))
		case 2, 11:
			return num(float64((w+6)%7 + 1))
		case 3:
			return num(float64((w + 6) % 7))
		case 12, 13, 14, 15, 16:
			start := int(typ) - 10 // 12: Tuesday is 1
			return num(float64((w-start+7)%7 + 1))
		}
		return errv(ErrNum)
	}))
	reg("WEEKNUM", dateFn(1, 2, func(c *ctx, d []float64, a []Value) Value {
		typ, err := numArg(a, 1, 1)
		if err != nil {
			return *err
		}
		t := int(typ)
		if t == 21 {
			return num(float64(isoWeek(d[0])))
		}
		start := map[int]int{1: 0, 2: 1, 11: 1, 12: 2, 13: 3, 14: 4, 15: 5, 16: 6, 17: 0}
		s, ok := start[t]
		if !ok {
			return errv(ErrNum)
		}
		y, _, _ := civil(d[0])
		jan1 := serialOf(y, 1, 1)
		off := (weekday(jan1) - s + 7) % 7
		return num(math.Floor((math.Floor(d[0])-jan1+float64(off))/7) + 1)
	}))
	reg("ISOWEEKNUM", dateFn(1, 1, func(c *ctx, d []float64, a []Value) Value { return num(float64(isoWeek(d[0]))) }))
	months := func(end bool) *fnSpec {
		return &fnSpec{min: 2, max: 2, f: func(c *ctx, a []Value) Value {
			d, err := dateArg(c, a[0])
			if err != nil {
				return *err
			}
			m, err := toNumber(a[1])
			if err != nil {
				return *err
			}
			return c.dateOut(addMonths(d, m, end))
		}}
	}
	reg("EDATE", months(false))
	reg("EOMONTH", months(true))
	reg("DAYS", dateFn(2, 2, func(c *ctx, d []float64, a []Value) Value {
		return num(math.Floor(d[0]) - math.Floor(d[1]))
	}))
	reg("DAYS360", dateFn(2, 3, func(c *ctx, d []float64, a []Value) Value {
		eu, err := boolArg(a, 2, false)
		if err != nil {
			return *err
		}
		// To the second, as YEAR, MONTH and DAY read a date.
		s, _, _, _ := instant(d[0])
		e, _, _, _ := instant(d[1])
		if s >= 2958466 || e >= 2958466 {
			return errv(ErrNum)
		}
		return num(days360(s, e, eu))
	}))
	reg("DATEDIF", &fnSpec{min: 3, max: 3, f: func(c *ctx, a []Value) Value {
		s, err := dateArg(c, a[0])
		if err != nil {
			return *err
		}
		e, err := dateArg(c, a[1])
		if err != nil {
			return *err
		}
		unit, err := toText(a[2])
		if err != nil {
			return *err
		}
		s, e = math.Floor(s), math.Floor(e)
		if s > e {
			return errv(ErrNum)
		}
		y1, m1, d1 := civil(s)
		y2, m2, d2 := civil(e)
		months := (y2-y1)*12 + m2 - m1
		if d2 < d1 {
			months--
		}
		switch strings.ToUpper(unit) {
		case "Y":
			return num(float64(months / 12))
		case "M":
			return num(float64(months))
		case "D":
			return num(e - s)
		case "YM":
			return num(float64(months % 12))
		case "YD":
			// Days since the last anniversary.
			y := y2
			if m2 < m1 || m2 == m1 && d2 < d1 {
				y--
			}
			anniv, ok := civilSerial(y, m1, min(d1, daysIn(y, m1)))
			if !ok {
				return errv(ErrNum)
			}
			return num(e - anniv)
		case "MD":
			if d2 >= d1 {
				return num(float64(d2 - d1))
			}
			pm, py := m2-1, y2
			if pm < 1 {
				pm, py = 12, y2-1
			}
			return num(float64(daysIn(py, pm) - d1 + d2))
		}
		return errv(ErrNum)
	}})
	reg("YEARFRAC", dateFn(2, 3, func(c *ctx, d []float64, a []Value) Value {
		basis, err := numArg(a, 2, 0)
		if err != nil {
			return *err
		}
		return yearFrac(d[0], d[1], int(basis))
	}))
	reg("NETWORKDAYS", &fnSpec{min: 2, max: 3, args: []argKind{aVal, aVal, aRef}, f: func(c *ctx, a []Value) Value {
		return networkDays(c, a, "0000011")
	}})
	reg("NETWORKDAYS.INTL", &fnSpec{min: 2, max: 4, args: []argKind{aVal, aVal, aVal, aRef}, f: func(c *ctx, a []Value) Value {
		mask, err := weekendMask(a, 2)
		if err != nil {
			return *err
		}
		b := []Value{a[0], a[1]}
		if len(a) > 3 {
			b = append(b, a[3])
		}
		return networkDays(c, b, mask)
	}})
	reg("WORKDAY", &fnSpec{min: 2, max: 3, args: []argKind{aVal, aVal, aRef}, f: func(c *ctx, a []Value) Value {
		return workday(c, a, "0000011")
	}})
	reg("WORKDAY.INTL", &fnSpec{min: 2, max: 4, args: []argKind{aVal, aVal, aVal, aRef}, f: func(c *ctx, a []Value) Value {
		mask, err := weekendMask(a, 2)
		if err != nil {
			return *err
		}
		b := []Value{a[0], a[1]}
		if len(a) > 3 {
			b = append(b, a[3])
		}
		return workday(c, b, mask)
	}})
}

// timeText is the text DATEVALUE and TIMEVALUE read: nothing but text,
// DATEVALUE(45322) is #VALUE!.
func timeText(v Value) (string, *Value) {
	switch v.Kind {
	case Text:
		return v.Str, nil
	case Error:
		return "", &v
	}
	e := errv(ErrValue)
	return "", &e
}

// isoWeek gives a date's ISO week. Before March 1900 Excel's weekdays are
// a day ahead of the calendar's, and the weeks go by them: 1 January 1900,
// a Sunday to Excel, closes week 52, and week 1 starts on the 2nd.
func isoWeek(serial float64) int {
	if day := math.Floor(serial); day < 2 {
		return 52
	} else if day <= 60 {
		return (int(day)-2)/7 + 1
	}
	y, m, d := civil(serial)
	_, w := time.Date(y, time.Month(m), d, 0, 0, 0, 0, time.UTC).ISOWeek()
	return w
}

func addMonths(start, months float64, endOfMonth bool) Value {
	y, m, d := civil(start)
	total := y*12 + m - 1 + int(math.Trunc(months))
	ny, nm := floorDiv(total, 12), total-floorDiv(total, 12)*12+1
	if ny < 1900 || ny > 9999 {
		return errv(ErrNum)
	}
	if endOfMonth {
		return num(serialOf(ny, nm, daysIn(ny, nm)))
	}
	return num(serialOf(ny, nm, min(d, daysIn(ny, nm))))
}

func days360(s, e float64, european bool) float64 {
	y1, m1, d1 := civil(s)
	y2, m2, d2 := civil(e)
	if european {
		if d1 == 31 {
			d1 = 30
		}
		if d2 == 31 {
			d2 = 30
		}
	} else {
		// A start on February's last day counts as the 30th; an end there
		// stays, unlike in the NASD's rule: DAYS360("2023-02-28",
		// "2024-02-29") is 359. (February 1900 ends on Excel's 29th.)
		last := daysIn(y1, 2)
		if y1 == 1900 {
			last = 29
		}
		if m1 == 2 && d1 == last {
			d1 = 30
		}
		if d2 == 31 && d1 >= 30 {
			d2 = 30
		}
		if d1 == 31 {
			d1 = 30
		}
	}
	return float64((y2-y1)*360 + (m2-m1)*30 + d2 - d1)
}

func isLeap(y int) bool { return y%4 == 0 && (y%100 != 0 || y%400 == 0) }

func yearFrac(s, e float64, basis int) Value {
	s, e = math.Floor(s), math.Floor(e)
	if s > e {
		s, e = e, s
	}
	switch basis {
	case 0:
		y1, m1, d1 := civil(s)
		y2, m2, d2 := civil(e)
		if d1 == 31 && d2 == 31 {
			d1, d2 = 30, 30
		} else if d1 == 31 {
			d1 = 30
		} else if d1 == 30 && d2 == 31 {
			d2 = 30
		} else if m1 == 2 && m2 == 2 && d1 == daysIn(y1, 2) && d2 == daysIn(y2, 2) {
			d1, d2 = 30, 30
		} else if m1 == 2 && d1 == daysIn(y1, 2) {
			d1 = 30
		}
		return num(float64((y2-y1)*360+(m2-m1)*30+d2-d1) / 360)
	case 1:
		y1, m1, d1 := civil(s)
		y2, m2, d2 := civil(e)
		if y1 == y2 || y2 == y1+1 && (m1 > m2 || m1 == m2 && d1 >= d2) {
			days := 365.0
			if y1 == y2 && isLeap(y1) {
				days = 366
			} else if y1 != y2 {
				// A 29 February within the span makes it a leap year.
				if isLeap(y1) && (m1 < 3) || isLeap(y2) && (m2 > 2 || m2 == 2 && d2 == 29) {
					days = 366
				}
			}
			return num((e - s) / days)
		}
		total := 0.0
		for y := y1; y <= y2; y++ {
			if isLeap(y) {
				total += 366
			} else {
				total += 365
			}
		}
		return num((e - s) / (total / float64(y2-y1+1)))
	case 2:
		return num((e - s) / 360)
	case 3:
		return num((e - s) / 365)
	case 4:
		return num(days360(s, e, true) / 360)
	}
	return errv(ErrNum)
}

// weekendMask reads NETWORKDAYS.INTL's weekend: a number (1 Saturday and
// Sunday, 11 Sunday only...) or a seven-character mask from Monday.
func weekendMask(a []Value, i int) (string, *Value) {
	v, ok := opt(a, i)
	if !ok {
		return "0000011", nil
	}
	if v.Kind == Text {
		if len(v.Str) == 7 && strings.Trim(v.Str, "01") == "" {
			return v.Str, nil
		}
		e := errv(ErrValue)
		return "", &e
	}
	n, err := toNumber(v)
	if err != nil {
		return "", err
	}
	masks := map[int]string{1: "0000011", 2: "1000001", 3: "1100000", 4: "0110000", 5: "0011000", 6: "0001100", 7: "0000110",
		11: "0000001", 12: "1000000", 13: "0100000", 14: "0010000", 15: "0001000", 16: "0000100", 17: "0000010"}
	m, ok := masks[int(n)]
	if !ok {
		e := errv(ErrNum)
		return "", &e
	}
	return m, nil
}

func holidays(c *ctx, v Value) (map[float64]bool, *Value) {
	h := map[float64]bool{}
	var bad *Value
	no := func(v Value) bool { bad = &v; return false }
	c.each(v, func(x Value, _ bool) bool {
		switch x.Kind {
		case Number:
			h[math.Floor(x.Num)+c.shift()] = true
		case Error:
			return no(x)
		case Text:
			// "25/12/2024" is a date in some languages, and #VALUE! in others.
			n, ok, dependent := readNumberOf(x.Str, false)
			switch _, date := parseDateTimeOf(x.Str); {
			case dependent:
				return no(languageDependent(x.Str))
			case !ok:
				return no(errv(ErrValue))
			case date:
				h[math.Floor(n)] = true
			default:
				h[math.Floor(n)+c.shift()] = true
			}
		}
		return true
	})
	return h, bad
}

// allOff is the weekend that leaves no working day: NETWORKDAYS.INTL counts
// 0 under it.
const allOff = "1111111"

// isWorkday tells whether a serial is a working day under a weekend mask
// (Monday first).
func isWorkday(serial float64, mask string, hol map[float64]bool) bool {
	w := (weekday(serial) + 6) % 7 // 0 Monday
	return mask[w] == '0' && !hol[serial]
}

func networkDays(c *ctx, a []Value, mask string) Value {
	s, err := dateArg(c, a[0])
	if err != nil {
		return *err
	}
	e, err := dateArg(c, a[1])
	if err != nil {
		return *err
	}
	hol := map[float64]bool{}
	if len(a) > 2 && !isMissing(a[2]) {
		h, err := holidays(c, a[2])
		if err != nil {
			return *err
		}
		hol = h
	}
	s, e = math.Floor(s), math.Floor(e)
	sign := 1.0
	if s > e {
		s, e, sign = e, s, -1
	}
	n := 0
	for d := s; d <= e; d++ {
		if isWorkday(d, mask, hol) {
			n++
		}
	}
	return num(sign * float64(n))
}

func workday(c *ctx, a []Value, mask string) Value {
	s, err := dateArg(c, a[0])
	if err != nil {
		return *err
	}
	days, err := toNumber(a[1])
	if err != nil {
		return *err
	}
	hol := map[float64]bool{}
	if len(a) > 2 && !isMissing(a[2]) {
		h, err := holidays(c, a[2])
		if err != nil {
			return *err
		}
		hol = h
	}
	// Days round down: WORKDAY(45292,-1.9) goes back two.
	d := math.Floor(s)
	days = math.Floor(days)
	if days != 0 && mask == allOff {
		return errv(ErrValue) // WORKDAY.INTL(45292,5,"1111111"); with 0 days it is 45292
	}
	if math.Abs(days) > 2958465 {
		return errv(ErrNum)
	}
	n := int(days)
	step := 1.0
	if n < 0 {
		step, n = -1, -n
	}
	for n > 0 {
		d += step
		if isWorkday(d, mask, hol) {
			n--
		}
		if d < 0 || d > 2958465 {
			return errv(ErrNum)
		}
	}
	return c.dateOut(num(d))
}
