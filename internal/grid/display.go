package grid

import (
	"math"
	"strconv"
	"strings"
	"time"
)

// SerialToTime converts a spreadsheet serial number to a time.
func SerialToTime(serial float64, date1904 bool) time.Time {
	epoch := time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)
	if date1904 {
		epoch = time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC)
	} else if serial < 61 {
		// Serials before 1900-03-01 predate Excel's fictitious 1900-02-29.
		epoch = epoch.AddDate(0, 0, 1)
	}
	days := math.Floor(serial)
	ms := math.Round((serial - days) * 86400000)
	return epoch.AddDate(0, 0, int(days)).Add(time.Duration(ms) * time.Millisecond)
}

// TimeToSerial converts a time to a spreadsheet serial number (1900 system).
func TimeToSerial(t time.Time) float64 {
	epoch := time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)
	t = time.Date(t.Year(), t.Month(), t.Day(), t.Hour(), t.Minute(), t.Second(), t.Nanosecond(), time.UTC)
	// Not t.Sub(epoch): a Duration holds 292 years, and dates go to 9999-12-31.
	seconds := t.Unix() - epoch.Unix()
	rest := time.Duration(seconds%86400)*time.Second + time.Duration(t.Nanosecond())
	serial := float64(seconds/86400) + float64(rest)/float64(24*time.Hour)
	if serial < 61 {
		serial--
	}
	return serial
}

// FormatNumber renders a float the way a spreadsheet would show it in General
// format: at most 15 significant digits, no exponent for ordinary magnitudes.
func FormatNumber(v float64) string {
	if v == 0 {
		return "0"
	}
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return strconv.FormatFloat(v, 'g', -1, 64)
	}
	r, _ := strconv.ParseFloat(strconv.FormatFloat(v, 'g', 15, 64), 64)
	return WholeNumber(r)
}

// WholeNumber is FormatNumber with every digit: it reads back as the same number.
func WholeNumber(r float64) string {
	if r == 0 {
		return "0"
	}
	if a := math.Abs(r); a >= 1e21 || a < 1e-9 {
		return strconv.FormatFloat(r, 'g', -1, 64)
	}
	return strconv.FormatFloat(r, 'f', -1, 64)
}

// WholePercent is a fraction as a percentage that reads back as the same number, without the
// sign: its digits, with the point two places on. 100 times the number would be another one.
func WholePercent(v float64) string {
	if v == 0 || math.IsNaN(v) || math.IsInf(v, 0) {
		return WholeNumber(v)
	}
	digits, exp, _ := strings.Cut(strconv.FormatFloat(v, 'e', -1, 64), "e")
	digits, minus := strings.CutPrefix(digits, "-")
	digits = strings.Replace(digits, ".", "", 1)
	point, _ := strconv.Atoi(exp)
	point += 3 // digits before the point
	switch {
	case point <= 0:
		digits = "0." + strings.Repeat("0", -point) + digits
	case point >= len(digits):
		digits += strings.Repeat("0", point-len(digits))
	default:
		digits = digits[:point] + "." + digits[point:]
	}
	if minus {
		return "-" + digits
	}
	return digits
}

// PictureInfo returns the content fingerprint and description of a picture.
// A missing fingerprint means the image data could not be identified.
func (c *Cell) PictureInfo() (id, description string) {
	if c.Kind == Picture {
		id, description, _ = strings.Cut(c.Text, ":")
	}
	return
}

func (c *Cell) PictureLabel() string {
	id, description := c.PictureInfo()
	if id == "" {
		id = "unresolved"
	} else {
		id = id[:min(10, len(id))]
	}
	if description != "" {
		description = ": " + description
	}
	return "[picture " + id + description + "]"
}

// Display renders a cell value as plain, unambiguous text for agents: ISO
// dates, percentages with a % sign, other numbers without separators.
func Display(c *Cell, f Format, date1904 bool) string {
	switch c.Kind {
	case Picture:
		return c.PictureLabel()
	case Text, Error:
		return c.Text
	case Bool:
		if c.Bool {
			return "TRUE"
		}
		return "FALSE"
	case Number:
		switch f.Kind {
		case Date, DateTime, Time:
			return FormatTemporal(c.Num, f, date1904)
		case Percent:
			return ShowNumber(c.Num*100) + "%"
		}
		return ShowNumber(c.Num)
	}
	return ""
}

// ShowNumber is FormatNumber without the noise of binary arithmetic: a
// number that needs all 15 digits only because of a run of nines or zeros
// at its end (24836587.2099999, the sum of amounts in cents) shows as the
// number the run rounds to (24836587.21). Values in files keep every digit.
func ShowNumber(v float64) string {
	t := FormatNumber(v)
	whole, frac, ok := strings.Cut(strings.TrimPrefix(t, "-"), ".")
	if !ok || strings.ContainsAny(t, "e") || len(strings.TrimLeft(whole, "0"))+len(frac) < 15 {
		return t
	}
	// The run, in the fraction, then at most one last digit.
	end := len(frac) - 1
	for _, digit := range []byte{'9', '0'} {
		i := end
		for i > 0 && frac[i-1] == digit {
			i--
		}
		if end-i >= 3 && frac[end] != digit || end+1-i >= 4 && frac[end] == digit {
			p := math.Pow(10, float64(i))
			return FormatNumber(math.Round(v*p) / p)
		}
	}
	return t
}

// FormatTemporal renders a date/time serial in ISO style, as its format has it: a date alone
// where that shows no time. Time that counts on is hours, however many: 36:00. What is no day
// of Excel's, which shows it as ####, is the number. As minutes ([m]:ss) an hour and a half is
// 90:00, and as seconds ([s]) 5400, as Excel shows them: ExactTemporal says it for a reader.
func FormatTemporal(serial float64, f Format, date1904 bool) string {
	if f.Kind == Time && f.Elapsed != NotElapsed {
		return elapsed(serial, f)
	}
	if !isDay(serial, date1904) {
		return FormatNumber(serial)
	}
	t := SerialToTime(serial, date1904)
	day := dayText(serial, t, date1904)
	switch f.Kind {
	case Date:
		return day
	case Time:
		if t.Second() != 0 {
			return t.Format("15:04:05")
		}
		return t.Format("15:04")
	}
	if t.Second() != 0 {
		return day + t.Format(" 15:04:05")
	}
	if t.Hour() == 0 && t.Minute() == 0 {
		return day
	}
	return day + t.Format(" 15:04")
}

// LastDay is the serial after that of 9999-12-31, the last day there is.
const LastDay = 2958466

func isDay(serial float64, date1904 bool) bool {
	last := float64(LastDay)
	if date1904 {
		last -= 1462
	}
	return serial >= 0 && serial < last
}

// dayText is the date of a serial, with the two Excel has and the calendar has not.
func dayText(serial float64, t time.Time, date1904 bool) string {
	if !date1904 {
		switch math.Floor(serial + 0.5/86400000) {
		case 0:
			return "1900-01-00"
		case 60:
			return "1900-02-29"
		}
	}
	return t.Format("2006-01-02")
}

// hours renders time that counts on: hours, minutes and what there is of seconds, rounded to
// a unit.
func hours(days float64, unit time.Duration) string {
	per := float64(24 * time.Hour / unit)
	n := math.Round(math.Abs(days) * per)
	if n >= 1<<53 || math.IsNaN(n) {
		return FormatNumber(days)
	}
	units, second := int64(n), int64(time.Second/unit)
	s := units / second
	t := strconv.FormatInt(s/3600, 10) + ":" + twoDigits(s/60%60)
	rest := units % second
	if s%60 != 0 || rest != 0 {
		t += ":" + twoDigits(s%60)
	}
	if rest != 0 {
		t += "." + strings.TrimRight(strconv.FormatInt(second+rest, 10)[1:], "0")
	}
	if days < 0 && units > 0 {
		t = "-" + t
	}
	return t
}

// elapsed renders time that counts on in the unit of its format, to the second: 36:00, 90:00
// as minutes, 5400 as seconds.
func elapsed(days float64, f Format) string {
	n := math.Round(math.Abs(days) * 86400)
	if f.Elapsed == Hours || n >= 1<<53 || math.IsNaN(n) {
		return hours(days, time.Second)
	}
	s := int64(n)
	t := strconv.FormatInt(s, 10)
	if f.Elapsed == Minutes {
		t = strconv.FormatInt(s/60, 10)
		if s%60 != 0 || f.Decimals > 0 {
			t += ":" + twoDigits(s%60)
		}
	}
	if days < 0 && s > 0 {
		t = "-" + t
	}
	return t
}

func twoDigits(n int64) string { return string([]byte{byte('0' + n/10%10), byte('0' + n%10)}) }

// sameTime is how far two serials of one moment may be apart: less than a microsecond, which
// a number of days holds no better.
const sameTime = 1.1e-11

// SameTime tells whether two serials are one moment, as near as a date's number tells.
func SameTime(a, b float64) bool { return math.Abs(a-b) <= sameTime }

// ExactTemporal is FormatTemporal with all the number holds, whatever its format hides: for
// a value that goes to a file, or a query. A date has its time, a time of day past midnight its
// day, and both the parts of a second there are, to the microsecond. Time that counts on is
// hours, minutes and seconds, whatever unit its format counts in: 90:00 would be read as 90 hours.
func ExactTemporal(serial float64, f Format, date1904 bool) string {
	if f.Kind == Time && (f.Elapsed != NotElapsed || serial < 0 || serial >= 1 && serial < MostHours/24.0) {
		for unit := time.Second; ; unit /= 1000 {
			per := float64(24 * time.Hour / unit)
			if unit == time.Microsecond || SameTime(math.Round(math.Abs(serial)*per)/per, math.Abs(serial)) {
				t := hours(serial, unit)
				if f.Elapsed > Hours && strings.Count(t, ":") == 1 {
					t += ":00" // 1:30 of a column of minutes would be taken for a minute and a half
				}
				return t
			}
		}
	}
	if !isDay(serial, date1904) {
		return WholeNumber(serial)
	}
	whole := math.Floor(serial + sameTime)
	clock := serial - whole
	day := dayText(whole, SerialToTime(whole, date1904), date1904)
	if SameTime(clock, 0) {
		if f.Kind == Time && whole == 0 {
			return "00:00"
		}
		return day
	}
	t := ""
	for unit := time.Second; ; unit /= 1000 {
		per := float64(24 * time.Hour / unit)
		if n := math.Round(clock * per); unit == time.Microsecond || SameTime(n/per, clock) {
			t = hours(clock, unit)
			break
		}
	}
	if len(t) < 2 || t[1] == ':' {
		t = "0" + t
	}
	if whole == 0 && !date1904 {
		return t
	}
	return day + " " + t
}

// MostHours is the most a time typed as hours may have, as in Excel.
const MostHours = 10000

// Truncate shortens s to at most n runes, marking the cut with an ellipsis.
func Truncate(s string, n int) string {
	if n <= 0 || len(s) <= n {
		return s
	}
	r := []rune(s)
	if len(r) <= n {
		return s
	}
	return string(r[:n-1]) + "…"
}

// Escape makes a value safe for tab-separated output.
func Escape(s string) string {
	if !strings.ContainsAny(s, "\t\n\r") {
		return s
	}
	return strings.NewReplacer("\t", `\t`, "\n", `\n`, "\r", `\r`).Replace(s)
}
