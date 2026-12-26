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

// Display renders a cell value as plain, unambiguous text for agents: ISO
// dates, percentages with a % sign, other numbers without separators.
func Display(c *Cell, f Format, date1904 bool) string {
	switch c.Kind {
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
			return FormatTemporal(c.Num, f.Kind, date1904)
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

// FormatTemporal renders a date/time serial in ISO style.
func FormatTemporal(serial float64, k FormatKind, date1904 bool) string {
	t := SerialToTime(serial, date1904)
	switch k {
	case Date:
		return t.Format("2006-01-02")
	case Time:
		if t.Second() != 0 {
			return t.Format("15:04:05")
		}
		return t.Format("15:04")
	}
	if t.Second() != 0 {
		return t.Format("2006-01-02 15:04:05")
	}
	if t.Hour() == 0 && t.Minute() == 0 {
		return t.Format("2006-01-02")
	}
	return t.Format("2006-01-02 15:04")
}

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
