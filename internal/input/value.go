// Package input turns text typed by an agent (a cell value on the command
// line, or TSV/CSV/JSON on stdin) into typed cell values.
package input

import (
	"encoding/json"
	"math"
	"math/big"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"time"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/grid"
)

// Value is a typed value ready to be written to a cell.
type Value struct {
	Kind    grid.Kind
	Text    string
	Num     float64
	Bool    bool
	Formula string      // without '='
	Entered bool        // a formula someone gives, and not one the workbook had: held to Excel's limits on entering one
	Result  bool        // what a formula gives, which its cell's format makes a date
	Plain   bool        // a formula copied from a plain one: stored plain, whatever it would be typed
	Fmt     grid.Format // number format to apply; Kind General means leave as is
	Kept    bool        // a text that reads as a number, and is taken for an id: 007, 12E5, 4111111111111111
	Old     bool        // a date before 1900, which Excel has no number for: text, as it keeps it
	Offset  bool        // a timestamp with a UTC offset: text, as a serial would lose the offset
	Cut     bool        // a whole number with more digits than a number holds: Typed has them
	Typed   string      // a number as typed, where it would be written otherwise: 2.10, 007, 2026-03-01
}

// IsEmpty reports whether writing v clears the cell.
func (v Value) IsEmpty() bool { return v.Kind == grid.Empty && v.Formula == "" }

const timestamp = `^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(:\d{2}(\.\d+)?)?`

var (
	reParenNeg = regexp.MustCompile(`^\((\d{1,3}(,\d{3})+|\d+)(\.\d+)?\)$`)
	rePercent  = regexp.MustCompile(`^[+-]?(\d+(\.\d+)?|\.\d+)\s?%$`)
	reDate     = regexp.MustCompile(`^\d{4}-\d{2}-\d{2}$`)
	reDateTime = regexp.MustCompile(timestamp + `$`)
	reOffset   = regexp.MustCompile(timestamp + `(Z|[+-]\d{2}:?\d{2})$`)
	// 1,5 and 1 200,50: which number is meant hangs on the language.
	reOtherWay = regexp.MustCompile(`^[+-]?(\d+,\d+|\d{1,3}([ \x{a0}\x{202f}]\d{3})+([.,]\d+)?|\d{1,3}(\.\d{3})+,\d+)$`)
	reTime     = regexp.MustCompile(`^\d{1,4}:\d{2}(:\d{2}(\.\d{1,9})?)?$`)
)

// OffsetTime tells whether a timestamp names a zone. An Excel serial
// would keep the wall clock only, merging different instants.
func OffsetTime(s string) bool {
	if len(s) < len("2006-01-02T15:04Z") {
		return false
	}
	t := strings.TrimSpace(s)
	return len(t) >= 17 && t[4] == '-' && t[7] == '-' && reOffset.MatchString(t)
}

// Before1904 tells a date that a workbook counting days from 1904 has no number for.
func (v Value) Before1904() bool {
	return v.Kind == grid.Number && (v.Fmt.Kind == grid.Date || v.Fmt.Kind == grid.DateTime) && v.Num < 1462
}

// prefix and suffix currency symbols recognised in input.
var (
	prefixSymbols = []string{"R$", "$", "€", "£", "¥", "₹", "₽", "₩", "₺", "₪", "₫", "₱", "฿", "₴", "₦"}
	suffixSymbols = []string{"€", "kr", "zł", "Kč", "CHF", "Ft", "lei", "$", "£"}
)

// Symbol tells whether s is a currency symbol that is read before or behind a number.
func Symbol(s string) bool {
	return slices.Contains(prefixSymbols, s) || slices.Contains(suffixSymbols, s)
}

// Parse infers the type of a text value. With raw set, everything except
// the empty string is text and nothing is a formula.
func Parse(s string, raw bool) Value {
	v := parse(s, raw)
	if v.Kind == grid.Number {
		var b [32]byte
		if t := strings.TrimSpace(s); t != string(strconv.AppendFloat(b[:0], v.Num, 'f', -1, 64)) {
			v.Typed = t
		}
	}
	return v
}

// wordy tells whether text (trimmed) begins as no number, date, amount or
// logical value does, so that it can only be text: most text in a file is.
func wordy(t string) bool {
	if t == "" {
		return true
	}
	switch c := t[0]; {
	case c >= '0' && c <= '9', c >= utf8.RuneSelf: // a digit, € and the like
		return false
	case strings.IndexByte("+-.($RTtFf", c) >= 0:
		return false
	}
	return true
}

func parse(s string, raw bool) Value {
	if s == "" {
		return Value{}
	}
	if raw {
		return Value{Kind: grid.Text, Text: s}
	}
	if strings.HasPrefix(s, "'") {
		return Value{Kind: grid.Text, Text: s[1:]}
	}
	if len(s) > 1 && s[0] == '=' {
		return Value{Formula: s[1:], Entered: true}
	}
	t := strings.TrimSpace(s)
	if t != "" && t[0] == '#' && enterable[strings.ToUpper(t)] {
		return Value{Kind: grid.Error, Text: strings.ToUpper(t)}
	}
	if wordy(t) {
		return Value{Kind: grid.Text, Text: s}
	}
	if strings.IndexByte("TtFf", t[0]) >= 0 {
		switch strings.ToUpper(t) {
		case "TRUE":
			return Value{Kind: grid.Bool, Bool: true}
		case "FALSE":
			return Value{Kind: grid.Bool}
		}
		return Value{Kind: grid.Text, Text: s}
	}
	if n, dec, ok := number(t); ok {
		k := grid.General
		if strings.Contains(t, ",") {
			k = grid.Integer
			if dec > 0 {
				k = grid.Decimal
			}
		}
		return Value{Kind: grid.Number, Num: n, Fmt: grid.Format{Kind: k, Decimals: dec}}
	}
	if t[0] == '(' && reParenNeg.MatchString(t) {
		if n, dec, ok := number(t[1 : len(t)-1]); ok {
			k := grid.Integer
			if dec > 0 {
				k = grid.Decimal
			}
			return Value{Kind: grid.Number, Num: -n, Fmt: grid.Format{Kind: k, Decimals: dec}}
		}
	}
	if t[len(t)-1] == '%' && rePercent.MatchString(t) {
		body := strings.TrimSpace(strings.TrimSuffix(t, "%"))
		if n, err := strconv.ParseFloat(body+"e-2", 64); err == nil {
			return Value{Kind: grid.Number, Num: n, Fmt: grid.Format{Kind: grid.Percent, Decimals: decimals(body)}}
		}
	}
	if v, ok := currency(t); ok {
		return v
	}
	if len(t) >= 10 && t[4] == '-' && t[7] == '-' {
		if d, withTime, ok := day(t); ok {
			f := grid.Format{Kind: grid.Date}
			if withTime {
				f.Kind = grid.DateTime
			}
			if t[:10] == "1900-02-29" { // which Excel has, and no calendar
				return Value{Kind: grid.Number, Num: grid.TimeToSerial(d) - 1, Fmt: f}
			}
			if n := grid.TimeToSerial(d); n >= 1 {
				return Value{Kind: grid.Number, Num: n, Fmt: f}
			}
			return Value{Kind: grid.Text, Text: s, Old: true}
		}
		if OffsetTime(t) {
			return Value{Kind: grid.Text, Text: s, Offset: true}
		}
	}
	if i := strings.IndexByte(t, ':'); i > 0 && i <= 4 && reTime.MatchString(t) {
		if n, f, ok := clock(t); ok {
			return Value{Kind: grid.Number, Num: n, Fmt: f}
		}
	}
	return Value{Kind: grid.Text, Text: s, Kept: like(t) || reOtherWay.MatchString(t)}
}

// enterable are the errors that Excel takes for one where they are typed, or stand in a CSV
// file: a text #N/A would be passed over by a sum that the error stops.
var enterable = map[string]bool{"#N/A": true, "#DIV/0!": true, "#VALUE!": true, "#REF!": true, "#NAME?": true, "#NUM!": true, "#NULL!": true}

// NumberInBook is a number on entry into a workbook. Formula literals lose
// digits past the 15th before subnormals become zero (engine.typedNumber).
// The first 15-digit number at or above 2^-1022 is therefore the first
// that survives entry. Do this here, not in Parse: CSV keeps every bit.
func NumberInBook(n float64) float64 {
	if math.Abs(n) < 2.22507385850721e-308 {
		return 0
	}
	return n
}

// InBook is v as a workbook's cell is given it.
func (v Value) InBook() Value {
	if v.Kind == grid.Number && !v.Result {
		v.Num = NumberInBook(v.Num)
	}
	if v.Kind == grid.Error && v.Formula == "" {
		if !enterable[v.Text] {
			return Value{Kind: grid.Text, Text: v.Text}
		}
		return Value{Formula: v.Text}
	}
	return v
}

// day reads a date, with a time or without. That of the 29th of February 1900 is given as
// the day after.
func day(t string) (d time.Time, withTime, ok bool) {
	if strings.HasPrefix(t, "1900-02-29") {
		t = "1900-03-01" + t[10:]
	}
	if reDate.MatchString(t) {
		d, err := time.Parse("2006-01-02", t)
		return d, false, err == nil
	}
	if reDateTime.MatchString(t) {
		d, ok := parseDateTime(t)
		return d, true, ok
	}
	return d, false, false
}

// clock reads a time of day, or, from 24 hours on, one that counts on: 36:00 is a day and a
// half, as in Excel.
func clock(t string) (float64, grid.Format, bool) {
	parts := strings.Split(t, ":")
	h, _ := strconv.Atoi(parts[0])
	m, _ := strconv.Atoi(parts[1])
	sec, f := 0.0, grid.Format{Kind: grid.Time}
	if len(parts) == 3 {
		sec, _ = strconv.ParseFloat(parts[2], 64)
		f.Decimals = 1
	}
	if h >= grid.MostHours || m >= 60 || sec >= 60 {
		return 0, f, false
	}
	if h >= 24 {
		f.Elapsed, f.Decimals = grid.Hours, 1
	}
	return (float64(h*3600+m*60) + sec) / 86400, f, true
}

// OldDate tells whether a text is a date before 1900.
func OldDate(s string) bool {
	t := strings.TrimSpace(s)
	return len(t) >= 10 && t[4] == '-' && t[0] == '1' && parse(t, false).Old
}

// like tells whether t is written as a number, whatever Parse takes it for.
func like(t string) bool {
	if plainNumber(t) {
		return true
	}
	m, _, ok := exponent(t)
	return ok && plainNumber(m)
}

// KeptText tells whether a text reads as a number, but for being taken for an id.
func KeptText(s string) bool {
	t := strings.TrimSpace(s)
	return !wordy(t) && parse(t, false).Kept
}

// exponent parts 1.5e-7 into 1.5 and -7.
func exponent(t string) (mantissa, power string, ok bool) {
	i := strings.IndexAny(t, "eE")
	if i < 1 {
		return "", "", false
	}
	mantissa, power = t[:i], t[i+1:]
	digits := strings.TrimLeft(power, "+-")
	if digits == "" || len(power)-len(digits) > 1 || strings.Trim(digits, "0123456789") != "" || strings.IndexByte(mantissa, ',') >= 0 {
		return "", "", false
	}
	return mantissa, power, true
}

// number parses plain numbers with optional thousands separators. What is an id stays
// text: digits with zeros before them (codes, zip codes), more than 15 of them (card
// numbers), and digits around an E (12E5, a part number, which Excel would make 1200000).
// Decimals are none, nor is an exponent as programs write it, with a sign or a decimal
// (1e-07, 1.5E10): those are numbers however many digits they have, as in Excel, and keep
// all a double holds, where Excel cuts at 15.
func number(t string) (float64, int, bool) {
	if m, power, ok := exponent(t); ok {
		if !plainNumber(m) || leadingZeros(m) || strings.IndexByte(m, '.') < 0 && power[0] != '+' && power[0] != '-' {
			return 0, 0, false
		}
		n, err := strconv.ParseFloat(t, 64)
		return n, 0, err == nil
	}
	if !plainNumber(t) || leadingZeros(t) {
		return 0, 0, false
	}
	body := strings.TrimLeft(t, "+-")
	// The digits that count: from the first that is not 0 to the last.
	count, upTo := 0, 0
	for i := 0; i < len(body); i++ {
		if c := body[i]; c >= '0' && c <= '9' && (c != '0' || count > 0) {
			if count++; c != '0' {
				upTo = count
			}
		}
	}
	if upTo > 15 && strings.IndexByte(body, '.') < 0 {
		return 0, 0, false
	}
	if strings.IndexByte(t, ',') >= 0 {
		t = strings.ReplaceAll(t, ",", "")
	}
	n, err := strconv.ParseFloat(t, 64)
	if err != nil {
		return 0, 0, false
	}
	return n, decimals(body), true
}

// amount is number for what stands beside a currency sign: 5e-7 is none.
func amount(t string) (float64, int, bool) {
	if !plainNumber(t) {
		return 0, 0, false
	}
	return number(t)
}

func leadingZeros(t string) bool {
	t = strings.TrimLeft(t, "+-")
	return len(t) > 1 && t[0] == '0' && t[1] != '.'
}

// plainNumber tells whether t is written as a number: a sign, digits (or
// groups of three behind commas), a point and decimals. As the pattern
// ^[+-]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$|^[+-]?\.\d+$ has it.
func plainNumber(t string) bool {
	i := 0
	if i < len(t) && (t[i] == '+' || t[i] == '-') {
		i++
	}
	run := func() int {
		from := i
		for i < len(t) && t[i] >= '0' && t[i] <= '9' {
			i++
		}
		return i - from
	}
	whole := run()
	if whole >= 1 && whole <= 3 {
		for i < len(t) && t[i] == ',' {
			i++
			if run() != 3 {
				return false
			}
		}
	}
	if i < len(t) && t[i] == '.' {
		i++
		return run() > 0 && i == len(t)
	}
	return whole > 0 && i == len(t)
}

func decimals(s string) int {
	if i := strings.IndexByte(s, '.'); i >= 0 {
		return len(s) - i - 1
	}
	return 0
}

func currency(t string) (Value, bool) {
	neg := false
	s := t
	if strings.HasPrefix(s, "-") {
		neg, s = true, s[1:]
	}
	for _, sym := range prefixSymbols {
		if rest, ok := strings.CutPrefix(s, sym); ok {
			rest = strings.TrimSpace(rest)
			if strings.HasPrefix(rest, "-") && !neg {
				neg, rest = true, rest[1:]
			}
			if n, dec, ok := amount(rest); ok {
				return currencyValue(n, dec, sym, neg), true
			}
		}
	}
	for _, sym := range suffixSymbols {
		if rest, ok := strings.CutSuffix(s, sym); ok {
			if n, dec, ok := amount(strings.TrimSpace(rest)); ok {
				return currencyValue(n, dec, sym, neg), true
			}
		}
	}
	return Value{}, false
}

func currencyValue(n float64, dec int, sym string, neg bool) Value {
	if neg {
		n = -n
	}
	return Value{Kind: grid.Number, Num: n, Fmt: grid.Format{Kind: grid.Currency, Decimals: dec, Symbol: sym}}
}

func parseDateTime(t string) (time.Time, bool) {
	t = strings.Replace(t, " ", "T", 1)
	for _, layout := range []string{"2006-01-02T15:04:05.999999999", "2006-01-02T15:04"} {
		if d, err := time.Parse(layout, t); err == nil {
			return d, true
		}
	}
	return time.Time{}, false
}

// FromJSON converts a decoded JSON scalar. Strings go through Parse so that
// formulas and dates work the same way as in TSV input.
func FromJSON(v any, raw bool) Value {
	switch x := v.(type) {
	case nil:
		return Value{}
	case bool:
		return Value{Kind: grid.Bool, Bool: x}
	case float64:
		return Value{Kind: grid.Number, Num: x}
	case json.Number:
		// Who writes JSON says itself what is a number: an id is a string there.
		n, err := x.Float64()
		if err != nil { // 1e999
			return Value{Kind: grid.Text, Text: x.String(), Kept: true}
		}
		out := Value{Kind: grid.Number, Num: n}
		if lit := x.String(); len(lit) > 15 && !strings.ContainsAny(lit, ".eE") {
			if whole, ok := new(big.Int).SetString(lit, 10); ok {
				if held, _ := new(big.Float).SetFloat64(n).Int(nil); held.Cmp(whole) != 0 {
					out.Typed, out.Cut = lit, true
				}
			}
		}
		return out
	case string:
		v := Parse(x, raw)
		if v.Kind == grid.Bool || v.Kind == grid.Number && v.Fmt.Kind == grid.General {
			return Value{Kind: grid.Text, Text: x, Kept: v.Kind == grid.Number}
		}
		return v
	}
	b, _ := json.Marshal(v)
	return Value{Kind: grid.Text, Text: string(b)}
}
