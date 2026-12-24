package xlsx

import (
	"math"
	"regexp"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/grid"
)

// Unit is what the figures of one column count, read once from the format of
// its cells and from its header: the one place that says how a chart may scale
// them, what the line under its title says, and which columns share an axis.
type Unit struct {
	Symbol  string // "kr", "$", "EUR": as the cells write it, else the header
	Money   bool   // the cells say so, and not the header alone
	Percent bool
	// Scale is how many a stored 1 counts: 1, 1e3, 1e6 or 1e9, 0 where nothing
	// says. A format of thousands over cells in ones (#,##0, "tkr") is 1.
	Scale float64
	// Header is the scale the header states, 0 for none: whoever reads the
	// header beside the figures takes them to be in it.
	Header float64
	// Clash: the header and the format say different scales.
	Clash bool
}

// unitOf reads the unit of cells with a format, under a header.
func unitOf(f grid.Format, header string) Unit {
	u := Unit{Percent: f.Kind == grid.Percent}
	if u.Percent {
		return u
	}
	if f.Kind == grid.Currency {
		if u.Symbol, u.Money = f.Symbol, true; u.Symbol == "" {
			u.Symbol = "$"
		}
	}
	section, _, _ := strings.Cut(f.Code, ";")
	words := ""
	for _, g := range formatWords.FindAllStringSubmatch(section, -1) {
		words += " " + g[1] + g[2]
	}
	seen, symbol := scaleIn(words)
	if seen == 0 { // "$#,##0.0,,"M""
		if g := formatShort.FindStringSubmatch(words); g != nil {
			seen = scaleWords[strings.ToLower(g[1])]
		}
	}
	if symbol != "" && !u.Money {
		u.Symbol, u.Money = symbol, true
	}
	by := 1.0
	if g := formatCommas.FindStringSubmatch(formatWords.ReplaceAllString(section, "")); g != nil {
		by = math.Pow(1000, float64(len(g[1])))
	}
	h, hs := scaleIn(header)
	if h < 0 { // two scales in one header say none
		h = 0
	}
	u.Header = h
	if u.Symbol == "" {
		u.Symbol = hs
	}
	switch {
	case seen > 0:
		u.Scale, u.Clash = seen/by, h > 0 && h != seen
	case h > 0:
		u.Scale = h / by
	case u.Money || moneySaid.MatchString(header):
		u.Scale = 1
	}
	if u.Scale > 0 && u.Scale < 1 {
		u.Scale, u.Clash = 0, true
	}
	return u
}

// Kind is the unit in words, whatever its scale: columns of two kinds do not
// share an axis.
func (u Unit) Kind() string {
	switch {
	case u.Percent:
		return "percent"
	case u.Money:
		return "currency " + u.Symbol
	}
	return "number"
}

// apart tells whether two units cannot stand on one axis.
func (u Unit) apart(o Unit) bool {
	return u.Kind() != o.Kind() || u.Scale > 0 && o.Scale > 0 && u.Scale != o.Scale
}

// words is the unit with its scale, for the refusal.
func (u Unit) words() string {
	w := u.Kind()
	switch u.Scale {
	case 1e3:
		w += ", in thousands"
	case 1e6:
		w += ", in millions"
	case 1e9:
		w += ", in billions"
	}
	return w
}

// ReadUnit is the unit of a column or row of cells, and of its header.
func ReadUnit(wb *grid.Workbook, name, values string) Unit {
	cells, _ := cellsOf(wb, values)
	_, f := numbersOf(wb, cells)
	header := ""
	if c, ok := cellsOf(wb, name); ok && len(c) == 1 {
		header = shownText(wb, c[0])
	}
	return unitOf(amountFormat(wb, values, f), header)
}

// amountFormat is the format of a chart's cells, or the money their formula
// counts in where they have none of their own (=Units*Price).
func amountFormat(wb *grid.Workbook, ref string, f grid.Format) grid.Format {
	at, ok := cellAt(ref, 0)
	s := wb.Sheet(at.sheet)
	if !ok || s == nil || f.Kind != grid.General && f.Kind != grid.Integer && f.Kind != grid.Decimal || formatWords.MatchString(f.Code) {
		return f
	}
	if symbol, ok := analyze.AmountOf(wb, s, at.row, at.col); ok {
		return grid.Format{Kind: grid.Currency, Symbol: symbol}
	}
	return f
}

var (
	formatWords  = regexp.MustCompile(`"([^"]*)"|\\(.)|\[[^\]]*\]`)
	formatCommas = regexp.MustCompile(`[0#?](,+)(?:[^0#?,]|$)`)
	formatShort  = regexp.MustCompile(`(?i)(?:^|[^\pL])(k|m|b|bn|mn|md|mm)(?:$|[^\pL])`)
	moneySaid    = regexp.MustCompile(`(?i)(?:^|[^\pL])(?:kr|sek|nok|dkk|eur|euro|usd|chf|gbp)(?:$|[^\pL])|[€$£¥]`)

	scaleWords = map[string]float64{
		"k": 1e3, "t": 1e3, "tusen": 1e3, "tusental": 1e3, "tusind": 1e3, "thousand": 1e3, "thousands": 1e3, "tsd": 1e3, "000": 1e3,
		"m": 1e6, "mn": 1e6, "mm": 1e6, "mio": 1e6, "mill": 1e6, "milj": 1e6, "miljon": 1e6, "miljoner": 1e6, "million": 1e6, "millions": 1e6, "millioner": 1e6, "millionen": 1e6,
		"b": 1e9, "bn": 1e9, "md": 1e9, "mrd": 1e9, "mia": 1e9, "miljard": 1e9, "miljarder": 1e9, "milliarder": 1e9, "billion": 1e9, "billions": 1e9, "milliarden": 1e9,
	}
	scaleForms = regexp.MustCompile(`(?i)(?:^|[^\pL])(?:` +
		`(md|m|k|t)(kr|sek|nok|dkk|eur|usd|chf|gbp|€|\$|£)` + // tkr, MSEK, k€
		`|(kr|sek|nok|dkk|eur|usd|chf|gbp)\s?(k|mn|m|bn)` + // EUR m
		`|(tusental|tusen|tusind|thousands?|tsd|mio|mill|miljoner|miljon|millioner|millionen|millions?|mrd|milj|mia|miljarder|miljard|milliarder|milliarden|billions?)` +
		`)(?:$|[^\pL])` +
		`|([€$£])\s?(k|mn|m|bn|b)(?:$|[^\pL])` + // $K
		`|['’](000)s?` +
		`|(?:^|\(|(?:^|[^\pL])(?:in|i|à)\s)\s*1[ .,\x{a0}]?(000)(?:$|[^\d.,])`) // (1000 kr)
	numberBefore = regexp.MustCompile(`\d[\d.,\s\x{a0}]*$`)
	unitAfter    = regexp.MustCompile(`(?i)^\.?\s*(kr|sek|nok|dkk|eur|euro|usd|chf|gbp|€|\$|£)(?:$|[^\pL])`)
)

// scaleIn is the scale words state for figures beside them ("tkr", "MSEK",
// "Mio. €", "thousands"), and the money in it: 0 where they state none, -1
// where they state two. An amount ("2 miljoner kunder") is no scale.
func scaleIn(text string) (scale float64, symbol string) {
	for at := 0; at < len(text); {
		g := scaleForms.FindStringSubmatchIndex(text[at:])
		if g == nil {
			break
		}
		of := func(i int) string {
			if g[2*i] < 0 {
				return ""
			}
			return strings.ToLower(text[at+g[2*i] : at+g[2*i+1]])
		}
		word, money, first := "", "", 0
		for i, sym := range map[int]int{1: 2, 4: 3, 5: 0, 7: 6, 8: 0, 9: 0} {
			if of(i) != "" {
				word, first = of(i), g[2*i]
				if sym > 0 {
					money, first = of(sym), min(first, g[2*sym])
				}
			}
		}
		end := at + g[1]
		if money == "" {
			if u := unitAfter.FindStringSubmatch(text[at+wordEnd(g):]); u != nil {
				money = strings.ToLower(u[1])
			}
		}
		if word != "000" && numberBefore.MatchString(text[:at+first]) {
			at = max(at+wordEnd(g), at+1)
			continue
		}
		v := scaleWords[word]
		if scale != 0 && scale != v {
			return -1, symbol
		}
		scale = v
		if symbol == "" {
			switch {
			case money == "kr" || money == "€" || money == "$" || money == "£":
				symbol = money
			case money == "euro":
				symbol = "€"
			default:
				symbol = strings.ToUpper(money)
			}
		}
		if end = at + wordEnd(g); end <= at {
			end = at + 1
		}
		at = end
	}
	return scale, symbol
}

// wordEnd is where the last group of a match ends.
func wordEnd(g []int) int {
	end := 0
	for i := 3; i < len(g); i += 2 {
		end = max(end, g[i])
	}
	return end
}

// measure works out from the units of the columns drawn on the one axis how
// the figures are counted: div, and what has to be said of it. What is said
// and what is stored may not agree, or not be known to: then the figures stay
// as they are stored, with their unit on them.
func (s *ChartSpec) measure(units []Unit, peak float64) (counted string) {
	lead := units[0]
	s.percent, s.symbol, s.div, s.pre, s.post, s.doubt = lead.Percent, lead.Symbol, 1, "", "", ""
	if s.percent {
		s.symbol = ""
		return ""
	}
	if !lead.Money && lead.Header == 0 && lead.Scale <= 1 {
		s.symbol = "" // "Omsättning (kr)" says it itself
	}
	clash := false
	for _, u := range units {
		clash = clash || u.Clash || u.apart(lead)
	}
	under, _ := scaleIn(s.Subtitle)
	// The header stands beside the figures: as a series' name, under the title, or
	// in it, as in every title that is not given.
	seen := lead.Header > 0 && (len(units) > 1 || s.Subtitle == "" || s.Title == "" || strings.Contains(strings.ToLower(s.Title), strings.ToLower(s.Series[0].Text)))
	cells := max(lead.Scale, 1)
	told := false // the words there state the scale
	switch {
	case clash:
		s.doubt = "the header and the cells' format do not agree on the scale"
	case under < 0 || under > 0 && seen && lead.Header != under:
		clash = true
		s.doubt = "two scales are stated for the figures"
	case under > 0 && lead.Scale == 0:
		told = true
		s.doubt = "the line under the title states a scale, and nothing says what the cells hold"
	case under > 0 && (under < cells || peak > 0 && peak*cells/under < 0.05):
		clash = true
		s.doubt = "the scale in the line under the title does not fit the figures"
	case under > 0:
		s.div, told = under/cells, true
	case seen && lead.Header >= cells:
		s.div, told = lead.Header/cells, true
	case seen:
		clash = true
		s.doubt = "the header and the cells' format do not agree on the scale"
	default:
		switch {
		case peak >= 1e9:
			s.div = 1e9
		case peak >= 1e6:
			s.div = 1e6
		case peak >= 1e5:
			s.div = 1e3
		}
		for s.div*cells > 1e9 {
			s.div /= 1e3
		}
	}
	drawn := s.div * cells // what a 1 on the chart counts
	short := map[float64]string{1: "", 1e3: "K", 1e6: "M", 1e9: "B"}[drawn]
	before := s.symbol != "" && !afterFigures[s.symbol] && len([]rune(s.symbol)) <= 2
	if told {
		short = ""
	}
	switch {
	case before && (s.lang == nil || s.lang.code == "en"):
		s.pre, s.post = s.symbol, short
	case clash:
		if s.post = s.lang.counted(drawn, s.symbol); s.lang == nil {
			s.post = strings.TrimSpace(short + " " + s.symbol)
		}
		if s.post != "" {
			s.post = " " + s.post
		}
	case told:
	case s.lang == nil:
		if s.post = short; s.symbol != "" {
			s.post += " " + s.symbol
		}
	default:
		counted = s.lang.counted(drawn, s.symbol)
	}
	return counted
}

var afterFigures = map[string]bool{"kr": true, "zł": true, "Kč": true, "Ft": true, "lei": true}

// Doubt says why the figures are drawn as they are stored though words beside
// them state a scale, "" where all agrees.
func (s *ChartSpec) Doubt() string { return s.doubt }
