package xlsx

import (
	"regexp"
	"slices"
	"strings"
)

// The few words a chart says by itself: what its columns are joined by in a
// title of its own, and what its numbers are counted in. They are in the
// language of the headers, or are not said: a title never mixes two.

type chartWords struct {
	code                   string
	and, by, against       string
	thousand, million, bil string // before a unit ("Mio. €"); ~ stands for it
	amounts                string // "in" what, where nothing else is under the title
	in                     string
	share                  string // of a pie: what its figures are
	lower                  bool   // a column's name is no proper noun inside a title
	known                  *regexp.Regexp
}

func wordList(s string) *regexp.Regexp {
	return regexp.MustCompile(`(?i)(?:^|[^\pL])(?:` + strings.ReplaceAll(s, " ", "|") + `)(?:$|[^\pL])`)
}

var chartLanguages = []chartWords{
	{"sv", " och ", " per ", " mot ", "tusen ~", "miljoner ~", "miljarder ~", "Belopp i ", "I ", "andel av totalen", true,
		wordList(`och för är inte till från under efter över mot månad månader kvartal vecka år land länder region varumärke varugrupp budget kund kunder butik butiker e-handel omsättning försäljning intäkter kostnad kostnader inköp inköpspris resultat utfall marginal vinst andel antal pris priser sålda order retur returer lager sverige norge danmark tyskland frankrike nederländerna österrike januari februari mars juni juli augusti oktober förra större störst växer`)},
	{"de", " und ", " nach ", " gegen ", "Tsd. ~", "Mio. ~", "Mrd. ~", "Beträge in ", "In ", "Anteil am Gesamtwert", false,
		wordList(`und für ist nicht von mit über nach monat monate quartal woche jahr jahre land länder marke warengruppe kunde kunden filiale umsatz umsätze erlös einnahmen ausgaben betrag beträge kosten einkauf ergebnis gewinn marge anteil anzahl menge preis preise plan ist bestellungen retouren lager deutschland frankreich schweden norwegen dänemark österreich schweiz niederlande januar februar märz mai juni juli oktober dezember gegenüber größte wächst`)},
	{"no", " og ", " per ", " mot ", "tusen ~", "mill. ~", "mrd. ~", "Beløp i ", "I ", "andel av totalen", true,
		wordList(`og ikke fra etter måned kvartal uke år land varemerke omsetning salg inntekter kostnad kostnader resultat utfall margin andel antall pris ordre retur sverige norge danmark tyskland frankrike østerrike budsjett`)},
	{"da", " og ", " pr. ", " mod ", "tusind ~", "mio. ~", "mia. ~", "Beløb i ", "I ", "andel af totalen", true,
		wordList(`og ikke fra efter måned kvartal uge år land varemærke budget omsætning salg indtægter omkostninger resultat andel antal pris ordrer retur sverige norge danmark tyskland frankrig østrig`)},
	{"en", " and ", " by ", " against ", "~ thousand", "~ million", "~ billion", "Amounts in ", "In ", "share of the total", false,
		wordList(`and the of by for from after not month months quarter week year date day country region brand category product customer customers store stores channel team name item segment department revenue sales income cost costs spend expenses profit margin share units quantity amount total price orders returns stock budget actual target forecast plan rate january february march april june july august october december sweden norway germany france growth score value count hours`)},
}

// chartLanguage is the language the words of a chart are in, nil where it
// does not show. Words several languages have count for each; rows, the names of
// the categories, only lend their letters.
func chartLanguage(rows []string, texts ...string) *chartWords {
	best, most, tied := -1, 0, false
	all := strings.Join(texts, " | ")
	var words []string
	for _, w := range regexp.MustCompile(`[\pL-]+`).FindAllString(strings.ToLower(all), -1) {
		if !slices.Contains(words, w) {
			words = append(words, w)
		}
	}
	count := func(l chartWords) (n int) {
		for _, w := range words {
			if l.known.MatchString(w) {
				n++
			}
		}
		return n
	}
	for i, l := range chartLanguages {
		n := count(l)
		if n > most {
			best, most, tied = i, n, false
		} else if n == most {
			tied = true
		}
	}
	if best < 0 {
		return nil
	}
	if tied {
		// Swedish, Norwegian and Danish share most of their words: a letter
		// may tell them apart. Where none does, nothing is said.
		low := strings.ToLower(all + " | " + strings.Join(rows[:min(len(rows), 40)], " | "))
		var left []int
		for i, l := range chartLanguages {
			switch {
			case count(l) < most:
			case l.code == "de" || l.code == "en":
				return nil
			case l.code == "sv" && strings.ContainsAny(low, "øæ"), l.code != "sv" && strings.ContainsAny(low, "äö"):
			default:
				left = append(left, i)
			}
		}
		if len(left) != 1 {
			return nil
		}
		best = left[0]
	}
	return &chartLanguages[best]
}

// joined names columns together.
func (l *chartWords) joined(names []string) string {
	if l == nil || len(names) < 2 {
		return strings.Join(names, ", ")
	}
	return strings.Join(names[:len(names)-1], ", ") + l.and + l.common(names[len(names)-1])
}

// inside is a column's name within a title: "Omsättning per månad".
func (l *chartWords) inside(name string) string {
	r := []rune(name)
	if !l.lower || len(r) < 2 || strings.ToLower(string(r[1:])) != string(r[1:]) {
		return name
	}
	return strings.ToLower(string(r[:1])) + string(r[1:])
}

// common is a column's name within a title where it is a common noun, as far as
// is known: a country, a brand or a person keeps its capital.
func (l *chartWords) common(name string) string {
	if first, _, _ := strings.Cut(name, " "); !l.known.MatchString(first) || countries.MatchString(first) {
		return name
	}
	return l.inside(name)
}

func (l *chartWords) per(what, by string) string {
	if l == nil {
		return what + " · " + by
	}
	return what + l.by + l.inside(by)
}

// isShare is the line under a pie whose column is called a share itself, "" for
// another: "Andel" is "Andel av totalen", and is not said twice.
func (l *chartWords) isShare(name string) string {
	word, _, _ := strings.Cut(l.share, " ")
	r := []rune(l.share)
	switch low := strings.ToLower(strings.TrimSpace(name)); {
	case low == strings.ToLower(word):
		return strings.ToUpper(string(r[:1])) + string(r[1:])
	case wordList(regexp.QuoteMeta(strings.ToLower(word))).MatchString(low):
		return name
	}
	return ""
}

func (l *chartWords) held(what, against string) string {
	if l == nil {
		return what + " / " + against
	}
	return what + l.against + l.common(against)
}

// counted is what numbers divided by div are counted in: "Mkr", "Mio. €",
// "miljoner", "kr", or "" where there is nothing to say.
func (l *chartWords) counted(div float64, unit string) string {
	if div == 1 || l == nil {
		return unit
	}
	code := currencyCode.MatchString(unit)
	if l.code == "sv" && (unit == "kr" || code) { // as every Swedish report has it
		short := map[float64][2]string{1e3: {"tkr", "T"}, 1e6: {"Mkr", "M"}, 1e9: {"mdkr", "Md"}}[div]
		if unit == "kr" {
			return short[0]
		}
		return short[1] + unit
	}
	if l.code == "en" && unit == "" {
		return map[float64]string{1e3: "thousands", 1e6: "millions", 1e9: "billions"}[div]
	}
	w := map[float64]string{1e3: l.thousand, 1e6: l.million, 1e9: l.bil}[div]
	return strings.TrimSpace(strings.ReplaceAll(w, "~", unit))
}

// alone is a unit said on a line of its own.
func (l *chartWords) alone(counted, unit string) string {
	if l == nil || counted == "" {
		return ""
	}
	if unit == "" {
		return l.in + counted
	}
	return l.amounts + counted
}

var (
	countries    = wordList(`sverige norge danmark tyskland frankrike frankrig nederländerna österrike østerrike østrig`)
	currencyCode = regexp.MustCompile(`^[A-Z]{3}$`)
	// One that says what they are: money, a weight, a share.
	unitSaid = regexp.MustCompile(`(?i)(^|[^\pL])(kr|sek|nok|dkk|eur|euro|usd|chf|gbp|kg|ton|tonnes|g|st|pcs|stk|stück|units|pieces|antal|antall|anzahl|count|orders?|customers|kunder|kunden|days|dagar|tage|h|tim|hours|m2|m²|m³|km|l|liter|litre|kwh|mwh|gwh|co2e?)($|[^\pL])|[€$£¥%]|\([^)]+\)`)
)
