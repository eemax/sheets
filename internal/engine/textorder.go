package engine

import (
	"strings"
	"unicode"
	"unicode/utf8"

	uninorm "golang.org/x/text/unicode/norm"
)

// How Excel orders and equates text in =, <, SORT, XLOOKUP, UNIQUE and in
// criteria like ">b": by the language's rules, not by code points. é stands
// beside e (="é"<"f" is TRUE), ß is ss, symbols come before digits and digits
// before letters, and case never counts. MATCH, VLOOKUP and an = criterion
// know none of this: they compare folded text (MATCH("ß",{"ss"},0) is #N/A).
//
// Two Excels answered, on the Mac and on the web (which runs on Windows), and
// they differ, by their system's own rules:
//
//   - A hyphen or an apostrophe is a symbol like others on the Mac, and on
//     Windows is passed over, to count only where the texts are otherwise
//     alike: ="co-op"<"coop" is TRUE on the Mac and FALSE on the web.
//   - The symbols stand in another order ("_" is first on the Mac, "!" on
//     Windows), and so do some accents (å before ä on the Mac).
//   - Characters without a look of their own (U+0001, a zero-width space), and
//     variants (a no-break space, ², full-width 1, æ for ae) are equal to
//     nothing, or to the plain character, on the Mac, and differ on Windows.
//
// So both orders are worked out, and the answer is only known where they
// agree: "x-1"<"x-2", "e-mail"<"f" and "co-op"<>"coop" are, in both.

// certainty says what is known of a comparison of two texts.
type certainty uint8

const (
	certain   certainty = iota // the order, and whether they are equal
	differing                  // that they are not equal, and not which is first
	uncertain                  // neither
)

// The symbols of ASCII, and four more, in the order of each system, as SORT
// gave them. The Windows order has no hyphen and no apostrophe (see above).
const (
	macSymbols = " _-,;:!?.'\"()[]{}§@*/\\&#%`^°+<=>|~$£€"
	winSymbols = " !\"#$%&()*,./:;?@[\\]^_`{|}~£€+<=>§°"
)

// The accents whose order both gave: á à â å ä ã ą ā, and á à â ä ā ã å ą.
const (
	macAccents = "\u0301\u0300\u0302\u030A\u0308\u0303\u0328\u0304"
	winAccents = "\u0301\u0300\u0302\u0308\u0304\u0303\u030A\u0328"
)

var macWeight, winWeight = weights(macSymbols), weights(winSymbols)

// weights gives ASCII its places: symbols, digits, letters. 0 is for what
// has none: control characters, and Windows' hyphen and apostrophe.
func weights(symbols string) (w [utf8.RuneSelf]uint8) {
	n := uint8(1)
	for _, r := range symbols {
		if r < utf8.RuneSelf {
			w[r] = n
		}
		n++
	}
	for c := '0'; c <= '9'; c++ {
		w[c] = n
		n++
	}
	for c := 'a'; c <= 'z'; c++ {
		w[c], w[c-'a'+'A'] = n, n
		n++
	}
	return w
}

// textSystem is whose order texts are compared in.
type textSystem uint8

const (
	bothSystems   textSystem = iota // only what the two agree on is certain
	macSystem                       // one of them alone, for a formula worked
	windowsSystem                   // out once in each: see evalCell
)

// textOrder orders texts for an engine. It keeps what the characters of the
// texts it took apart are: a lookup compares its one text with thousands, and
// a sort each with many.
type textOrder struct {
	system   textSystem
	elements map[string][]textElement
}

func (o *textOrder) split(s string) []textElement {
	if o == nil {
		return textElements(s)
	}
	e, ok := o.elements[s]
	if !ok {
		if o.elements == nil || len(o.elements) >= 1<<16 {
			o.elements = map[string][]textElement{}
		}
		e = textElements(s)
		o.elements[s] = e
	}
	return e
}

// compareText orders two texts: -1, 0 or 1, and how much of it is certain.
func (o *textOrder) compareText(a, b string) (int, certainty) {
	// Plain ASCII, nearly always: the first letter that differs decides,
	// unless a character is met whose weight the systems do not share.
	for i := 0; ; i++ {
		switch {
		case i == len(a) && i == len(b):
			return 0, certain
		case i == len(a):
			if b[i] < utf8.RuneSelf && winWeight[b[i]] != 0 {
				return -1, certain
			}
			return o.compareTextFully(a, b)
		case i == len(b):
			if a[i] < utf8.RuneSelf && winWeight[a[i]] != 0 {
				return 1, certain
			}
			return o.compareTextFully(a, b)
		}
		x, y := a[i], b[i]
		if x == y {
			continue
		}
		if x >= utf8.RuneSelf || y >= utf8.RuneSelf || winWeight[x] == 0 || winWeight[y] == 0 {
			return o.compareTextFully(a, b)
		}
		if winWeight[x] == winWeight[y] {
			continue
		}
		win, mac := sign(int(winWeight[x])-int(winWeight[y])), sign(int(macWeight[x])-int(macWeight[y]))
		if win != mac {
			if o != nil && o.system == windowsSystem {
				return win, certain
			}
			if o != nil && o.system == macSystem {
				return mac, certain
			}
			return mac, differing
		}
		return mac, certain
	}
}

func sign(n int) int {
	switch {
	case n < 0:
		return -1
	case n > 0:
		return 1
	}
	return 0
}

func (o *textOrder) compareTextFully(a, b string) (int, certainty) {
	if a == b {
		return 0, certain
	}
	x, y := o.split(a), o.split(b)
	if o != nil && o.system != bothSystems {
		return orderElements(x, y, o.system == windowsSystem)
	}
	mac, sureM := orderElements(x, y, false)
	win, sureW := orderElements(x, y, true)
	switch {
	case sureM == uncertain || sureW == uncertain, (mac == 0) != (win == 0):
		return nonZero(mac, win), uncertain
	case mac == 0:
		return 0, certain
	case mac != win || sureM != certain || sureW != certain:
		return mac, differing
	}
	return mac, certain
}

func nonZero(a, b int) int {
	if a != 0 {
		return a
	}
	if b != 0 {
		return b
	}
	return 1
}

// textClass is the kind of a character, in the order the kinds sort in.
type textClass uint8

const (
	classHidden  textClass = iota // nothing to see: the Mac passes over it
	classControl                  // a tab or a line break
	classSpace
	classSymbol
	classDigit
	classLatin
	classGreek
	classCyrillic
	classOther // another script: only equality is known
)

// textElement is a character with its accents.
type textElement struct {
	class   textClass
	r       rune
	accents string
	variant bool // stands for r, not quite the same (², æ)
	dash    bool // passed over on Windows
}

// sameAs are letters that are others, in every way (ß is ss, ﬁ is fi).
var sameAs = strings.NewReplacer("ß", "ss", "ﬁ", "fi", "ﬂ", "fl", "ς", "σ", "\u00AD", "")

// expands gives the characters one stands for, "" when it is no such: ae for
// æ, no for №, tm for ™.
func expands(r rune) string {
	switch {
	case r < utf8.RuneSelf:
		return ""
	case r == 'æ':
		return "ae"
	case r == 'œ':
		return "oe"
	}
	if k := strings.ToLower(uninorm.NFKD.String(string(r))); utf8.RuneCountInString(k) > 1 {
		return k
	}
	return ""
}

// strokes are letters both take as another with an accent: "øa"<"oz".
var strokes = map[rune]rune{'ø': 'o', 'đ': 'd', 'ł': 'l'}

func textElements(s string) []textElement {
	// Decomposed first: ToLower makes a plain i of İ, which equals none.
	s = sameAs.Replace(strings.ToLower(uninorm.NFD.String(s)))
	out := make([]textElement, 0, len(s))
	for _, r := range s {
		e := textElement{r: r}
		switch {
		case unicode.Is(unicode.Mn, r):
			if len(out) > 0 {
				out[len(out)-1].accents += string(r)
				continue
			}
			e.class = classOther
		case expands(r) != "":
			for _, p := range expands(r) {
				if unicode.Is(unicode.Mn, p) && len(out) > 0 {
					out[len(out)-1].accents += string(p)
					continue
				}
				out = append(out, textElement{class: classOf(p), r: p, variant: true})
			}
			continue
		case r >= 'ァ' && r <= 'ヶ': // ア is あ to the Mac
			e.class, e.r, e.variant = classOther, r-('ァ'-'ぁ'), true
		case strokes[r] != 0:
			e.class, e.r, e.accents = classLatin, strokes[r], "\u0338"
		default:
			if k := uninorm.NFKC.String(string(r)); r >= utf8.RuneSelf && k != string(r) && k != "" {
				// ², a no-break space, …: beside what it stands for.
				e.r, _ = utf8.DecodeRuneInString(strings.ToLower(k))
				e.variant = true
			}
			e.class = classOf(e.r)
			e.dash = strings.ContainsRune(dashes, r)
		}
		out = append(out, e)
	}
	return out
}

func classOf(r rune) textClass {
	switch {
	case r == '\t' || r == '\n' || r == '\r':
		return classControl
	case unicode.IsControl(r) || unicode.Is(unicode.Cf, r):
		return classHidden
	case r == ' ':
		return classSpace
	case r >= '0' && r <= '9':
		return classDigit
	case r >= 'a' && r <= 'z' || r == 'þ':
		return classLatin
	case r >= 'α' && r <= 'ω':
		return classGreek
	case r >= 'а' && r <= 'я':
		return classCyrillic
	case unicode.IsLetter(r) || unicode.IsDigit(r):
		return classOther
	}
	return classSymbol
}

// orderElements orders two texts as one of the systems does: by their
// letters, then by their accents, then, on Windows, by their hyphens.
func orderElements(x, y []textElement, windows bool) (int, certainty) {
	passed := func(e textElement) bool { return windows && e.dash || !windows && e.class == classHidden }
	i, j := 0, 0
	accents, sure := 0, certain
	tie := 0
	loose := certain // differing once a ² stood against a 2: whether it ends there is not known
	for {
		// The hyphens passed over on the way, for a tie.
		p, q := i, j
		for i < len(x) && passed(x[i]) {
			i++
		}
		for j < len(y) && passed(y[j]) {
			j++
		}
		if windows && tie == 0 {
			tie = orderDashes(x[p:i], y[q:j])
		}
		if i == len(x) || j == len(y) {
			break
		}
		a, b := x[i], y[j]
		if a.r != b.r {
			if a.class != b.class {
				if min(a.class, b.class) <= classControl && max(a.class, b.class) <= classSymbol || max(a.class, b.class) == classOther {
					return sign(int(a.class) - int(b.class)), differing
				}
				return sign(int(a.class) - int(b.class)), loose
			}
			r, c := orderRunes(a, b, windows)
			if a.class != classLatin && (a.variant || b.variant) {
				c = uncertain
			}
			return r, max(c, loose)
		}
		if a.variant != b.variant && a.class != classLatin {
			loose = differing
		}
		if accents == 0 && sure == certain {
			switch {
			case a.variant != b.variant:
				sure = uncertain // ² is 2 to one, and not to the other
			case a.accents != b.accents:
				accents, sure = orderAccents(a.accents, b.accents, windows)
			}
		}
		i, j = i+1, j+1
	}
	if i < len(x) {
		return 1, loose
	}
	if j < len(y) {
		return -1, loose
	}
	if accents != 0 || sure != certain {
		return nonZero(accents, 0), sure
	}
	return tie, certain
}

// orderRunes orders two characters of one class.
func orderRunes(a, b textElement, windows bool) (int, certainty) {
	r := sign(int(a.r) - int(b.r))
	switch a.class {
	case classLatin:
		// þ is th on Windows, and a letter after z on the Mac.
		if a.r == 'þ' || b.r == 'þ' {
			if min(a.r, b.r) < 't' {
				return r, certain
			}
			return r, uncertain
		}
		return r, certain
	case classDigit, classGreek, classCyrillic:
		return r, certain
	case classSymbol:
		order := macSymbols
		if windows {
			order = winSymbols
		}
		p, q := strings.IndexRune(order, a.r), strings.IndexRune(order, b.r)
		if p >= 0 && q >= 0 {
			return sign(p - q), certain
		}
	}
	return r, differing
}

func orderAccents(a, b string, windows bool) (int, certainty) {
	switch {
	case a == "":
		return -1, certain
	case b == "":
		return 1, certain
	}
	order := macAccents
	if windows {
		order = winAccents
	}
	p, q := strings.Index(order, a), strings.Index(order, b)
	if p < 0 || q < 0 {
		return sign(strings.Compare(a, b)), differing
	}
	return sign(p - q), certain
}

// dashes are what Windows passes over, in the order it gives them in a tie.
const dashes = "'-–—"

// orderDashes orders what Windows passed over at one place: nothing, then
// an apostrophe, then a hyphen ("ab", "a'b", "a-b").
func orderDashes(x, y []textElement) int {
	for i := 0; i < len(x) && i < len(y); i++ {
		if x[i].r != y[i].r {
			return sign(strings.IndexRune(dashes, x[i].r) - strings.IndexRune(dashes, y[i].r))
		}
	}
	return sign(len(x) - len(y))
}

// textKeys gives the text two texts share when they are equal (sure), and
// one they share when they may be (maybe): for UNIQUE, which compares many.
func textKeys(s string) (sure, maybe string) {
	plain := true
	for i := 0; i < len(s) && plain; i++ {
		plain = s[i] < utf8.RuneSelf && macWeight[s[i]] != 0
	}
	if plain {
		t := strings.ToLower(s)
		return t, t
	}
	var b, m strings.Builder
	for _, e := range textElements(s) {
		b.WriteRune(e.r)
		b.WriteString(e.accents)
		if e.variant {
			b.WriteByte(0xff) // cannot be a byte of the text itself (UTF-8)
		}
		if e.class != classHidden {
			m.WriteRune(e.r)
			m.WriteString(e.accents)
		}
	}
	return b.String(), m.String()
}

// strangeText tells whether a text has a character whose order beside others is not known
// (see orderRunes): a ² or a full-width 1, whose text may then not be told from one that
// shares nothing with it.
func strangeText(s string) bool {
	for i := 0; ; i++ {
		if i == len(s) {
			return false
		}
		if s[i] >= utf8.RuneSelf {
			break
		}
	}
	for _, e := range textElements(s) {
		if e.variant && e.class != classLatin || e.r == 'þ' {
			return true
		}
	}
	return false
}

// languageOrder is the unknown value where the systems order text apart.
func languageOrder(a, b string) Value {
	return unsupported("it depends on the order of " + quoteShort(a) + " and " + quoteShort(b) + ", which Excel on Windows and on the Mac sort differently").marked()
}

// marked notes on an unknown value that only the order of texts makes it so.
func (v Value) marked() Value {
	v.Arr.V = append(v.Arr.V, boolean(true))
	return v
}

// byTextOrder tells whether a value is one that languageOrder made.
func byTextOrder(v Value) bool { return unknownValue(v) && v.Arr != nil && len(v.Arr.V) > 1 }

func quoteShort(s string) string {
	if r := []rune(s); len(r) > 30 {
		s = string(r[:29]) + "…"
	}
	return "\"" + s + "\""
}
