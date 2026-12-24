package formula

import (
	"regexp"
	"slices"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/grid"
)

// Functions added to Excel after the 2007 file format are stored with a
// prefix; without it Excel shows #NAME? until the cell is re-entered.
// FILTER and SORT carry an extra _xlws. part.
var future = func() map[string]string {
	m := map[string]string{"FILTER": "_xlfn._xlws.", "SORT": "_xlfn._xlws."}
	for _, f := range strings.Fields(`
		ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST
		BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW
		CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT
		CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT
		COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ECMA.CEILING ERF.PRECISE
		ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE
		FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT
		FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA
		GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS
		IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED
		ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS
		MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NETWORKDAYS.INTL NORM.DIST NORM.INV
		NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC
		PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST
		QUARTILE.EXC QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG RANK.EQ REDUCE
		REGEXEXTRACT REGEXREPLACE REGEXTEST RRI SCAN SEC SECH SEQUENCE SHEET SHEETS
		SINGLE ANCHORARRAY SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T
		T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW TRIMRANGE _TRO_ALL _TRO_LEADING _TRO_TRAILING UNICHAR
		UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST
		WORKDAY.INTL WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST`) {
		m[f] = "_xlfn."
	}
	return m
}()

// spilling functions return arrays; Excel 365 stores formulas using them as
// dynamic arrays so the result spills into neighbouring cells.
var spilling = setOf(`
	BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER FREQUENCY GROUPBY GROWTH
	HSTACK LINEST LOGEST MAKEARRAY MAP MINVERSE MMULT MUNIT PIVOTBY RANDARRAY
	REDUCE REGEXEXTRACT SCAN SEQUENCE SORT SORTBY TAKE TEXTSPLIT TOCOL TOROW TRANSPOSE TREND
	TRIMRANGE _TRO_ALL _TRO_LEADING _TRO_TRAILING UNIQUE VSTACK WRAPCOLS WRAPROWS`)

func setOf(s string) map[string]bool {
	m := map[string]bool{}
	for _, f := range strings.Fields(s) {
		m[f] = true
	}
	return m
}

// Prefixes used in stored formulas.
const (
	xlfn = "_xlfn."
	xlws = "_xlws."
	xlpm = "_xlpm."
	xlop = "_xlop." // a parameter of LAMBDA that may be left out: [b]
)

type token struct {
	text string
	word bool // identifier, function name, reference or number
	call bool // word directly followed by '('
}

// Longest is how long a formula may be to be read at all, eight times what Excel takes. A
// file with one of millions of levels would end the program in what calls itself for
// each (nothing catches a stack that runs over), or keep it busy for hours. A longer
// one stays as it is and reads nothing; the engine cannot work it out.
const Longest = 1 << 16

// lex splits a formula into words and everything else, keeping string
// literals, quoted sheet names and structured references whole.
func lex(f string) []token { return lexInto(make([]token, 0, len(f)/3+2), f) }

// lexInto is lex, with tokens to append to.
func lexInto(out []token, f string) []token {
	if len(f) > Longest {
		return append(out, token{text: f})
	}
	for i := 0; i < len(f); {
		c := f[i]
		switch {
		case c == '"' || c == '\'':
			j := skipQuoted(f, i, c)
			out = append(out, token{text: f[i:j]})
			i = j
		case c == '[':
			j := closeBracket(f, i) // past brackets escaped in it: ['[kg']]
			if j < 0 {
				j = len(f)
			}
			out = append(out, token{text: f[i:j]})
			i = j
		case isWordChar(c) || c == '$' || c == '\\':
			j := i
			for j < len(f) && (isWordChar(f[j]) || f[j] == '$' || f[j] == '\\' || f[j] == '?') {
				j++
			}
			out = append(out, token{text: f[i:j], word: true, call: j < len(f) && f[j] == '('})
			i = j
		default:
			out = append(out, token{text: f[i : i+1]})
			i++
		}
	}
	return out
}

func join(ts []token) string {
	var b strings.Builder
	for _, t := range ts {
		b.WriteString(t.text)
	}
	return b.String()
}

// bare strips storage prefixes from a word.
func bare(w string) string {
	for _, p := range []string{xlfn, xlws, xlpm} {
		if len(w) > len(p) && strings.EqualFold(w[:len(p)], p) {
			w = w[len(p):]
		}
	}
	return w
}

// ToFile converts a formula as written by a person into the form the file
// format stores: future functions get their _xlfn. prefix and LET/LAMBDA
// parameter names their _xlpm. prefix. Already-prefixed text is kept.
func ToFile(f string) string {
	f = atToFile(thisRowToFile(spillRefsToFile(untrimmed(f, xlfn))))
	ts := lex(f)
	bound := boundWords(ts)
	changed := false
	if maybeTakes(f) {
		for i := range functionWords(ts) {
			ts[i].text = xleta + strings.ToUpper(ts[i].text)
			changed = true
		}
	}
	for i, t := range ts {
		if bound[i] { // also when called: LET(f, LAMBDA(x, x+1), f(2))
			if o := optional(t.text); o != "" {
				ts[i].text = xlop + o
			} else if !marked(t.text) {
				ts[i].text = xlpm + bare(t.text)
			}
			changed = true
			continue
		}
		if !t.word || !t.call || i > 0 && ts[i-1].text == "!" || ownCall(t) {
			continue
		}
		name := strings.ToUpper(bare(t.text))
		if p, ok := future[name]; ok {
			ts[i].text = p + name
			changed = true
		}
	}
	if !changed {
		return f
	}
	return join(ts)
}

// Unprefixed lists the functions a stored formula calls without the
// prefix Excel needs (as openpyxl writes them): Excel shows #NAME? for
// the formula until it is entered again. It runs on every formula read,
// so it scans without allocating.
func Unprefixed(stored string) []string {
	var out []string
	for i := 0; i < len(stored); {
		c := stored[i]
		switch {
		case c == '"' || c == '\'':
			i = skipQuoted(stored, i, c)
		case c == '[':
			// Structured references and links hold no calls.
			depth := 0
			for ; i < len(stored); i++ {
				if stored[i] == '[' {
					depth++
				} else if stored[i] == ']' {
					if depth--; depth == 0 {
						i++
						break
					}
				}
			}
		case isWordChar(c) || c == '$' || c == '\\':
			j := i
			for j < len(stored) && (isWordChar(stored[j]) || stored[j] == '$' || stored[j] == '\\') {
				j++
			}
			if j < len(stored) && stored[j] == '(' && (i == 0 || stored[i-1] != '!') {
				name := stored[i:j]
				if _, ok := future[name]; !ok {
					name = strings.ToUpper(name)
				}
				if _, ok := future[name]; ok && !slices.Contains(out, name) {
					out = append(out, name)
				}
			}
			i = j
		default:
			i++
		}
	}
	return out
}

// spillRef is a reference with the spill operator, D2# or Sheet1!$D$2#,
// outside strings (which lex keeps apart).
var spillRef = regexp.MustCompile(`^((?:'(?:[^']|'')+'|[` + NameChars + `]+)!)?\$?[A-Za-z]{1,3}\$?[0-9]+$`)

// spillRefsToFile writes D2# as the file format stores it,
// _xlfn.ANCHORARRAY(D2).
func spillRefsToFile(f string) string {
	return SpillRefs(f, "", func(ref, _ string) string { return xlfn + "ANCHORARRAY(" + ref + ")" })
}

// SpillRefs has fn rewrite, one by one, the references of a formula with the spill
// operator: fn is given D2 or Sheet1!$D$2 of D2# or Sheet1!$D$2#, with the sheet it is
// on (home where it names none), and what it gives stands for all of it.
func SpillRefs(f, home string, fn func(ref, sheet string) string) string {
	if !strings.Contains(f, "#") {
		return f
	}
	ts := lex(f)
	changed := false
	for i := 0; i+1 < len(ts); i++ {
		if ts[i+1].text != "#" || !ts[i].word {
			continue
		}
		// The reference may carry its sheet: Sheet1 ! D2, or 'My Sheet' ! D2.
		start, sheet := i, home
		if i >= 2 && ts[i-1].text == "!" {
			start, sheet = i-2, ts[i-2].text
			if strings.HasPrefix(sheet, "'") {
				sheet = strings.ReplaceAll(strings.Trim(sheet, "'"), "''", "'")
			}
		}
		ref := join(ts[start : i+1])
		if !spillRef.MatchString(ref) {
			continue
		}
		now := fn(ref, sheet)
		if now == ref+"#" {
			continue
		}
		ts[start].text = now
		for k := start + 1; k <= i+1; k++ {
			ts[k].text = ""
		}
		changed = true
		i++
	}
	if !changed {
		return f
	}
	return join(ts)
}

// anchorArray is a spill reference as stored: _xlfn.ANCHORARRAY(D2).
// It is made when first asked for: folding case over every letter
// there is takes milliseconds of each start.
var anchorArray = sync.OnceValue(func() *regexp.Regexp {
	return regexp.MustCompile(`(?i)_xlfn\.ANCHORARRAY\(((?:'(?:[^']|'')+'|[` + NameChars + `]+)?!?\$?[A-Za-z]{1,3}\$?[0-9]+)\)`)
})

// FromFile removes storage prefixes so formulas read as typed in Excel.
func FromFile(f string) string {
	if !strings.Contains(f, "_xl") {
		return f
	}
	f = anchorArray().ReplaceAllString(f, "$1#")
	ts := lex(f)
	for i, t := range ts {
		if t.word && !ownCall(t) {
			ts[i].text = bare(t.text)
		}
	}
	return join(ts)
}

// ownCall tells whether a word is a name of LET that is something else without
// its mark, and so keeps it: a function called, as only a file can have it
// (LET(_xlpm.rate,…,_xlpm.rate(5))), or a cell or a column (readsAsRef).
func ownCall(t token) bool {
	if !isMarked(t.text) {
		return false
	}
	return t.call && IsFunction(bare(t.text)) || !t.call && readsAsRef(bare(t.text))
}

// Spills reports whether a formula uses a function that returns an array,
// so it must be stored as a dynamic array formula.
func Spills(f string) bool {
	for _, t := range lex(f) {
		if t.call && spilling[strings.ToUpper(bare(t.text))] {
			return true
		}
	}
	return false
}

// lambdaParams collects the names LET and LAMBDA declare: for LET every
// other argument but the last, for LAMBDA every argument but the last.
func lambdaParams(ts []token) map[string]bool {
	names := map[string]bool{}
	for i, t := range ts {
		if !t.call {
			continue
		}
		fn := strings.ToUpper(bare(t.text))
		if fn != "LET" && fn != "LAMBDA" {
			continue
		}
		args := topLevelArgs(ts, i+1)
		for k, arg := range args {
			if k == len(args)-1 || fn == "LET" && k%2 == 1 {
				continue
			}
			if len(arg) != 1 || arg[0].call {
				continue
			}
			if o := optional(arg[0].text); fn == "LAMBDA" && o != "" {
				names[strings.ToUpper(o)] = true
			} else if o, ok := optionalStored(arg[0].text); ok {
				names[strings.ToUpper(o)] = true
			} else if arg[0].word {
				names[strings.ToUpper(bare(arg[0].text))] = true
			}
		}
	}
	return names
}

// inLambda tells whether a token stands within a LET or a LAMBDA: what they
// declare is a name of the workbook again after them, =LET(Tax,2,Tax*3)+Tax.
func inLambda(ts []token, i int) bool {
	depth := 0
	for k := i - 1; k > 0; k-- {
		switch ts[k].text {
		case ")", "}":
			depth++
		case "(", "{":
			if depth--; depth < 0 {
				if fn := strings.ToUpper(bare(ts[k-1].text)); ts[k-1].call && (fn == "LET" || fn == "LAMBDA") {
					return true
				}
				depth = 0
			}
		}
	}
	return false
}

// topLevelArgs splits the arguments of the call whose '(' is ts[open],
// dropping surrounding whitespace tokens.
func topLevelArgs(ts []token, open int) [][]token {
	var args [][]token
	var cur []token
	depth := 0
	for i := open; i < len(ts); i++ {
		switch ts[i].text {
		case "(", "{":
			depth++
			if depth == 1 {
				continue
			}
		case ")", "}":
			depth--
			if depth == 0 {
				return append(args, trim(cur))
			}
		case ",", ";":
			if depth == 1 {
				args = append(args, trim(cur))
				cur = nil
				continue
			}
		}
		cur = append(cur, ts[i])
	}
	return append(args, trim(cur))
}

func trim(ts []token) []token {
	for len(ts) > 0 && strings.TrimSpace(ts[0].text) == "" {
		ts = ts[1:]
	}
	for len(ts) > 0 && strings.TrimSpace(ts[len(ts)-1].text) == "" {
		ts = ts[:len(ts)-1]
	}
	return ts
}

// sheetPrefix finds the sheet-name token before each '!' (Data!A1 or
// 'My Data'!A1), skipping external references ([1]Data!A1).
func sheetPrefix(ts []token, i int) (string, bool) {
	if i+1 >= len(ts) || ts[i+1].text != "!" {
		return "", false
	}
	if i > 0 && strings.HasSuffix(ts[i-1].text, "]") {
		return "", false
	}
	t := ts[i].text
	if strings.HasPrefix(t, "'") && strings.HasSuffix(t, "'") && len(t) >= 2 {
		return strings.ReplaceAll(t[1:len(t)-1], "''", "'"), true
	}
	if ts[i].word {
		return t, true
	}
	return "", false
}

// RenameSheet rewrites references to sheet from as references to sheet to.
func RenameSheet(f, from, to string) string {
	if !strings.Contains(f, "!") {
		return f
	}
	ts := lex(f)
	changed := false
	for i := range ts {
		if name, ok := sheetPrefix(ts, i); ok && strings.EqualFold(name, from) {
			ts[i].text = grid.QuoteSheet(to)
			changed = true
		}
	}
	if !changed {
		return f
	}
	return join(ts)
}

// OwnSheet leaves out the name of a sheet from references to it, for a formula
// on that sheet.
func OwnSheet(f, sheet string) string {
	if !strings.Contains(f, "!") {
		return f
	}
	ts := lex(f)
	var out []token
	for i := 0; i < len(ts); i++ {
		// After a : the name ends a run of sheets, Jan:Mar!A1.
		if name, ok := sheetPrefix(ts, i); ok && strings.EqualFold(name, sheet) && (i == 0 || ts[i-1].text != ":") {
			i++
			continue
		}
		out = append(out, ts[i])
	}
	if len(out) == len(ts) {
		return f
	}
	return join(out)
}

// RefersToSheet reports whether a formula references the named sheet.
func RefersToSheet(f, sheet string) bool {
	if !strings.Contains(f, "!") {
		return false
	}
	ts := lex(f)
	for i := range ts {
		if name, ok := sheetPrefix(ts, i); ok && strings.EqualFold(name, sheet) {
			return true
		}
	}
	return false
}

// DropSheet replaces references to a deleted sheet with #REF!, as Excel
// does.
func DropSheet(f, sheet string) string {
	if !strings.Contains(f, "!") {
		return f
	}
	ts := lex(f)
	var out []token
	changed := false
	for i := 0; i < len(ts); i++ {
		if name, ok := sheetPrefix(ts, i); ok && strings.EqualFold(name, sheet) {
			// Swallow Sheet ! ref [: ref].
			j := i + 2
			if j < len(ts) && ts[j].word {
				j++
				if j+1 < len(ts) && ts[j].text == ":" && ts[j+1].word {
					j += 2
				}
			}
			out = append(out, token{text: "#REF!"})
			i = j - 1
			changed = true
			continue
		}
		out = append(out, ts[i])
	}
	if !changed {
		return f
	}
	return join(out)
}

// DropTables replaces references to the Excel tables of a deleted sheet with
// #REF!, whole ones and those to a part (Sales[Net]), as Excel does.
func DropTables(f string, tables []string) string {
	for _, name := range tables {
		if !mayUse(f, name) {
			continue
		}
		ts := lex(f)
		var bound map[int]bool
		var out []token
		changed := false
		for i := 0; i < len(ts); i++ {
			if end, other := otherBook(ts, i); other {
				out = append(out, ts[i:end+1]...)
				i = end
				continue
			}
			table, spec, end, ok := tableAt(ts, i)
			if ok && table != "" && strings.EqualFold(table, name) {
				if spec == "" && bound == nil {
					bound = parameterUses(ts, name)
				}
				if spec != "" || !bound[i] {
					out = append(out, token{text: "#REF!"})
					i, changed = end, true
					continue
				}
			}
			out = append(out, ts[i])
		}
		if changed {
			f = join(out)
		}
	}
	return f
}
