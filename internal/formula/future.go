package formula

import (
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// [MS-XLSX] Functions and Formulas (future-function-list and
// worksheet-only-function-list), plus newer calls from Microsoft Support's
// Excel functions (alphabetical). Without the prefix Excel shows #NAME?
// until the cell is re-entered. Worksheet-only calls carry an extra _xlws.
var future = func() map[string]string {
	m := map[string]string{"FILTER": xlfn + xlws, "PY": xlfn + xlws, "SORT": xlfn + xlws}
	for _, f := range strings.Fields(`
		ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST
		BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW
		CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT
		CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COPILOT COT
		COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DETECTLANGUAGE DROP ENCODEURL ENTITY ERF.PRECISE
		ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE
		FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT
		FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMATNUMBER FORMULATEXT GAMMA
		GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS
		IMAGE IMCOSH IMCOT IMCSC IMCSCH IMPORTCSV IMPORTTEXT IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED
		ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV LONGTEXT MAKEARRAY MAP MAXIFS MINIFS
		MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV
		NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC
		PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST
		PQSOURCE PYTHON_STR PYTHON_TYPE PYTHON_TYPENAME QUARTILE.EXC QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG RANK.EQ REDUCE
		REGEXEXTRACT REGEXREPLACE REGEXTEST RRI SCAN SEC SECH SEQUENCE SHEET SHEETS
		SINGLE ANCHORARRAY SKEW.P SORTBY STDEV.P STDEV.S STOCKHISTORY SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T
		T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW TRANSLATE TRIMRANGE _TRO_ALL _TRO_LEADING _TRO_TRAILING UNICHAR
		UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST
		WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST`) {
		m[f] = xlfn
	}
	return m
}()

// spilling functions return arrays; Excel 365 stores formulas using them as
// dynamic arrays so the result spills into neighbouring cells.
var spilling = setOf(`
	BYCOL BYROW CHOOSECOLS CHOOSEROWS COPILOT DROP EXPAND FILTER FREQUENCY GROUPBY GROWTH
	HSTACK IMPORTCSV IMPORTTEXT LINEST LOGEST MAKEARRAY MAP MINVERSE MMULT MUNIT PIVOTBY PY RANDARRAY
	REDUCE REGEXEXTRACT SCAN SEQUENCE SORT SORTBY STOCKHISTORY TAKE TEXTSPLIT TOCOL TOROW TRANSPOSE TREND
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
	xll  = "_xll."
	xlws = "_xlws."
	xlpm = "_xlpm."
	xlop = "_xlop." // a parameter of LAMBDA that may be left out: [b]
)

type token struct {
	text      string
	word      bool // identifier, function name, reference or number
	call      bool // word directly followed by '('
	parameter bool // not the first sheet of a span (see lexInto)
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
	// LET(s,D!A1,SUM(s:D!A4)) is one range on D, not sheets s through D.
	if maySpan(f) && mayDeclare(f) {
		for i := range boundWords(out) {
			out[i].parameter = true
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

func hasMark(w, mark string) bool {
	return len(w) > len(mark) && strings.EqualFold(w[:len(mark)], mark)
}

// BareName removes storage marks, except where the mark itself tells us the
// call is a function and not a misspelling or a workbook name. Keep _xll.
// even on a familiar name: an add-in's SUM need not be Excel's.
func BareName(w string) string {
	if len(w) == 0 || w[0] != '_' {
		return w
	}
	stored := w
	for _, p := range []string{xlfn, xlws, xlpm} {
		if hasMark(w, p) {
			w = w[len(p):]
		}
	}
	if hasMark(stored, xlfn) && !listed(w) {
		return stored
	}
	return w
}

func bare(w string) string { return BareName(w) }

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
				name, prefix := stored[i:j], ""
				if name[0] == '_' && !isMarked(name) {
					// _xlfn.PY lacks _xlws.; _xlpm.PY is a local name.
					plain := bare(name)
					prefix, name = name[:len(name)-len(plain)], plain
				}
				if _, ok := future[name]; !ok {
					name = strings.ToUpper(name)
				}
				if want, ok := future[name]; ok && !strings.EqualFold(prefix, want) && !slices.Contains(out, name) {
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

// FromFile removes the storage prefixes we can restore on writing.
func FromFile(f string) string {
	if !strings.Contains(f, "_") {
		return f
	}
	ts := lex(f)
	showSpills(ts)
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
	for i := 0; i < len(ts); i++ {
		if a, b, at, other := sheetSpan(ts, i); at >= 0 {
			left, right := strings.EqualFold(a, from), strings.EqualFold(b, from)
			if !other && (left || right) {
				if left {
					a = to
				}
				if right {
					b = to
				}
				prefix := a + ":" + b
				if grid.QuoteSheet(a) != a || grid.QuoteSheet(b) != b {
					// [0] means this workbook. It cannot stand outside
					// the quotes of a sheet prefix.
					if i > 0 && ts[i-1].text == "[0]" {
						ts[i-1].text = ""
					}
					prefix = grid.QuoteSheet(prefix)
				}
				ts[i].text = prefix
				clear(ts[i+1 : at])
				changed = true
			}
			i = at
			continue
		}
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
		if _, _, at, _ := sheetSpan(ts, i); at >= 0 {
			out = append(out, ts[i:at+1]...)
			i = at
			continue
		}
		if name, ok := sheetPrefix(ts, i); ok && strings.EqualFold(name, sheet) {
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
	return refersToSheet(f, sheet, false)
}

// EndsSpan reports a sheet at either end of a local 3-D reference, even
// one to a name rather than to cells.
func EndsSpan(f, sheet string) bool {
	return refersToSheet(f, sheet, true)
}

func refersToSheet(f, sheet string, spansOnly bool) bool {
	if !strings.Contains(f, "!") || spansOnly && !strings.Contains(f, ":") {
		return false
	}
	ts := lex(f)
	for i := 0; i < len(ts); i++ {
		if a, b, at, other := sheetSpan(ts, i); at >= 0 {
			if !other && (strings.EqualFold(a, sheet) || strings.EqualFold(b, sheet)) {
				return true
			}
			i = at
			continue
		}
		if name, ok := sheetPrefix(ts, i); !spansOnly && ok && strings.EqualFold(name, sheet) {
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
		// Deleting either end of a local span is refused by the editor.
		// Leave a span in another workbook alone too, including its last sheet.
		if _, _, at, _ := sheetSpan(ts, i); at >= 0 {
			out = append(out, ts[i:at+1]...)
			i = at
			continue
		}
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
	return lostAnchors(join(out))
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
			f = lostAnchors(join(out))
		}
	}
	return f
}
