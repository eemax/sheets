package formula

import (
	"fmt"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf16"

	"github.com/eemax/sheets/internal/grid"
)

// Names of cells and ranges: Excel's rules for them, and the text of
// formulas using them. The rules are what Excel itself accepted and
// refused, asked through Graph (see TestCheckName), and its documented
// limit of 255 characters.

// CheckName tells why Excel refuses a name, with one it accepts; nil when
// it takes it.
func CheckName(name string) error {
	why := nameFault(name)
	if why == "" {
		return nil
	}
	if s := suggestName(name); s != "" && name != "" {
		why += "; " + s + " would do"
	}
	return fmt.Errorf("%q cannot be a name in Excel: %s", name, why)
}

var r1c1Start = regexp.MustCompile(`^(?:[Rr]([0-9]*)(?:[Cc]([0-9]*))?|[Cc]([0-9]*))`)

// Defined names and LET parameters have the same spelling rules, but
// differ in which words that look like references are allowed.
func nameSpelling(name string) string {
	if name == "" {
		return "it is empty"
	}
	if n := len(utf16.Encode([]rune(name))); n > 255 {
		return fmt.Sprintf("it has %d characters, and 255 is the most", n)
	}
	for i, r := range name {
		switch {
		case unicode.IsSpace(r):
			return "names hold no spaces"
		case i == 0 && !(unicode.IsLetter(r) || r == '_' || r == '\\'):
			return `names begin with a letter, _ or \`
		case !nameRune(r):
			return fmt.Sprintf(`names hold letters, digits, _ . \ and ?, not %q`, r)
		}
	}
	return ""
}

func nameFault(name string) string {
	if why := nameSpelling(name); why != "" {
		return why
	}
	up := strings.ToUpper(name)
	switch up {
	case "TRUE", "FALSE":
		return "it is a value"
	case "R", "C", "RC":
		return "Excel reads R and C alone as the row and column of a cell"
	}
	if p, ok := parseRef(name); ok && p.kind == cellRef {
		return "it is a cell"
	}
	// Cells in R1C1 style: Excel refuses whatever begins as one (C5x,
	// R1C1x), not only those that are one.
	if m := r1c1Start.FindStringSubmatch(name); m != nil {
		row, col := within1(m[1], grid.MaxRows), within1(m[2], grid.MaxCols) || within1(m[3], grid.MaxCols)
		if row || col && (m[1] == "" || row) {
			return "it begins like a cell in R1C1 style, as Excel reads R2 and C5"
		}
	}
	return ""
}

// nameRune tells whether a name may hold r after its first character.
// Outside ASCII Excel takes some symbols too (a€b); which, excelize knows
// (see xlsx.Editor.SetName).
func nameRune(r rune) bool {
	if r < 128 {
		return unicode.IsLetter(r) || unicode.IsDigit(r) || strings.ContainsRune(`_.\?`, r)
	}
	return unicode.IsLetter(r) || unicode.IsMark(r) || unicode.IsNumber(r) || unicode.IsSymbol(r) || unicode.IsPunct(r)
}

func within1(digits string, most int) bool {
	n, err := strconv.Atoi(digits)
	return err == nil && n >= 1 && n <= most
}

// suggestName is a name Excel takes that is close to one it refuses, or "".
func suggestName(name string) string {
	var b strings.Builder
	for i, r := range name {
		switch {
		case i == 0 && unicode.IsDigit(r):
			b.WriteByte('_')
			b.WriteRune(r)
		case i == 0 && !unicode.IsLetter(r) && r != '_' && r != '\\', !nameRune(r):
			b.WriteByte('_')
		default:
			b.WriteRune(r)
		}
	}
	s := b.String()
	letters := 0
	for letters < len(s) && isAlpha(s[letters]) {
		letters++
	}
	for _, try := range []string{s, s[:letters] + "_" + s[letters:], s + "_"} {
		if try != name && nameFault(try) == "" {
			return try
		}
	}
	return ""
}

// NameIn tells whose name a word is: the sheet it is looked up on, "" for
// the workbook as a whole. It answers whether a word there means the name
// asked about (one of a sheet's own hides the workbook's on that sheet).
type NameIn func(sheet string) bool

// RenameName rewrites the uses of a name in a formula, on sheet home (""
// for text that belongs to no sheet: a chart's, or another name's of the
// workbook). mine tells on which sheets the word means the name renamed.
// Text in strings, sheet names, table references, function calls and the
// parameters of LET and LAMBDA called the same stay.
func RenameName(f, home, from, to string, mine NameIn) string {
	if !mayUse(f, from) {
		return f
	}
	ts := lex(f)
	at := nameUses(ts, home, from, mine)
	if len(at) == 0 {
		return f
	}
	for _, i := range at {
		ts[i].text = to
	}
	return join(ts)
}

// UsesName tells whether a formula uses a name (see RenameName).
func UsesName(f, home, name string, mine NameIn) bool {
	return mayUse(f, name) && len(nameUses(lex(f), home, name, mine)) > 0
}

// UnqualifiedNames lists the names a formula looks up on its own sheet,
// among candidates keyed by upper-case name. A name written with a sheet
// (even its own), or with [0]! for the workbook, won't change sheets.
// Dynamic marks an INDIRECT whose text may itself be a local name.
func UnqualifiedNames(f string, candidates map[string]string) (used []string, dynamic bool) {
	ts := lex(f)
	seen := map[string]bool{}
	for i, t := range ts {
		if t.call && strings.EqualFold(bare(t.text), "INDIRECT") {
			// A literal name can be checked here. A computed one can
			// change on the next calculation even if it is safe today.
			args := trim(ts[i+2:])
			if len(args) < 2 || (args[1].text != ")" && args[1].text != ",") || !strings.HasPrefix(args[0].text, `"`) {
				dynamic = true
				continue
			}
			text := strings.TrimSpace(strings.Trim(args[0].text, `"`))
			if name := candidates[strings.ToUpper(text)]; name != "" {
				if !seen[name] {
					used = append(used, name)
					seen[name] = true
				}
			} else if _, err := grid.ParseRange(text); err != nil {
				dynamic = true
			}
			continue
		}
		if !t.word {
			continue
		}
		if name := candidates[strings.ToUpper(t.text)]; name != "" && !seen[name] {
			seen[name] = true
			if len(nameUses(ts, "", name, nil)) > 0 {
				used = append(used, name)
			}
		}
	}
	return used, dynamic
}

// RenameClash tells why a formula using the name from would mean something
// else once it is called to: "" when it would not.
func RenameClash(f, home, from, to string, mine NameIn) string {
	if !mayUse(f, from) {
		return ""
	}
	ts := lex(f)
	bound := parameterUses(ts, to)
	// A name's own formula has its parameters as the file stores them
	// (_xlpm.x). Excel tells them from a name x by that; nobody who reads
	// LET(x,2,x*x) can.
	for i := range parameterUses(ts, xlpm+to) {
		bound[i] = true
	}
	at := nameUses(ts, home, from, mine)
	// Between two words that could be columns, a : makes them so.
	now := slices.Clone(ts)
	for _, i := range at {
		now[i].text = to
	}
	column := func(i int) bool {
		if i < 0 || i >= len(now) || !now[i].word {
			return false
		}
		p, ok := parseRef(now[i].text)
		return ok && p.kind == colRef
	}
	for _, i := range at {
		for _, d := range []int{1, -1} {
			if j := i + d; j >= 0 && j < len(now) && now[j].text == ":" && column(i) && column(j+d) {
				return "Excel would read " + now[min(i, j+d)].text + ":" + now[max(i, j+d)].text + " there as columns"
			}
		}
	}
	for _, i := range at {
		switch {
		case ts[i].call && IsFunction(to):
			return strings.ToUpper(to) + " is a function"
		case bound[i] && (i == 0 || ts[i-1].text != "!"):
			return "LET or LAMBDA there has a parameter " + to
		}
	}
	return ""
}

// mayUse is a quick look, before reading a formula: whether the name is in
// its text at all.
func mayUse(f, name string) bool {
	return len(f) >= len(name) && strings.Contains(strings.ToLower(f), strings.ToLower(name)) || !ascii(name) && f != ""
}

func ascii(s string) bool {
	for i := 0; i < len(s); i++ {
		if s[i] > 127 {
			return false
		}
	}
	return true
}

// nameUses finds the words of a formula that are the name. With no
// lookup (mine nil), give just the words without a qualifier.
func nameUses(ts []token, home, name string, mine NameIn) []int {
	var out []int
	var bound map[int]bool
	text := func(i int) string {
		if i < 0 || i >= len(ts) {
			return ""
		}
		return ts[i].text
	}
	column := func(i int) bool {
		if i < 0 || i >= len(ts) || !ts[i].word {
			return false
		}
		p, ok := parseRef(ts[i].text)
		return ok && p.kind == colRef
	}
	for i := 0; i < len(ts); i++ {
		if ts[i].text == "#" {
			if end := errorLiteral(ts, i); end > i {
				i = end
				if text(i) == "!" && i+1 < len(ts) && ts[i+1].word {
					i++ // #REF!Rate: on a sheet that is gone
				}
			}
			continue
		}
		if !ts[i].word || !strings.EqualFold(ts[i].text, name) {
			continue
		}
		if next := text(i + 1); next == "!" || strings.HasPrefix(next, "[") {
			continue // a sheet, or a table
		}
		if _, _, at, _ := sheetSpan(ts, i); at >= 0 {
			continue // the first sheet of Jan:Mar!A1
		}
		if text(i-1) == "!" {
			if sheet, ok := qualifiedBy(ts, i-2); ok && mine != nil && mine(sheet) {
				out = append(out, i)
			}
			continue
		}
		if ts[i].call && IsFunction(name) {
			continue
		}
		if column(i) && (text(i+1) == ":" && column(i+2) || text(i-1) == ":" && column(i-2)) {
			continue // the columns TAX:VAT
		}
		if bound == nil {
			bound = parameterUses(ts, name)
		}
		if !bound[i] && (mine == nil || mine(home)) {
			out = append(out, i)
		}
	}
	return out
}

// qualifiedBy reads what stands before the ! at ts[i+1]: a sheet, or "" for
// this workbook as a whole ([0]!Rate, as files store Book.xlsx!Rate); false
// for another workbook.
func qualifiedBy(ts []token, i int) (string, bool) {
	if i < 0 {
		return "", false
	}
	t := ts[i].text
	if t == "[0]" {
		return "", true
	}
	if strings.HasPrefix(t, "[") || i > 0 && strings.HasPrefix(ts[i-1].text, "[") && ts[i-1].text != "[0]" {
		return "", false
	}
	if len(t) >= 2 && t[0] == '\'' {
		t = strings.ReplaceAll(t[1:len(t)-1], "''", "'")
		t = strings.TrimPrefix(t, "[0]")
		return t, !strings.Contains(t, "[")
	}
	return t, ts[i].word
}

// parameterUses finds the words of a formula that mean a LET or LAMBDA
// parameter of the given name: where it is declared, and what follows it
// up to the end of its call (for LET, past its own value).
func parameterUses(ts []token, name string) map[int]bool {
	out := map[int]bool{}
	for i, t := range ts {
		if !t.call {
			continue
		}
		fn := strings.ToUpper(bare(t.text))
		if fn != "LET" && fn != "LAMBDA" {
			continue
		}
		args := argSpans(ts, i+1)
		for k := 0; k < len(args)-1; k++ {
			if fn == "LET" && k%2 == 1 {
				continue
			}
			lo, hi := args[k][0], args[k][1]
			for lo < hi && strings.TrimSpace(ts[lo].text) == "" {
				lo++
			}
			for lo < hi && strings.TrimSpace(ts[hi-1].text) == "" {
				hi--
			}
			if hi-lo != 1 || !strings.EqualFold(strings.Trim(ts[lo].text, "[]"), name) {
				continue
			}
			out[lo] = true
			from := k + 1
			if fn == "LET" {
				from = k + 2
			}
			if from < len(args) {
				for j := args[from][0]; j < args[len(args)-1][1]; j++ {
					out[j] = true
				}
			}
		}
	}
	return out
}

// argSpans gives the tokens of each argument of the call whose ( is
// ts[open], from the first to past the last.
func argSpans(ts []token, open int) [][2]int {
	var out [][2]int
	depth, start := 0, open+1
	for i := open; i < len(ts); i++ {
		switch ts[i].text {
		case "(", "{":
			depth++
		case ")", "}":
			if depth--; depth == 0 {
				return append(out, [2]int{start, i})
			}
		case ",", ";":
			if depth == 1 {
				out = append(out, [2]int{start, i})
				start = i + 1
			}
		}
	}
	return append(out, [2]int{start, len(ts)})
}

// Reference is a reference made fixed ($A$1, with its sheet), as a name
// keeps it; unqualified ones are on home.
func Reference(home string, rg grid.Range) string {
	cell := func(r, c int) string { return "$" + grid.ColName(c) + "$" + strconv.Itoa(r) }
	out := grid.QuoteSheet(home) + "!"
	switch {
	case rg.R1 == 1 && rg.R2 == grid.MaxRows:
		return out + "$" + grid.ColName(rg.C1) + ":$" + grid.ColName(rg.C2)
	case rg.C1 == 1 && rg.C2 == grid.MaxCols:
		return out + "$" + strconv.Itoa(rg.R1) + ":$" + strconv.Itoa(rg.R2)
	case rg.R1 == rg.R2 && rg.C1 == rg.C2:
		return out + cell(rg.R1, rg.C1)
	}
	return out + cell(rg.R1, rg.C1) + ":" + cell(rg.R2, rg.C2)
}

// Unfixed lists the references of a formula a name cannot keep: those
// without their sheet, or without $, which would move with the cell the
// name is used in.
func Unfixed(f string) []string {
	ps := tokenize(f)
	var out []string
	for i, p := range ps {
		if !p.isRef {
			continue
		}
		second := i >= 2 && !ps[i-1].isRef && ps[i-1].text == ":" && ps[i-2].isRef
		if !p.qualified && !second || p.kind != rowRef && !p.colAbs || p.kind != colRef && !p.rowAbs {
			out = append(out, p.render())
		}
	}
	return out
}
