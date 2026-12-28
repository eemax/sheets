package xlsx

import (
	"fmt"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// What a sheet brought from another workbook reads there: itself, which comes,
// and other sheets, tables and names, which do not. Excel would link to the
// other file. Here what reads them stays as it shows: a formula as its value.

// broughtName is a name of the other workbook.
type broughtName struct {
	el          *node
	name, scope string // scope: its sheet, "" for the workbook's
	text        string
	asked       bool
	lacks       []string // what it reads that does not come
	wanted      bool     // something that comes reads it
}

// readNames reads the names of the other workbook.
func (b *bringing) readNames() {
	list := b.book.kid("definedNames")
	if list == nil {
		return
	}
	for _, d := range list.kids {
		n := &broughtName{el: d, name: d.get("name"), text: strings.TrimPrefix(formula.FromFile(strings.TrimSpace(d.text)), "=")}
		if v := d.get("localSheetId"); v != "" {
			if i, err := strconv.Atoi(v); err == nil && i < len(b.order) {
				n.scope = b.order[i]
			}
		}
		b.names = append(b.names, n)
	}
}

// name is what a word means on the sheet brought; nil for no name.
func (b *bringing) name(word string) *broughtName {
	var found *broughtName
	for _, n := range b.names {
		if strings.EqualFold(n.name, word) && !strings.HasPrefix(n.name, "_xlnm.") {
			if strings.EqualFold(n.scope, b.own) && n.scope != "" {
				return n
			}
			if n.scope == "" {
				found = n
			}
		}
	}
	return found
}

// table is a table of the other workbook, with its sheet.
func (b *bringing) table(name string) (sheet string, ok bool) {
	for _, s := range b.from.Sheets {
		for _, t := range s.Tables {
			if strings.EqualFold(t.Name, name) {
				return s.Name, true
			}
		}
	}
	return "", false
}

const (
	anotherBook = "another workbook"
	aPivot      = "a pivot table"
	inText      = "places named in a text (INDIRECT)"
)

// lacks tells what a formula of the sheet reads that does not come with it, in
// words; nothing for one that can come. where are the cells a text in it may be
// put together from.
func (b *bringing) lacks(f string, uses *[]*broughtName) (out []string) {
	add := func(what string) {
		if !slices.Contains(out, what) {
			out = append(out, what)
		}
	}
	if !strings.ContainsFunc(f, func(r rune) bool { return r >= 'A' || r == '!' }) {
		return nil // no letters: nothing is named
	}
	d := formula.DepsOf(f)
	if d.External {
		add(anotherBook)
	}
	other := func(sheet string) bool { return sheet != "" && !strings.EqualFold(sheet, b.own) }
	for _, r := range d.Refs {
		if other(r.Sheet) {
			add(b.asNamed(r.Sheet))
		}
	}
	for _, s := range d.Spans {
		add(s.First + ":" + s.Last)
	}
	b.fills(f, func(_ string, at [2]int) string {
		for _, what := range b.arrays[at] {
			add(what)
		}
		return ""
	})
	elsewhere := map[string]bool{}
	for _, n := range d.Scoped {
		if other(n.Sheet) {
			add(b.asNamed(n.Sheet))
			elsewhere[strings.ToLower(n.Name)] = true
		}
	}
	for _, t := range d.Tables {
		if t == "" {
			continue
		}
		if sheet, ok := b.table(t); !ok {
			add(t)
		} else if other(sheet) {
			add(sheet)
		}
	}
	for _, w := range b.words(f, d) {
		if elsewhere[strings.ToLower(w)] {
			continue
		}
		n := b.name(w)
		if n == nil {
			if sheet, ok := b.table(w); !ok {
				add(w + ", a name " + b.file + " does not have")
			} else if other(sheet) {
				add(sheet)
			}
			continue
		}
		if !n.asked {
			n.asked = true
			n.lacks = b.lacks(n.text, nil)
		}
		for _, what := range n.lacks {
			add(what)
		}
		if uses != nil {
			*uses = append(*uses, n)
		}
	}
	if up := strings.ToUpper(f); strings.Contains(up, "INDIRECT") || strings.Contains(up, "GETPIVOTDATA") || strings.Contains(up, "CUBE") {
		for _, fn := range formula.CalledFunctions(f) {
			switch {
			case fn == "GETPIVOTDATA":
				add(aPivot)
			case strings.HasPrefix(fn, "CUBE"):
				add("a data model")
			case fn == "INDIRECT" && b.namesPlaces(f):
				add(inText)
			}
		}
	}
	return out
}

// words are the names a formula uses. One that LET or LAMBDA calls a value by
// counts where the formula uses it outside of that too: LET(Tax,2,Tax)+Tax.
func (b *bringing) words(f string, d formula.Deps) []string {
	out := d.Names
	if up := strings.ToUpper(f); !strings.Contains(up, "LET(") && !strings.Contains(up, "LAMBDA(") {
		return out
	}
	for _, n := range b.names {
		is := func(w string) bool { return strings.EqualFold(w, n.name) }
		if !slices.ContainsFunc(out, is) && b.name(n.name) == n && formula.UsesName(f, b.own, n.name, func(string) bool { return true }) {
			out = append(out[:len(out):len(out)], n.name)
		}
	}
	return out
}

// asNamed is a sheet as the other workbook spells it.
func (b *bringing) asNamed(sheet string) string {
	for _, s := range b.order {
		if strings.EqualFold(s, sheet) {
			return s
		}
	}
	return sheet
}

var quotedText = regexp.MustCompile(`"(?:[^"]|"")*"`)

// namesPlaces tells whether a text that INDIRECT makes a reference of may name
// more than cells of the sheet itself: a text in the formula, in a name it uses or
// in a cell one of them reads is a sheet, a name or a table, or has one in it.
func (b *bringing) namesPlaces(f string) bool { return b.namesIn(f, map[any]bool{}) }

// namesIn goes through each name and cell once: seen has them.
func (b *bringing) namesIn(f string, seen map[any]bool) bool {
	named := func(t string) bool {
		if strings.ContainsAny(t, "![") {
			return true
		}
		t = strings.TrimSpace(t)
		_, table := b.table(t)
		return table || b.name(t) != nil || slices.ContainsFunc(b.order, func(s string) bool { return strings.EqualFold(s, t) })
	}
	in := func(r grid.Range) (found bool) {
		b.sheet.Each(r.Intersect(b.sheet.Used()), func(row, col int, c *grid.Cell) {
			at := [2]int{row, col}
			if found || seen[at] {
				return
			}
			seen[at] = true
			now := b.from.Value(b.sheet, row, col)
			found = now != nil && (now.Pending || now.Kind == grid.Text && named(now.Text)) || c.Formula != "" && b.textNames(c.Formula, seen)
		})
		return found
	}
	if formula.GivesArg(f, "ADDRESS", 5) { // the sheet
		return true
	}
	if slices.Contains(formula.Numbers(f), 33) && slices.ContainsFunc(formula.CalledFunctions(f), func(fn string) bool { return fn == "CHAR" || fn == "UNICHAR" }) {
		return true // !
	}
	for _, t := range quotedText.FindAllString(f, -1) {
		if named(strings.ReplaceAll(t[1:len(t)-1], `""`, `"`)) {
			return true
		}
	}
	d := formula.DepsOf(f)
	for _, r := range d.Refs {
		if in(r.Range) {
			return true
		}
	}
	for _, t := range b.tables {
		if slices.ContainsFunc(d.Tables, func(name string) bool { return name == "" || strings.EqualFold(name, t.name) }) && in(t.ref) {
			return true
		}
	}
	// What these read is not in the formula: any cell, then.
	if fns := formula.Calls(f); slices.Contains(fns, "OFFSET") || slices.Index(fns, "INDIRECT") != lastIndex(fns, "INDIRECT") {
		if in(b.sheet.Used()) {
			return true
		}
	}
	for _, w := range b.words(f, d) {
		if n := b.name(w); n != nil && !seen[n] {
			seen[n] = true
			if b.namesIn(n.text, seen) {
				return true
			}
		}
	}
	return false
}

// textNames is namesIn for the formula of a cell that is read, whose stored result
// need not be the one it has: it matters where it makes a text.
func (b *bringing) textNames(f string, seen map[any]bool) bool {
	return strings.ContainsAny(f, `"&`) && b.namesIn(f, seen)
}

func lastIndex(list []string, s string) int {
	for i := len(list) - 1; i >= 0; i-- {
		if list[i] == s {
			return i
		}
	}
	return -1
}

// ofBook tells whether a formula, or a name it uses, tells of the workbook it is
// in: which sheet this is, or how many there are. Its result there is none here.
func (b *bringing) ofBook(f string) bool {
	return b.calls(f, map[*broughtName]bool{}, "SHEET", "SHEETS")
}

func (b *bringing) calls(f string, seen map[*broughtName]bool, fns ...string) bool {
	if slices.ContainsFunc(formula.CalledFunctions(f), func(fn string) bool { return slices.Contains(fns, fn) }) {
		return true
	}
	if len(b.names) == 0 {
		return false
	}
	for _, w := range b.words(f, formula.DepsOf(f)) {
		if n := b.name(w); n != nil && !seen[n] {
			seen[n] = true
			if b.calls(n.text, seen, fns...) {
				return true
			}
		}
	}
	return false
}

// fills has fn rewrite what a formula reads of the sheet's dynamic arrays by where they
// begin (D2#); "" leaves it.
func (b *bringing) fills(f string, fn func(ref string, at [2]int) string) string {
	if strings.Contains(f, "ANCHORARRAY(") { // as a rule's stands in the file
		return formula.ToFile(b.fills(formula.FromFile(f), fn))
	}
	return formula.SpillRefs(f, b.own, func(ref, sheet string) string {
		row, col, ok := grid.ParseCell(strings.ReplaceAll(ref[strings.LastIndexByte(ref, '!')+1:], "$", ""))
		if ok && strings.EqualFold(sheet, b.own) {
			if now := fn(ref, [2]int{row, col}); now != "" {
				return now
			}
		}
		return ref + "#"
	})
}

// stay finds the formulas that cannot come. One that reads an array by where it begins
// stays with it: only the array's values come, and D2# is #REF! over those.
func (b *bringing) stay() {
	b.arrays = map[[2]int][]string{}
	for again := true; again; {
		again = false
		b.sheet.Each(b.sheet.Used(), func(row, col int, c *grid.Cell) {
			at := [2]int{row, col}
			if c.Formula == "" || b.arrays[at] != nil {
				return
			}
			if lacks := b.lacks(strings.TrimPrefix(strings.TrimSpace(c.Formula), "="), nil); len(lacks) > 0 {
				b.arrays[at], again = lacks, true
				b.stays[at] = andList(lacks)
			}
		})
		again = again && len(b.sheet.Spills) > 0 // which another may read
		for _, n := range b.names {              // one may read an array that stays
			n.asked = false
		}
	}
	b.sheet.Each(b.sheet.Used(), func(row, col int, c *grid.Cell) {
		if c.Formula != "" && b.arrays[[2]int{row, col}] == nil {
			b.comes(c.Formula) // with the names it uses
		}
	})
}

// comes tells whether a formula can come as it is, and what it lacks where it
// cannot. What it uses then comes too.
func (b *bringing) comes(f string) (what string, ok bool) {
	f = strings.TrimPrefix(strings.TrimSpace(f), "=")
	var uses []*broughtName
	if lacks := b.lacks(f, &uses); len(lacks) > 0 {
		return andList(lacks), false
	}
	for _, n := range uses {
		b.want(n)
	}
	return "", true
}

// want has a name come, with those it uses.
func (b *bringing) want(n *broughtName) {
	if n.wanted {
		return
	}
	n.wanted = true
	var uses []*broughtName
	b.lacks(n.text, &uses)
	for _, u := range uses {
		b.want(u)
	}
}

// andList is a list in words, cut where it is long.
func andList(list []string) string {
	if len(list) > 3 {
		list = append(slices.Clone(list[:3]), fmt.Sprintf("%d more", len(list)-3))
	}
	if len(list) < 2 {
		return strings.Join(list, "")
	}
	return strings.Join(list[:len(list)-1], ", ") + " and " + list[len(list)-1]
}

// renamed is a formula as the copy has it: what named the sheet, or a table of
// it, names the copy.
func (b *bringing) renamed(f string) string {
	if b.own != b.to {
		f = formula.RenameSheet(f, b.own, b.to)
	}
	for _, t := range b.tables {
		if t.name != t.to {
			f = formula.RenameTable(f, t.name, t.to)
		}
	}
	return f
}

// valued puts the values of single cells that do not come in a rule's formula:
// =A1>Rates!$B$1 is =A1>0.25. ok is false where that does not do.
func (b *bringing) valued(f string) (string, bool) {
	f = strings.TrimPrefix(strings.TrimSpace(f), "=")
	f = b.spread(b.unnamed(f))
	ok := true
	f = formula.FixedRefs(f, b.own, func(ref, home string) string {
		if strings.EqualFold(home, b.own) {
			return ref
		}
		at := ref[strings.LastIndexByte(ref, '!')+1:]
		row, col, cell := grid.ParseCell(strings.ReplaceAll(at, "$", ""))
		// FixedRefs gives Jan:Mar as a whole. No single sheet (not
		// even Mar) can supply the value of such a reference.
		s := b.from.Sheet(home)
		if !cell || strings.Count(at, "$") != 2 || s == nil {
			ok = false
			return ref
		}
		text, known := b.literal(b.from.Value(s, row, col))
		ok = ok && known
		return "\x01" + text // the sheet's name still stands before it
	})
	f = sheetBefore.ReplaceAllString(f, "")
	if !ok {
		return "", false
	}
	_, ok = b.comes(f)
	return f, ok
}

// spread puts the cells an array filled where a formula reads it by where it begins and
// only its values come: D2:D9 for D2#.
func (b *bringing) spread(f string) string {
	return b.fills(f, func(ref string, at [2]int) string {
		i := slices.IndexFunc(b.sheet.Spills, func(r grid.Range) bool { return r.R1 == at[0] && r.C1 == at[1] })
		if i < 0 || b.arrays[at] == nil {
			return ""
		}
		// Its values are there, in the cells it filled.
		r := b.sheet.Spills[i]
		end := grid.CellName(r.R2, r.C2)
		if strings.Contains(ref, "$") {
			end = "$" + grid.ColName(r.C2) + "$" + strconv.Itoa(r.R2)
		}
		return ref + ":" + end
	})
}

// inStead is a name's text as it stands in a formula for the name: in parentheses,
// where it is more than one value or place (Tax*5 is (Rates!$A$1+0.1)*5). ok is false
// where it names places by where it is used: =B1 of a name is another cell in every
// cell, and a rule counts from elsewhere.
func (n *broughtName) inStead() (text string, ok bool) {
	text = strings.TrimSpace(n.text)
	if text == "" || formula.Shift(text, 1, 1) != text {
		return "", false
	}
	if plainRange.MatchString(text) || oneWord.MatchString(text) {
		return text, true
	}
	return "(" + text + ")", true
}

// oneWord is a number, a text or a name.
var oneWord = regexp.MustCompile(`^(?:"(?:[^"]|"")*"|[^\s'"!(),;:{}\[\]+*/&=<>^%#@-]+)$`)

// unnamed puts what names that do not come refer to in their stead.
func (b *bringing) unnamed(f string) string {
	for range 5 {
		was := f
		for _, w := range b.words(f, formula.DepsOf(f)) {
			if n := b.name(w); n != nil && len(b.lacks(n.text, nil)) > 0 {
				if text, ok := n.inStead(); ok {
					f = formula.RenameName(f, b.own, w, text, func(string) bool { return true })
				}
			}
		}
		if f == was {
			break
		}
	}
	return f
}

// literal is a cell's value as a formula writes it.
func (b *bringing) literal(c *grid.Cell) (string, bool) {
	switch {
	case c == nil || c.Pending:
		return "", false
	case c.Kind == grid.Number:
		n := c.Num
		if b.dated(c) {
			n += b.days
		}
		return strconv.FormatFloat(n, 'g', -1, 64), true
	case c.Kind == grid.Text:
		return `"` + strings.ReplaceAll(c.Text, `"`, `""`) + `"`, true
	case c.Kind == grid.Bool:
		return strings.ToUpper(strconv.FormatBool(c.Bool)), true
	}
	return "", false
}

var sheetBefore = regexp.MustCompile(`(?:'(?:[^']|'')+'|[^\s'!(),+*/&=<>^"-]+)!\x01`)

var plainRange = regexp.MustCompile(`^(?:'(?:[^']|'')+'!|[^\s'!(),+*/&=<>^"-]+!)\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$`)

// listed is what a validation's list offers from cells that do not come, as a
// list written out: "Red,Green". ok is false where that cannot say it.
func (b *bringing) listed(f string) (string, bool) {
	f = b.unnamed(strings.TrimPrefix(strings.TrimSpace(f), "="))
	refs := formula.Refs(f)
	if !plainRange.MatchString(f) || len(refs) != 1 || refs[0].Range.Rows()*refs[0].Range.Cols() > 256 {
		return "", false
	}
	s := b.from.Sheet(refs[0].Sheet)
	if s == nil {
		return "", false
	}
	var items []string
	r, ok := refs[0].Range, true
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			c := b.from.Value(s, row, col)
			switch {
			case c == nil || c.Kind == grid.Empty && !c.Pending:
			case c.Pending:
				ok = false
			case c.Kind == grid.Text && c.Text != "" && !strings.ContainsAny(c.Text, ",\n") && strings.TrimSpace(c.Text) == c.Text:
				items = append(items, c.Text)
			case c.Kind == grid.Number && c.Fmt == 0 && c.Num == float64(int64(c.Num)):
				items = append(items, strconv.FormatInt(int64(c.Num), 10))
			default:
				ok = false
			}
		}
	}
	text := strings.Join(items, ",")
	if !ok || len(items) == 0 || len([]rune(text)) > 255 || strings.HasPrefix(text, "=") {
		return "", false
	}
	return `"` + strings.ReplaceAll(text, `"`, `""`) + `"`, true
}

// A loss is something that could not come as it is there, for the answer.
type loss struct {
	kind lossKind
	what string
	at   []string
	seen map[string]bool
}

type lossKind int

const (
	lostFormula lossKind = iota
	lostUnknown
	lostCondValue
	lostCond
	lostValidValue
	lostValid
	lostSpark
	lostChart
	lostChartData
	lostShape
	lostControl
	lostLink
	lostTableFormula
	lostName
)

// lossWords say what is lost, of one and of many.
var lossWords = [...]struct{ kind, one, more string }{
	lostFormula:      {"formula", "its value did", "their values did"},
	lostUnknown:      {"formula", "#N/A stands there, as what it shows is not known", "#N/A stands there, as what they show is not known"},
	lostCondValue:    {"conditional format", "the value read stands in it", "the values read stand in them"},
	lostCond:         {"conditional format", "it is left out", "they are left out"},
	lostValidValue:   {"validation", "the values read stand in it", "the values read stand in them"},
	lostValid:        {"validation", "it is left out", "they are left out"},
	lostSpark:        {"sparkline", "it is left out", "they are left out"},
	lostChart:        {"chart", "it has the values as they were, and no longer follows them", "they have the values as they were, and no longer follow them"},
	lostChartData:    {"chart", "what it draws from there is not known, and left out", "what they draw from there is not known, and left out"},
	lostShape:        {"shape", "it keeps the text it showed", "they keep the text they showed"},
	lostControl:      {"control", "it is linked to nothing", "they are linked to nothing"},
	lostLink:         {"link", "it is taken off", "they are taken off"},
	lostTableFormula: {"table column", "new rows get no formula there", "new rows get no formulas there"},
	lostName:         {"name", "it is left out", "they are left out"},
}

func (b *bringing) lose(kind lossKind, what, at string) {
	for _, l := range b.losses {
		if l.kind == kind && l.what == what {
			if at == "" || !l.seen[at] {
				l.at, l.seen[at] = append(l.at, at), true
			}
			return
		}
	}
	b.losses = append(b.losses, &loss{kind, what, []string{at}, map[string]bool{at: true}})
}

func (l *loss) String() string {
	w, n := lossWords[l.kind], len(l.at)
	verb, so := map[bool]string{true: "reads", false: "read"}[n == 1], w.more
	if l.kind == lostLink {
		verb = map[bool]string{true: "leads to", false: "lead to"}[n == 1]
	}
	if n == 1 {
		so = w.one
	}
	return fmt.Sprintf("%s %s %s, which did not come: %s (%s)", countOf(n, w.kind), verb, l.what, so, firstPlaces(l.at))
}

// firstPlaces are the first few of the places given.
func firstPlaces(at []string) string {
	if len(at) > 5 {
		return strings.Join(at[:5], ", ") + ", …"
	}
	return strings.Join(at, ", ")
}
