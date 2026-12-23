package xlsx

import (
	"bytes"
	"cmp"
	"fmt"
	"html"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// A command that writes a formula, a name or a value is judged by its effect:
// it is run on the file in memory, by the editor that would run it, and one
// that leaves an error, or no result, where there was a result is said with no
// command. What reads the cell it writes, or a name through another, is judged
// with it.

// TrialBytes is how much of the sheets' XML all the trials of an edit may read
// between them. Beyond it a command is given only where it cannot do harm,
// whatever the workbook holds (see sure).
// Tests set it to none.
var TrialBytes = 2 << 20

// harm says what the commands would do beside what they say: "" for nothing.
// It reads on from the line: "put right, S!A2 would show #REF!".
func (f *finisher) harm(cmds [][]string) string {
	if size := f.now.sheetBytes() + f.work(cmds); f.tried+size <= TrialBytes {
		f.tried += size
		return f.trial(cmds)
	}
	if !f.sure(cmds) {
		return tooLarge
	}
	if f.untried == nil {
		f.untried = map[string]bool{}
	}
	f.untried[fmt.Sprint(cmds)] = true
	return ""
}

// work is what a trial of commands costs beside reading the file, in the bytes
// that take as long to read: the cells their formulas go over.
func (f *finisher) work(cmds [][]string) int {
	cells := 0
	for _, c := range cmds {
		switch c[0] {
		case "set":
			ws, _ := writesOf(c)
			for _, w := range ws {
				for _, x := range formula.Refs(w.v.Formula) {
					// A whole column is read as far as the sheet goes.
					if on := f.now.sheet(cmp.Or(x.Sheet, w.sheet)); on != nil {
						cells += max(0, min(x.Range.R2, on.final)-x.Range.R1+1) * min(x.Range.Cols(), 1000)
					}
				}
			}
		case "name":
			at, err := grid.ParseRef(c[2], nil)
			if err != nil || at.Range == nil {
				continue
			}
			uses := 0
			for _, n := range f.now.names() {
				if s := f.now.sheet(n); s != nil {
					uses += bytes.Count(s.b, []byte(html.EscapeString(c[3])))
				}
			}
			cells += uses * at.Range.Rows() * at.Range.Cols()
		}
	}
	return 4 * cells
}

// tooLarge is said where a command could do harm and cannot be tried.
const tooLarge = "the workbook is too large to try it, and it may give errors"

// changes tells whether commands change what cells give.
func changes(cmds [][]string) bool {
	return slices.ContainsFunc(cmds, func(c []string) bool { return c[0] == "set" || c[0] == "name" })
}

// write is a cell a set command writes.
type write struct {
	sheet    string
	row, col int
	v        input.Value
}

// writesOf are the cells a set command writes, as it fills them.
func writesOf(c []string) (out []write, err error) {
	args := c[2:]
	raw := args[len(args)-1] == "--raw"
	if raw {
		args = args[:len(args)-1]
	}
	for i := 0; i+1 < len(args); i += 2 {
		at, err := grid.ParseRef(args[i], nil)
		if err != nil || at.Range == nil {
			return nil, fmt.Errorf("%s is not cells", args[i])
		}
		v := input.Parse(args[i+1], raw)
		for r := at.Range.R1; r <= at.Range.R2; r++ {
			for k := at.Range.C1; k <= at.Range.C2; k++ {
				w := write{at.Sheet, r, k, v}
				if v.Formula != "" {
					w.v.Formula = formula.Shift(v.Formula, r-at.Range.R1, k-at.Range.C1)
				}
				out = append(out, w)
			}
		}
	}
	return out, nil
}

// trial runs set and name commands on the file in memory: with the streaming
// editor, and where that cannot tell a result (it does not read what OFFSET
// does) with the full one.
func (f *finisher) trial(cmds [][]string) string {
	why, told := f.tryOn(cmds, false)
	if !told {
		why, _ = f.tryOn(cmds, true)
	}
	return why
}

// tryOn is a trial with one of the editors. told says that every formula
// reached has a result, or that what is said is not for want of one.
func (f *finisher) tryOn(cmds [][]string, whole bool) (why string, told bool) {
	fail := func(err error) (string, bool) { return "sheets cannot do it: " + err.Error(), true }
	ed, err := OpenAuto("", f.now.data)
	if err != nil {
		return fail(err)
	}
	defer func() { ed.Close() }()
	if whole {
		if _, err := ed.full(); err != nil {
			return fail(err)
		}
	}
	for _, c := range cmds {
		switch c[0] {
		case "set":
			ws, err := writesOf(c)
			if err != nil {
				return fail(err)
			}
			for _, w := range ws {
				if err := ed.Set(w.sheet, w.row, w.col, w.v); err != nil {
					return fail(err)
				}
			}
		case "name":
			at, err := grid.ParseRef(c[2], nil)
			if err != nil || at.Range == nil {
				return fail(fmt.Errorf("%s is not cells", c[2]))
			}
			scope := ""
			if len(c) > 5 {
				scope = c[5]
			}
			if _, err := ed.SetName(c[3], scope, ChartRef(at.Sheet, *at.Range), ""); err != nil {
				return fail(err)
			}
		}
	}
	if _, err := ed.Render(); err != nil {
		return fail(err)
	}
	var bad []ResultChange
	for _, ef := range ed.Effects() {
		for _, r := range ef.Results {
			known, err := r.Was, r.Before.Kind == grid.Error
			if s := f.now.sheet(r.Sheet); r.Written && s != nil {
				c := s.cell(r.Row, r.Col)
				known, err = c.kind != grid.Empty, c.kind == grid.Error
			}
			switch {
			case r.Now && r.After.Kind == grid.Error && !(known && err) && (known || r.Written || r.Reached):
			case !r.Now && (known && !err || r.Written || r.Reached):
			default:
				continue
			}
			bad = append(bad, r)
		}
	}
	if len(bad) == 0 {
		return "", true
	}
	r := slices.MinFunc(bad, func(a, b ResultChange) int {
		rank := func(r ResultChange) int {
			if r.Now {
				return 0 // an error says more than no result
			}
			return 1
		}
		return cmp.Or(cmp.Compare(rank(a), rank(b)), cmp.Compare(a.Sheet, b.Sheet), cmp.Compare(a.Row, b.Row), cmp.Compare(a.Col, b.Col))
	})
	at := grid.FormatRef(r.Sheet, grid.Range{R1: r.Row, C1: r.Col, R2: r.Row, C2: r.Col})
	if !r.Now {
		return "put right, " + at + " may show an error: sheets cannot work it out", false
	}
	return "put right, " + at + " would show " + r.After.Text, true
}

// judge takes the lines whose commands do harm out of what is left to do, and
// says them with none. Those left are tried together too, for whoever is told
// runs them all. Those given untried do nothing to what anything reads (see
// sure), and so nothing to the others.
func (f *finisher) judge() {
	size := f.now.sheetBytes()
	var on []int
	for i, u := range f.Left {
		if changes(u.Commands) && !f.untried[fmt.Sprint(u.Commands)] {
			on = append(on, i)
		}
	}
	drop, tried := map[int]string{}, 0
	for len(on) > 1 {
		var all [][]string
		for _, i := range on {
			all = append(all, f.Left[i].Commands...)
		}
		why := tooLarge
		if tried += size + f.work(all); tried <= 2*TrialBytes {
			why = f.trial(all)
		}
		if why == "" {
			break
		}
		last := on[len(on)-1]
		drop[last], on = why, on[:len(on)-1]
	}
	var left []Unfinished
	for i, u := range f.Left {
		if why, ok := drop[i]; ok {
			f.Check = append(f.Check, u.What+": with the others done too, "+why)
			continue
		}
		left = append(left, u)
	}
	f.Left = left
}

// give adds a line with its commands, or without them where they do harm.
func (f *finisher) give(u Unfinished) {
	if changes(u.Commands) {
		if why := f.harm(u.Commands); why != "" {
			f.Check = append(f.Check, u.What+": "+why)
			return
		}
	}
	f.Left = append(f.Left, u)
}

// giveNames adds the lines of names. Those that do harm one by one may be a
// pair one formula reads, and are tried together.
func (f *finisher) giveNames(us []Unfinished) {
	var bad []Unfinished
	var whys []string
	for _, u := range us {
		if why := f.harm(u.Commands); why != "" {
			bad, whys = append(bad, u), append(whys, why)
			continue
		}
		f.Left = append(f.Left, u)
	}
	if len(bad) > 1 {
		both := Unfinished{}
		for _, u := range bad {
			if both.What != "" {
				both.What += "; "
			}
			both.What += u.What
			both.Commands = append(both.Commands, u.Commands...)
		}
		if f.harm(both.Commands) == "" {
			f.Left = append(f.Left, both)
			return
		}
	}
	for i, u := range bad {
		f.Check = append(f.Check, u.What+": "+whys[i])
	}
}

// typedPlain is a plain formula as it is to be typed to go on being one: where
// it takes one value of several it has the @ Excel shows (without it, it would
// spill).
func (f *finisher) typedPlain(s *sheetLines, text string) string {
	return engine.WithAt(text, func(name string) (string, bool) {
		ref, ok := "", false
		for _, fe := range f.fs {
			if fe.Kind != FeatureName || !strings.EqualFold(fe.Where, name) {
				continue
			}
			if fe.Sheet != "" && strings.EqualFold(fe.Sheet, s.name) {
				return strings.TrimPrefix(fe.What, "="), true
			}
			if fe.Sheet == "" {
				ref, ok = strings.TrimPrefix(fe.What, "="), true
			}
		}
		return ref, ok
	})
}

// What cannot do harm in a workbook too large to try it on.

const (
	aRef  = `(?:(?:'(?:[^']|'')+'|[` + formula.NameChars + `]+)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?`
	aItem = `(?:` + aRef + `|-?\d+(?:\.\d+)?|"[^"]*")`
)

var (
	// These give a value for a range of any length: no other range is paired
	// with it. A lone range, or several each on its own.
	anyLength = regexp.MustCompile(`^(?:SUM|COUNT|COUNTA|COUNTBLANK|MIN|MAX|AVERAGE|PRODUCT|SUBTOTAL)\(` + aItem + `(?:,` + aItem + `)*\)$|^(?:COUNTIF|SUMIF)\(` + aRef + `,` + aItem + `\)$`)
	// These give the first of the exact matches: more lines after it change
	// nothing that was found.
	firstMatch = regexp.MustCompile(`^VLOOKUP\(` + aItem + `,(` + aRef + `),\d+,(?:FALSE|0)\)$|^MATCH\(` + aItem + `,(` + aRef + `),0\)$`)
)

// sure tells whether commands cannot turn a result into an error, whatever the
// workbook holds, by their form alone: nothing reads what changes, and what
// changes is a formula that takes lines of any number.
func (f *finisher) sure(cmds [][]string) bool {
	var read []formula.CellRange // the cells whose value changes
	at := func(sheet string, row, col int) {
		read = append(read, formula.CellRange{Sheet: sheet, Range: grid.Range{R1: row, C1: col, R2: row, C2: col}})
	}
	for _, c := range cmds {
		switch c[0] {
		case "set":
			ws, err := writesOf(c)
			if err != nil {
				return false
			}
			for _, w := range ws {
				s := f.now.sheet(w.sheet)
				if s == nil {
					return false
				}
				if w.v.Formula == "" {
					at(w.sheet, w.row, w.col)
					continue
				}
				was, now := s.formulaAt(w.row, w.col), formula.ToFile(w.v.Formula)
				if c := s.cell(w.row, w.col); firstMatch.MatchString(now) && !f.takesBefore(s.name, was, now) && !f.takesFormula(s.name, was, now) {
					if c.kind == grid.Empty || c.kind == grid.Error || !f.now.current() {
						at(w.sheet, w.row, w.col) // it may find something now
					}
					continue // it goes on giving what it gave
				}
				if _, rs := pairs(s.name, was, now); slices.ContainsFunc(rs, func(x formula.CellRange) bool {
					return strings.EqualFold(x.Sheet, s.name) && x.Contains(w.row, w.col)
				}) {
					return false // it would read itself
				}
				if !anyLength.MatchString(now) || f.takesError(s.name, was, now) {
					return false
				}
				at(w.sheet, w.row, w.col)
			}
		case "name":
			cells, ok := f.usesOnly(c)
			if !ok {
				return false
			}
			read = append(read, cells...)
		}
	}
	return !f.anyReads(read)
}

// pairs gives the ranges of a formula before and after, side by side.
func pairs(sheet, was, now string) (a, b []formula.CellRange) {
	of := func(text string) (out []formula.CellRange) {
		formula.MapRanges(text, sheet, func(x formula.CellRange) grid.Range {
			out = append(out, x)
			return x.Range
		})
		return out
	}
	return of(was), of(now)
}

// takesBefore tells whether a range of a formula begins elsewhere than it did.
func (f *finisher) takesBefore(sheet, was, now string) bool {
	a, b := pairs(sheet, was, now)
	return len(a) != len(b) || slices.ContainsFunc(b, func(x formula.CellRange) bool {
		return !slices.ContainsFunc(a, func(y formula.CellRange) bool { return y.R1 == x.R1 && y.C1 == x.C1 && y.C2 == x.C2 })
	})
}

// takesFormula tells whether the cells a formula takes in now hold formulas,
// which may read it.
func (f *finisher) takesFormula(sheet, was, now string) bool {
	a, b := pairs(sheet, was, now)
	for i, x := range b {
		s := f.now.sheet(x.Sheet)
		if s == nil || i >= len(a) {
			return true
		}
		for _, r := range subtract(x.Range, a[i].Range) {
			if r.Rows()*r.Cols() > 5000 {
				return true // more than is worth looking at
			}
			for row := r.R1; row <= r.R2; row++ {
				for col := r.C1; col <= r.C2; col++ {
					if s.cell(row, col).formula != "" {
						return true
					}
				}
			}
		}
	}
	return false
}

// takesError tells whether the cells a formula takes in now hold an error.
func (f *finisher) takesError(sheet, was, now string) bool {
	a, b := pairs(sheet, was, now)
	if len(a) != len(b) {
		return true
	}
	for i, x := range b {
		if s := f.now.sheet(x.Sheet); s == nil || holdsError(s, a[i].Range, x.Range) {
			return true
		}
	}
	return false
}

// holdsError tells whether the cells a range takes in hold an error, or a
// formula with no result to tell.
func holdsError(s *sheetLines, was, now grid.Range) bool {
	for _, x := range subtract(now, was) {
		if x.Rows()*x.Cols() > 5000 {
			return true // more than is worth looking at
		}
		for row := x.R1; row <= x.R2; row++ {
			for col := x.C1; col <= x.C2; col++ {
				if c := s.cell(row, col); c.kind == grid.Error || c.kind == grid.Empty && c.formula != "" {
					return true
				}
			}
		}
	}
	return false
}

// usesOnly gives the cells of the formulas that use a name a command takes on
// to more lines, where each takes lines of any number.
func (f *finisher) usesOnly(c []string) (cells []formula.CellRange, ok bool) {
	to, err := grid.ParseRef(c[2], nil)
	if err != nil || to.Range == nil {
		return nil, false
	}
	name := c[3]
	for _, fe := range f.fs {
		if fe.Kind != FeatureName {
			continue
		}
		if !strings.EqualFold(fe.Where, name) {
			if formula.UsesName(fe.What, fe.Sheet, name, func(string) bool { return true }) {
				return nil, false // another name reads it
			}
			continue
		}
		on, was, plain := chartArea(fe.What)
		if s := f.now.sheet(on); !plain || s == nil || holdsError(s, was, *to.Range) {
			return nil, false
		}
	}
	word := []byte(html.EscapeString(strings.ToLower(name)))
	has := func(text []byte) bool { return bytes.Contains(bytes.ToLower(text), word) }
	alone := regexp.MustCompile(`(?i)([(,])` + regexp.QuoteMeta(name) + `([,)])`)
	ok = true
	for _, sheet := range f.now.names() {
		s := f.now.sheet(sheet)
		if s == nil || !has(s.b) {
			continue
		}
		s.eachUse(has, func(row, col int, text string) {
			if !ok || !formula.UsesName(text, s.name, name, func(string) bool { return true }) {
				return
			}
			ok = anyLength.MatchString(alone.ReplaceAllString(text, "${1}A1:A2${2}")) && len(cells) < 1000
			cells = append(cells, formula.CellRange{Sheet: s.name, Range: grid.Range{R1: row, C1: col, R2: row, C2: col}})
		})
	}
	return cells, ok
}

// readsMost is how many formulas are read whole to tell whether one reads a
// cell; most are passed over by their text.
const readsMost = 5000

// anyReads tells whether anything may read one of the cells: a formula, a name,
// a table over it. It is said of a workbook too large to work through, so in
// doubt something does.
func (f *finisher) anyReads(cells []formula.CellRange) bool {
	if len(cells) == 0 {
		return false
	}
	hit := func(home string, refs []formula.Ref, down, right int) bool {
		for _, r := range refs {
			sheet := cmp.Or(r.Sheet, home)
			if strings.Contains(sheet, ":") {
				return true
			}
			x := r.Range
			x.R2, x.C2 = x.R2+down, x.C2+right
			if slices.ContainsFunc(cells, func(c formula.CellRange) bool {
				return strings.EqualFold(c.Sheet, sheet) && !c.Range.Intersect(x).Empty()
			}) {
				return true
			}
		}
		return false
	}
	for _, fe := range f.fs {
		switch fe.Kind {
		case FeatureName:
			if _, _, plain := chartArea(fe.What); hit(fe.Sheet, formula.Refs(fe.What), 0, 0) || !plain && formula.DepsOf(fe.What).Volatile {
				return true
			}
		case FeatureTable:
			if r, err := grid.ParseRange(fe.Where); err != nil || hit(fe.Sheet, []formula.Ref{{Range: r}}, 0, 0) {
				return true
			}
		}
	}
	var rows [][]byte
	for _, c := range cells {
		if r := []byte(strconv.Itoa(c.R1)); !slices.ContainsFunc(rows, func(x []byte) bool { return bytes.Equal(x, r) }) {
			rows = append(rows, r)
		}
	}
	if len(rows) > 20 {
		return true
	}
	looked := 0
	for _, name := range f.now.names() {
		s := f.now.sheet(name)
		if s == nil {
			return true // not read
		}
		own := slices.ContainsFunc(cells, func(c formula.CellRange) bool { return strings.EqualFold(c.Sheet, s.name) })
		for at := 0; ; {
			i := bytes.Index(s.b[at:], []byte("<f"))
			if i < 0 {
				break
			}
			at += i
			end := bytes.IndexByte(s.b[at:], '>')
			if end < 0 {
				break
			}
			tag := s.b[at : at+end+1]
			if at += end + 1; tag[len(tag)-2] == '/' {
				continue // one like the first of its group
			}
			n := bytes.Index(s.b[at:], []byte("</f>"))
			if n < 0 {
				break
			}
			body := s.b[at : at+n]
			at += n
			shared := bytes.Contains(tag, []byte("shared"))
			switch {
			case bytes.Contains(body, []byte("INDIRECT(")) || bytes.Contains(body, []byte("OFFSET(")):
				return true
			case !own && bytes.IndexByte(body, '!') < 0:
				continue
			case !shared && bytes.IndexByte(body, ':') < 0 && !slices.ContainsFunc(rows, func(r []byte) bool { return bytes.Contains(body, r) }):
				continue
			}
			if looked++; looked > readsMost {
				return true
			}
			down, right := 0, 0
			if r, err := grid.ParseRange(tagText(tag, " ref")); err == nil && shared {
				down, right = r.Rows()-1, r.Cols()-1
			}
			if hit(s.name, formula.Refs(html.UnescapeString(string(body))), down, right) {
				return true
			}
		}
	}
	return false
}
