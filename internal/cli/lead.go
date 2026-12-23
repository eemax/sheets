package cli

import (
	"bytes"
	"cmp"
	"encoding/csv"
	"encoding/json"
	"errors"
	"fmt"
	"regexp"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/pflag"
)

// A command made again on another version of its workbook (see Change.Again in
// the package sheets) says the same of the same cells, which may stand
// elsewhere there. Which of its words are places, and what each is a place for,
// is told here, once, for all commands: leadWords. What cannot be told, or
// stands nowhere any more, is an error, never a guess.

// Lead tells where things of the workbook a command was written for stand in
// the one it is made again on.
type Lead interface {
	// Place leads a cell; with Col 0 a row, with Row 0 a column, with neither a
	// sheet. false when it is gone.
	Place(p xlsx.CellAt) (xlsx.CellAt, bool)
	// Formula leads a formula of a cell, or with no Row that of a sheet; false
	// when something it reads is gone.
	Formula(f string, home xlsx.CellAt) (string, bool)
}

type leader struct {
	Lead
	was *grid.Workbook // the command was written for
}

// what a word of a command is.
type wordKind byte

const (
	isPlain wordKind = iota
	isCells          // any cells: each where it went, in several commands when they came apart
	isBlock          // cells that have to stay together, as a formula's range does
	isSheet
	isText   // a formula where it begins with =, for the cells before it
	isKey    // a column by its header or its letter, maybe with :desc
	isAddr   // a link: to a place where it is one of the workbook
	isHeld   // cannot be led
	isFreeze // the cell that scrolls first, a number, or none
)

type grammar struct {
	words []wordKind // the last goes for those after it
	pairs bool       // the words go two and two
	flags map[string]wordKind
}

var grammars = map[string]grammar{
	"set":          {words: []wordKind{isCells, isText}, pairs: true},
	"write":        {words: []wordKind{isBlock}},
	"clear":        {words: []wordKind{isCells}},
	"copy":         {words: []wordKind{isBlock, isBlock}},
	"move":         {words: []wordKind{isBlock, isBlock}},
	"sort":         {words: []wordKind{isBlock, isKey}},
	"style":        {words: []wordKind{isCells, isPlain}, flags: map[string]wordKind{"unrecord": isHeld}},
	"cond":         {words: []wordKind{isCells, isText}},
	"validate":     {words: []wordKind{isCells, isText}, flags: map[string]wordKind{"source": isText}},
	"note":         {words: []wordKind{isCells, isPlain}},
	"link":         {words: []wordKind{isCells, isAddr}},
	"name":         {words: []wordKind{isBlock, isPlain}, flags: map[string]wordKind{"sheet": isSheet}},
	"replace":      {words: []wordKind{isPlain, isPlain, isCells}},
	"fmt":          {flags: map[string]wordKind{"sheet": isSheet, "as": isPlain}},
	"view":         {words: []wordKind{isSheet}, flags: map[string]wordKind{"freeze": isFreeze, "filter": isBlock, "hide": isBlock, "show": isBlock}},
	"read":         {words: []wordKind{isBlock}},
	"peek":         {words: []wordKind{isBlock}},
	"render":       {words: []wordKind{isBlock}},
	"rows insert":  {words: []wordKind{isBlock}},
	"cols insert":  {words: []wordKind{isBlock, isText}, flags: map[string]wordKind{"before": isPlain}},
	"sheet add":    {flags: map[string]wordKind{"after": isSheet, "before": isSheet}},
	"sheet rename": {words: []wordKind{isSheet, isPlain}},
	"sheet copy":   {words: []wordKind{isSheet, isPlain}},
	"sheet delete": {words: []wordKind{isSheet}},
	"sheet move":   {words: []wordKind{isSheet}, flags: map[string]wordKind{"after": isSheet, "before": isSheet}},
	"sheet hide":   {words: []wordKind{isSheet}},
	"sheet show":   {words: []wordKind{isSheet}},
	"sheet redate": {words: []wordKind{isSheet}},
	"chart add":    {words: []wordKind{isBlock}, flags: map[string]wordKind{"at": isBlock, "x": isKey, "y": isKey}},
	"chart set":    {words: []wordKind{isBlock}, flags: map[string]wordKind{"add": isBlock, "drop": isHeld, "from": isHeld, "through": isHeld, "x": isBlock, "y": isBlock}},
	"chart delete": {words: []wordKind{isBlock}},
	"chart list":   {words: []wordKind{isSheet}},
	"table add":    {words: []wordKind{isBlock, isPlain}},
	"table resize": {words: []wordKind{isPlain, isBlock}},
	"table rename": {},
	"table total":  {},
	"table style":  {},
	"table remove": {},
	"sheet":        {},
	"rows delete":  {words: []wordKind{isCells}},
	"cols delete":  {words: []wordKind{isCells}},
	"rows group":   {words: []wordKind{isBlock}},
	"rows ungroup": {words: []wordKind{isBlock}},
	"rows fold":    {words: []wordKind{isBlock}},
	"rows unfold":  {words: []wordKind{isBlock}},
	"cols group":   {words: []wordKind{isBlock}},
	"cols ungroup": {words: []wordKind{isBlock}},
	"cols fold":    {words: []wordKind{isBlock}},
	"cols unfold":  {words: []wordKind{isBlock}},
	"check":        {},
	"lint":         {flags: map[string]wordKind{"sheet": isSheet}},
	"info":         {},
	"find":         {flags: map[string]wordKind{"sheet": isSheet}},
	"help":         {},
	"query":        {flags: map[string]wordKind{"into": isBlock, "table": isPlain}},
	"diff":         {},
	"agent-docs":   {},
}

// leadStep gives the commands that do on another version of the workbook what
// step does on the one it was written for: one as a rule, several where the
// cells it is about came apart.
func leadStep(step HeldStep, l leader) ([]HeldStep, error) {
	a := &app{}
	root := a.root()
	cmd, rest, err := root.Find(step.Args)
	if err != nil || cmd == root {
		return []HeldStep{step}, nil // it says itself what is wrong with it
	}
	name := strings.Join(strings.Fields(cmd.CommandPath())[1:], " ")
	g, ok := grammars[name]
	if !ok {
		return nil, fmt.Errorf("%s: which cells it is about cannot be told from its words", name)
	}
	fs := cmd.Flags()
	fs.AddFlagSet(cmd.InheritedFlags())
	var words, flags []string
	var sheet string // the one its flags are about
	pos := rest
	// Its words first, as what its flags say may be of the sheet they name.
	type flagged struct {
		at   int
		name string
		cut  int
	}
	var later []flagged
	for i := 0; i < len(pos); i++ {
		w := pos[i]
		var f *pflag.Flag
		cut := -1
		switch {
		case w == "--":
			words = append(words, pos[i+1:]...)
			i = len(pos)
			continue
		case strings.HasPrefix(w, "--"):
			n, _, has := strings.Cut(w[2:], "=")
			if f = fs.Lookup(n); f != nil && has {
				cut = len(n) + 3
			}
		case strings.HasPrefix(w, "-") && len(w) == 2:
			f = fs.ShorthandLookup(w[1:])
		}
		if f == nil {
			words = append(words, w)
			continue
		}
		flags = append(flags, w)
		switch {
		case cut >= 0:
			later = append(later, flagged{len(flags) - 1, f.Name, cut})
		case f.NoOptDefVal == "" && i+1 < len(pos):
			i++
			flags = append(flags, pos[i])
			later = append(later, flagged{len(flags) - 1, f.Name, 0})
		}
	}
	if len(words) > 0 && isWorkbookPath(words[0]) && !strings.Contains(words[0], "!") {
		words = words[1:] // the file, written out of habit
	}
	kind := func(i int) wordKind {
		switch {
		case len(g.words) == 0:
			return isPlain
		case g.pairs:
			return g.words[i%len(g.words)]
		}
		return g.words[min(i, len(g.words)-1)]
	}
	if len(words) > 0 {
		sheet, _, _ = analyze.Resolve(l.was, words[0])
	}
	for _, f := range later {
		k := g.flags[f.name]
		v, err := l.word(k, flags[f.at][f.cut:], sheet, words)
		if err != nil {
			return nil, fmt.Errorf("--%s: %w", f.name, err)
		}
		flags[f.at] = flags[f.at][:f.cut] + v
	}
	if name == "name" && slices.ContainsFunc(flags, func(f string) bool { return f == "--rename" || f == "--delete" || f == "--list" }) {
		return []HeldStep{step}, nil // names, not cells
	}

	// The cells it is about, each lot with the words for it.
	made := func(ws []string, in []byte) HeldStep {
		s := step
		s.Args = append(strings.Fields(name), flags...)
		if slices.ContainsFunc(ws, func(w string) bool { return strings.HasPrefix(w, "-") && !negativeNumber.MatchString(w) }) {
			s.Args = append(s.Args, "--")
		}
		s.Args = append(s.Args, ws...)
		s.Input = in
		return s
	}
	switch {
	case name == "set":
		out := []string{}
		for i := 0; i+1 < len(words); i += 2 {
			lots, err := l.lots(words[i])
			if err != nil {
				return nil, err
			}
			for k := range lots {
				v, err := l.text(words[i+1], lots[k])
				if err != nil {
					return nil, err
				}
				lots[k].words = []string{v}
			}
			for _, x := range together(lots) {
				out = append(out, x.to, x.words[0])
			}
		}
		if len(words)%2 == 1 {
			out = append(out, words[len(words)-1])
		}
		return []HeldStep{made(out, step.Input)}, nil
	case name == "write" && len(words) > 0:
		below := slices.Contains(flags, "--append")
		in, rows, err := l.rows(step, words[0], below)
		if err != nil {
			return nil, err
		}
		if !below && rows != nil && !strings.Contains(words[0], "[") {
			lots, err := l.written(words[0], rows)
			if err != nil {
				return nil, err
			}
			if len(lots) > 1 { // its rows came apart: each lot of them by itself
				if len(lots) > maxLots || slices.Contains(flags, "--clear") {
					return nil, fmt.Errorf("the cells it writes from %s on stand in %d places now", words[0], len(lots))
				}
				home := lots[0].from
				for _, x := range lots {
					home = home.Union(x.from)
				}
				flags = append(flags, "--from=csv")
				var out []HeldStep
				for _, x := range lots {
					var part bytes.Buffer
					w := csv.NewWriter(&part)
					for r := x.from.R1; r <= x.from.R2; r++ {
						row := rows[r-home.R1]
						cells := make([]string, x.from.Cols())
						for c := range cells {
							if i := x.from.C1 - home.C1 + c; i < len(row) {
								cells[c] = row[i]
							}
						}
						if err := w.Write(cells); err != nil {
							return nil, err
						}
					}
					w.Flush()
					out = append(out, made([]string{x.to[:strings.LastIndexByte(x.to, '!')+1] + grid.CellName(x.at.R1, x.at.C1)}, part.Bytes()))
				}
				return out, nil
			}
		}
		to, err := l.block(words[0])
		if err != nil {
			return nil, err
		}
		return []HeldStep{made([]string{to}, in)}, nil
	case len(words) > 0 && kind(0) == isCells:
		lots, err := l.lots(words[0])
		if err != nil {
			return nil, err
		}
		if name == "cond" || name == "validate" { // a rule goes on over rows put in, as Excel has it
			if to, err := l.block(words[0]); err == nil && len(lots) > 1 && covers(to, lots) {
				lots = []lot{{to: to, home: lots[0].home}}
			}
		}
		for k := range lots {
			for i, w := range words[1:] {
				if kind(i+1) == isText {
					w, err = l.text(w, lots[k])
				} else {
					w, err = l.word(kind(i+1), w, sheet, words)
				}
				if err != nil {
					return nil, err
				}
				lots[k].words = append(lots[k].words, w)
			}
		}
		if lots = together(lots); len(lots) > maxLots {
			return nil, fmt.Errorf("%s stands in %d places now", words[0], len(lots))
		}
		if strings.HasSuffix(name, " delete") { // from the end, so that each still stands where it is said to
			slices.Reverse(lots)
		}
		var out []HeldStep
		for _, x := range lots {
			out = append(out, made(append([]string{x.to}, x.words...), step.Input))
		}
		return out, nil
	}
	ws := make([]string, len(words))
	for i, w := range words {
		if ws[i], err = l.word(kind(i), w, sheet, words); err != nil {
			return nil, err
		}
	}
	return []HeldStep{made(ws, step.Input)}, nil
}

// maxLots is how many commands one becomes at most.
const maxLots = 200

// A lot is cells that stayed together: where they are now, and the first of
// them as it was, for the formulas that go with it.
type lot struct {
	to   string
	home xlsx.CellAt
	from grid.Range // as they were; Row 0 of home: not known
	at   grid.Range
	on   string
	// words are those said of them, led.
	words []string
}

// name writes where the cells are.
func (x *lot) name() {
	x.to = grid.QuoteSheet(x.on) + "!" + asRange(x.at)
	if x.at.Rows() == 1 && x.at.Cols() == 1 {
		x.to = grid.FormatRef(x.on, x.at)
	}
}

// together joins lots that stand below each other now and say the same, as a
// range filled down does: rows that a sort had spread, in their order again.
func together(lots []lot) []lot {
	if len(lots) < 2 || lots[0].on == "" {
		return lots
	}
	slices.SortStableFunc(lots, func(a, b lot) int {
		return cmp.Or(strings.Compare(a.on, b.on), a.at.C1-b.at.C1, a.at.C2-b.at.C2, a.at.R1-b.at.R1)
	})
	out := lots[:1]
	for _, x := range lots[1:] {
		l := &out[len(out)-1]
		if l.on == x.on && l.at.C1 == x.at.C1 && l.at.C2 == x.at.C2 && l.at.R2+1 == x.at.R1 && x.at.R2 < grid.MaxRows &&
			slices.EqualFunc(l.words, x.words, func(a, b string) bool {
				// A formula, maybe after an operator: "> =B2".
				i, j := strings.IndexByte(a, '=')+1, strings.IndexByte(b, '=')+1
				return a == b && (i == 0 || !formula.HasRelativeRefs(a[i:])) ||
					i > 0 && i == j && a[:i] == b[:j] && formula.Shift(a[i:], x.at.R1-l.at.R1, 0) == b[j:]
			}) {
			l.at.R2 = x.at.R2
			l.name()
			continue
		}
		out = append(out, x)
	}
	return out
}

func gone(ref string) error { return fmt.Errorf("%s is not there any more", ref) }

func (l leader) isSheet(n string) bool { return l.was.Sheet(n) != nil }

// table leads a table reference: its columns go by name, so only the sheet it
// may be named by can be another.
func (l leader) table(ref string) (string, error) {
	i := strings.IndexByte(ref, '[')
	if i < 0 {
		return ref, nil
	}
	name := strings.Trim(ref[:i], "'")
	if !l.isSheet(name) {
		return ref, nil
	}
	to, ok := l.Place(xlsx.CellAt{Sheet: name})
	if !ok {
		return "", gone(ref)
	}
	if to.Sheet == name {
		return ref, nil
	}
	return to.Sheet + ref[i:], nil
}

// parse reads a reference of a command; r is nil for a sheet alone. known is
// false for a sheet that is not there: a command may make it.
func (l leader) parse(ref string) (sheet string, r *grid.Range, known bool, err error) {
	p, err := grid.ParseRef(ref, l.isSheet)
	if err != nil {
		// rows and cols take a line by its number or letter alone: Costs!5.
		at := strings.LastIndexByte(ref, '!') + 1
		if p, err = grid.ParseRef(ref+":"+ref[at:], l.isSheet); err != nil {
			return "", nil, false, err
		}
	}
	if p.Sheet == "" {
		s := l.was.FirstVisible()
		if s == nil {
			return "", nil, false, nil
		}
		return s.Name, p.Range, true, nil
	}
	if s := l.was.Sheet(p.Sheet); s != nil {
		return s.Name, p.Range, true, nil
	}
	return p.Sheet, p.Range, false, nil
}

// block leads cells as a formula's range goes: grown by rows put in within it.
func (l leader) block(ref string) (string, error) {
	if strings.Contains(ref, "[") {
		return l.table(ref)
	}
	sheet, r, known, err := l.parse(ref)
	if err != nil || !known {
		return ref, err
	}
	if r == nil {
		return l.sheet(sheet)
	}
	if r.Rows() == 1 && r.Cols() == 1 {
		to, ok := l.Place(xlsx.CellAt{Sheet: sheet, Row: r.R1, Col: r.C1})
		if !ok {
			return "", gone(ref)
		}
		return grid.FormatRef(to.Sheet, grid.Range{R1: to.Row, C1: to.Col, R2: to.Row, C2: to.Col}), nil
	}
	to, ok := l.Formula(grid.QuoteSheet(sheet)+"!"+asRange(*r), xlsx.CellAt{Sheet: sheet})
	if !ok || strings.Contains(to, "#REF!") {
		return "", gone(ref)
	}
	return to, nil
}

// asRange writes a range as a formula does: whole columns as B:D.
func asRange(r grid.Range) string {
	switch {
	case r.R1 == 1 && r.R2 == grid.MaxRows:
		return grid.ColName(r.C1) + ":" + grid.ColName(r.C2)
	case r.C1 == 1 && r.C2 == grid.MaxCols:
		return fmt.Sprintf("%d:%d", r.R1, r.R2)
	}
	return grid.CellName(r.R1, r.C1) + ":" + grid.CellName(r.R2, r.C2)
}

func (l leader) sheet(name string) (string, error) {
	if !l.isSheet(name) {
		return name, nil
	}
	to, ok := l.Place(xlsx.CellAt{Sheet: name})
	if !ok {
		return "", gone("sheet " + name)
	}
	return to.Sheet, nil
}

// lots leads cells one by one, and gives those that stayed together.
func (l leader) lots(ref string) ([]lot, error) {
	if strings.Contains(ref, "[") {
		to, err := l.table(ref)
		if err != nil {
			return nil, err
		}
		home := xlsx.CellAt{}
		if sheet, r, err := analyze.Resolve(l.was, ref); err == nil && r != nil {
			return []lot{{to: to, home: xlsx.CellAt{Sheet: sheet}, from: *r}}, nil
		}
		return []lot{{to: to, home: home}}, nil
	}
	sheet, r, known, err := l.parse(ref)
	if err != nil {
		return nil, err
	}
	if !known {
		one := lot{to: ref, home: xlsx.CellAt{Sheet: sheet}}
		if r != nil {
			one.from, one.home.Row, one.home.Col = *r, r.R1, r.C1
		}
		return []lot{one}, nil
	}
	if r == nil {
		to, err := l.sheet(sheet)
		return []lot{{to: to, home: xlsx.CellAt{Sheet: sheet}}}, err
	}
	rows, cols := r.Rows(), r.Cols()
	wholeCols, wholeRows := r.R1 == 1 && r.R2 == grid.MaxRows, r.C1 == 1 && r.C2 == grid.MaxCols
	if wholeCols {
		rows = 1
	}
	if wholeRows {
		cols = 1
	}
	if rows*cols > 200_000 {
		return nil, fmt.Errorf("%s is too many cells to lead one by one", ref)
	}
	var done, open []lot // open: those of the row before
	for i := range rows {
		var now []lot
		for j := range cols {
			p := xlsx.CellAt{Sheet: sheet, Row: r.R1 + i, Col: r.C1 + j}
			from := grid.Range{R1: p.Row, C1: p.Col, R2: p.Row, C2: p.Col}
			if wholeCols {
				p.Row, from.R2 = 0, grid.MaxRows
			}
			if wholeRows {
				p.Col, from.C2 = 0, grid.MaxCols
			}
			to, ok := l.Place(p)
			if !ok {
				continue
			}
			at := grid.Range{R1: to.Row, C1: to.Col, R2: to.Row, C2: to.Col}
			if wholeCols {
				at.R1, at.R2 = 1, grid.MaxRows
			}
			if wholeRows {
				at.C1, at.C2 = 1, grid.MaxCols
			}
			if n := len(now); n > 0 && now[n-1].on == to.Sheet && now[n-1].at.R1 == at.R1 && now[n-1].at.C2+1 == at.C1 && now[n-1].from.C2+1 == from.C1 {
				now[n-1].at.C2, now[n-1].from.C2 = at.C2, from.C2
				continue
			}
			now = append(now, lot{on: to.Sheet, at: at, from: from})
		}
		var next []lot
		for _, x := range now {
			for k, y := range open {
				if y.on == x.on && y.from.C1 == x.from.C1 && y.from.C2 == x.from.C2 && y.at.C1 == x.at.C1 && y.from.R2+1 == x.from.R1 && y.at.R2+1 == x.at.R1 {
					y.from.R2, y.at.R2 = x.from.R2, x.at.R2
					x, open = y, append(open[:k:k], open[k+1:]...)
					break
				}
			}
			next = append(next, x)
		}
		done, open = append(done, open...), next
	}
	done = append(done, open...)
	if len(done) == 0 {
		return nil, gone(ref)
	}
	for i := range done {
		d := &done[i]
		d.name()
		d.home = xlsx.CellAt{Sheet: sheet, Row: d.from.R1, Col: d.from.C1}
	}
	return done, nil
}

// covers tells whether a block is the lots and what was put in between them.
func covers(to string, lots []lot) bool {
	at := lots[0].at
	n := 0
	for _, x := range lots {
		if x.on != lots[0].on {
			return false
		}
		at = at.Union(x.at)
		n += x.at.Rows() * x.at.Cols()
	}
	was := lots[0].from
	for _, x := range lots {
		was = was.Union(x.from)
	}
	last := lots[0]
	for _, x := range lots[1:] { // in the order they were
		if x.at.R1 < last.at.R1 || x.at.R1 == last.at.R1 && x.at.C1 < last.at.C1 {
			return false
		}
		last = x
	}
	return to == grid.QuoteSheet(lots[0].on)+"!"+asRange(at) && n == was.Rows()*was.Cols()
}

// text leads a word that may hold a formula: "=B2*2", "> =$P$1".
func (l leader) text(w string, of lot) (string, error) {
	i := strings.IndexByte(w, '=')
	if i > 0 && strings.Trim(w[:i], " <>") != "" || i < 0 || i+1 < len(w) && w[i+1] == ' ' || strings.Contains(w[i:], "=[") && !formula.HasRefs(w[i+1:]) {
		return w, nil
	}
	if i == 1 && (w[0] == '<' || w[0] == '>') { // <= and >=
		j := strings.IndexByte(w[2:], '=')
		if j < 0 {
			return w, nil
		}
		i = j + 2
	}
	f, err := l.formula(w[i+1:], of.from, of.home)
	return w[:i+1] + f, err
}

// formula leads one written for the first of some cells; {r} is their row.
func (l leader) formula(f string, from grid.Range, home xlsx.CellAt) (string, error) {
	if formula.HasRowPlaceholder(f) {
		if from.R1 == 0 {
			return "", fmt.Errorf("=%s: its row {r} cannot be told", f)
		}
		f = formula.FillRow(f, from.R1)
	}
	to, ok := l.Formula(f, home)
	if !ok || strings.Contains(to, "#REF!") && !strings.Contains(f, "#REF!") {
		return "", fmt.Errorf("=%s reads what is not there any more", f)
	}
	return to, nil
}

var letters = regexp.MustCompile(`^[A-Z]{1,3}$`)

func (l leader) word(k wordKind, w, sheet string, words []string) (string, error) {
	switch k {
	case isHeld:
		return "", fmt.Errorf("%s: where that is cannot be told", w)
	case isSheet:
		return l.sheet(w)
	case isBlock:
		if w == "off" || w == "" {
			return w, nil
		}
		if sheet != "" && !strings.ContainsAny(w, "![") && !l.isSheet(w) { // of the sheet the command names
			to, err := l.block(grid.QuoteSheet(sheet) + "!" + w)
			return to[strings.LastIndexByte(to, '!')+1:], err
		}
		return l.block(w)
	case isFreeze:
		if _, _, ok := grid.ParseCell(w); !ok {
			return w, nil
		}
		return l.word(isBlock, w, sheet, words)
	case isAddr:
		at, hash := strings.CutPrefix(w, "#")
		if !strings.Contains(at, "!") || strings.Contains(at, "://") || strings.HasPrefix(at, "mailto:") {
			return w, nil
		}
		to, err := l.block(at)
		if hash {
			to = "#" + to
		}
		return to, err
	case isText:
		return l.text(w, lot{home: xlsx.CellAt{Sheet: sheet}})
	case isKey:
		var out []string
		for _, one := range strings.Split(w, ",") {
			name, order, has := strings.Cut(one, ":")
			to, err := l.key(name, words)
			if err != nil {
				return "", err
			}
			if has {
				to += ":" + order
			}
			out = append(out, to)
		}
		return strings.Join(out, ","), nil
	}
	return w, nil
}

// key leads a column named by its letter, unless a header is called so.
func (l leader) key(name string, words []string) (string, error) {
	if !letters.MatchString(name) || len(words) == 0 {
		return name, nil
	}
	sheet, r, err := analyze.Resolve(l.was, words[0])
	if err != nil {
		return name, nil
	}
	sh := l.was.Sheet(sheet)
	if r == nil {
		u := sh.Used()
		r = &u
	}
	col, ok := grid.ColIndex(name)
	if !ok || col > r.C2 || col < r.C1 {
		return name, nil
	}
	for row := r.R1; row <= min(r.R2, r.R1+20); row++ {
		for c := r.C1; c <= min(r.C2, sh.RowLen(row)); c++ {
			if x := sh.At(row, c); x != nil && x.Kind == grid.Text && strings.EqualFold(strings.TrimSpace(x.Text), name) {
				return name, nil
			}
		}
	}
	to, ok := l.Place(xlsx.CellAt{Sheet: sheet, Row: r.R1, Col: col})
	if !ok {
		if to, ok = l.Place(xlsx.CellAt{Sheet: sheet, Col: col}); !ok {
			return "", gone("column " + name)
		}
	}
	return grid.ColName(to.Col), nil
}

// written is where the cells stand that rows given to write go to.
func (l leader) written(ref string, rows [][]string) ([]lot, error) {
	sheet, r, known, err := l.parse(ref)
	if err != nil || !known {
		return nil, err
	}
	at := grid.Range{R1: 1, C1: 1}
	if r != nil {
		at = *r
	}
	wide := 1
	for _, row := range rows {
		wide = max(wide, len(row))
	}
	at.R2, at.C2 = at.R1+len(rows)-1, at.C1+wide-1
	return l.lots(grid.QuoteSheet(sheet) + "!" + asRange(at))
}

// rows leads the formulas in rows given to write, and gives the rows too, but
// for JSON (nil).
func (l leader) rows(step HeldStep, ref string, below bool) ([]byte, [][]string, error) {
	sheet, r, err := analyze.Resolve(l.was, ref)
	if err != nil { // a sheet it makes: its formulas may read others
		if sheet, r, _, err = l.parse(ref); err != nil {
			return nil, nil, err
		}
	}
	home := xlsx.CellAt{Sheet: sheet, Row: 1, Col: 1}
	if r != nil {
		home.Row, home.Col = r.R1, r.C1
	}
	if below && l.isSheet(sheet) {
		home.Row, home.Col = l.was.Sheet(sheet).Used().R2+1, 1
	}
	lead := func(f string, i, j int) (string, error) {
		if !strings.HasPrefix(f, "=") {
			return f, nil
		}
		at := xlsx.CellAt{Sheet: sheet, Row: home.Row + i, Col: home.Col + j}
		from := grid.Range{R1: at.Row, C1: at.Col, R2: at.Row, C2: at.Col}
		to, err := l.formula(f[1:], from, at)
		if err != nil || !below {
			return "=" + to, err
		}
		// Where the rows go is found by the command: only a formula that says the
		// same for whatever row it is can be left to it.
		if now, ok := l.Place(at); ok && to == formula.FillRow(f[1:], now.Row) {
			return f, nil
		}
		return "", errors.New("the rows it appends have formulas that would read otherwise now")
	}
	trimmed := bytes.TrimSpace(step.Input)
	if len(trimmed) > 0 && (trimmed[0] == '[' || trimmed[0] == '{') {
		in, err := l.jsonRows(step.Input, lead)
		return in, nil, err
	}
	if first, _, _ := bytes.Cut(trimmed, []byte("\n")); !bytes.Contains(first, []byte("\t")) && bytes.Contains(first, []byte(",")) {
		cr := csv.NewReader(bytes.NewReader(step.Input))
		cr.FieldsPerRecord, cr.LazyQuotes = -1, true
		recs, err := cr.ReadAll()
		if err != nil {
			return nil, nil, err
		}
		var out bytes.Buffer
		w := csv.NewWriter(&out)
		for i, rec := range recs {
			for j := range rec {
				if rec[j], err = lead(rec[j], i, j); err != nil {
					return nil, nil, err
				}
			}
			if err := w.Write(rec); err != nil {
				return nil, nil, err
			}
		}
		w.Flush()
		return out.Bytes(), recs, w.Error()
	}
	var rows [][]string
	text := strings.Split(strings.ReplaceAll(string(step.Input), "\r\n", "\n"), "\n")
	for i, line := range text {
		cells := strings.Split(line, "\t")
		for j := range cells {
			if cells[j], err = lead(cells[j], i, j); err != nil {
				return nil, nil, err
			}
		}
		text[i] = strings.Join(cells, "\t")
		if i < len(text)-1 || line != "" {
			rows = append(rows, cells)
		}
	}
	return []byte(strings.Join(text, "\n")), rows, nil
}

func (l leader) jsonRows(data []byte, lead func(string, int, int) (string, error)) ([]byte, error) {
	rows, _, err := input.Table(bytes.NewReader(data), "json", false)
	if err != nil {
		return nil, err
	}
	for i, row := range rows {
		for j, v := range row {
			if v.Formula == "" {
				continue
			}
			to, err := lead("="+strings.TrimPrefix(v.Formula, "="), i, j)
			if err != nil {
				return nil, err
			}
			if to != "="+strings.TrimPrefix(v.Formula, "=") {
				return nil, errors.New("formulas in JSON rows are not led: give the rows as TSV or CSV")
			}
		}
	}
	if !json.Valid(data) {
		return nil, errors.New("the rows are not JSON")
	}
	return data, nil
}
